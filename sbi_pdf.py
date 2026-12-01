"""Fill the new SBI "Customer Request Letter for Advance Payment" (fillable PDF).

The bank now issues this form as a fillable PDF (templates/SBI_template.pdf), so
instead of a docxtpl Word template we write straight into its form fields.
The A1 form is untouched and still uses A1_template.docx.
"""
import re
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import fitz  # PyMuPDF

from address_parts import name_and_address_lines, strip_trailing_country

# Values that never change between remittances (taken from the filled sample).
SBI_FIXED = {
    'branch': 'ADAYAR',
    'applicant_name': 'HEADPHONEZONEPVTLIMITED',
    'applicant_address_line1': '63/18DEVAPARTMENT1STMAINROAD',
    'applicant_address_line2': 'GANDHI NAGAR CHENNAI',
    'applicant_city': 'CHENNAI',
    'applicant_pin': '600020',
    'applicant_state_country': 'TAMILNADU&INDIA',
    'iec': 'AAECH2136D',
    'gstin': '33AAECH2136D1Z7',
    'operating_account_no': '43198445014',
    'contact_name': 'PRADEEPKUMARSOMANI',
    'contact_mobile': '9841036888',
    'contact_email': 'PKS@FERRARIVIDEO.COM',
    'purpose_code': 'S0101',
    'place_of_delivery': 'CHENNAI',
    'port_of_discharge': 'CHENNAI',
    'signing_place': 'CHENNAI',
}

CURRENCY_ISO = {'EURO': 'EUR'}  # the form's currency boxes are 3 characters wide

# (field name on page 1, width in boxes) for the multi-line comb blocks
BENEFICIARY_NAME_FIELDS = [('Beneciarys Name', 39), ('undefined_6', 39), ('City_2', 39)]
BENEFICIARY_BANK_FIELDS = [('Beneciarys bank name', 39), ('country name', 39), ('undefined_7', 21)]


def _clean(value) -> str:
    return re.sub(r'\s+', ' ', str(value or '')).strip().upper()


def _fit(value, max_len: int, label: str, warnings: list) -> str:
    """Upper-case and fit into a comb field; drop spaces before ever dropping characters."""
    text = _clean(value)
    if len(text) <= max_len:
        return text
    squeezed = text.replace(' ', '')
    if len(squeezed) <= max_len:
        return squeezed
    warnings.append(f'"{label}" is {len(squeezed)} characters but the form only has {max_len} boxes '
                    f'- it was cut to "{squeezed[:max_len]}". Please check it.')
    return squeezed[:max_len]


def _asis(value, max_len: int, label: str, warnings: list) -> str:
    """Bank / beneficiary text goes in exactly as it is in the sheet (no upper-casing, no re-spacing)."""
    text = str(value or '').strip()
    if max_len and len(text) > max_len:
        warnings.append(f'"{label}" is {len(text)} characters but the form has {max_len} boxes; '
                        f'it is shown as plain text exactly as in the sheet. Please check it.')
    return text


def _wrap_into_rows(text: str, widths, rows: list) -> None:
    """Append `text` to `rows`, breaking it (at a comma or space) so each row fits its comb boxes."""
    rem = text.strip()
    while rem:
        width = widths[min(len(rows), len(widths) - 1)]
        if len(rem) <= width:
            rows.append(rem)
            return
        cut = rem.rfind(',', 0, width)
        if cut >= width * 0.4:
            cut += 1                      # keep the comma on the line it ends
        else:
            cut = rem.rfind(' ', 0, width + 1)
            if cut <= 0:
                cut = width               # one very long word: hard split
        rows.append(rem[:cut].rstrip())
        rem = rem[cut:].lstrip()


def _row_variant(words, width):
    """(text, cost) for one row. `words` is a list of (text, fixed, attached); fixed words (the company
    name) are never changed, and `attached` pieces were written without a space after a comma. Spaces are
    kept as written (cost 0); if the row is too long, the space after commas is closed up (cost 1), then all
    spaces between non-fixed words (cost 3). None if it still does not fit."""
    def build(level):
        out = words[0][0]
        for (prev, prev_fixed, _), (word, word_fixed, attached) in zip(words, words[1:]):
            glue = ' '
            if attached or (not prev_fixed and not word_fixed
                            and (level >= 3 or (level >= 1 and prev.endswith(',')))):
                glue = ''
            out += glue + word
        return out

    for cost, level in ((0, 0), (1, 1), (3, 3)):
        text = build(level)
        if len(text) <= width:
            return text, cost
    return None


def _pack(words, item_start, widths):
    """Choose the line breaks that need the least closing-up of spaces (dynamic programming).

    `item_start[i]` is True when word i begins a new sheet line, which then also begins a new row.
    Returns the rows, or None if the words do not fit into the form's rows.
    """
    n, max_rows = len(words), len(widths)
    if n == 0:
        return []
    inf = float('inf')
    best = [[(inf, -1)] * (n + 1) for _ in range(max_rows + 1)]   # best[rows used][words placed]
    best[0][0] = (0, -1)
    text_of = {}
    starts = [0]                                   # starts[m] = how many of the first m words begin a line
    for flag in item_start:
        starts.append(starts[-1] + (1 if flag else 0))
    for r in range(1, max_rows + 1):
        width = widths[r - 1]
        for i in range(1, n + 1):
            chars = 0
            for j in range(i - 1, -1, -1):
                chars += len(words[j][0])
                if chars > width:                                   # even with no spaces this cannot fit
                    break
                if starts[i] - starts[j + 1] > 0:                   # a row cannot span two sheet lines
                    break
                if best[r - 1][j][0] == inf:
                    continue
                variant = _row_variant(words[j:i], width)
                if variant is None:
                    continue
                total = best[r - 1][j][0] + variant[1]
                if total < best[r][i][0]:
                    best[r][i] = (total, j)
                    text_of[(r, i)] = variant[0]
    candidates = [(best[r][n][0], r) for r in range(1, max_rows + 1) if best[r][n][0] < inf]
    if not candidates:
        return None
    _, r = min(candidates)
    rows, i = [], n
    while r > 0:
        rows.append(text_of[(r, i)])
        i = best[r][i][1]
        r -= 1
    return rows[::-1]


def _flow_adaptive(items, widths, fixed_first: bool, continuous: bool):
    """Pack the sheet lines into the box rows, closing up spaces only in the rows that need it.
    `fixed_first`: the first line (the company name) is never changed. `continuous`: the address may
    continue on the same row where the name ends instead of starting a new row."""
    max_width = max(widths)
    words, item_start = [], []
    for idx, item in enumerate(items):
        fixed = fixed_first and idx == 0
        first = not continuous or idx == 0
        for chunk in item.split():
            # a chunk written without spaces may still be broken after a comma (row ends with the comma)
            pieces = [chunk] if fixed else re.findall(r'[^,]+,?|,', chunk)
            for n, piece in enumerate(pieces):
                attached = n > 0
                while len(piece) > max_width:                     # a piece longer than any row
                    words.append((piece[:max_width], fixed, attached))
                    item_start.append(first)
                    first = False
                    attached = True
                    piece = piece[max_width:]
                words.append((piece, fixed, attached))
                item_start.append(first)
                first = False
    return _pack(words, item_start, widths)


def _layout(items, widths, fixed_first: bool):
    """Fit the lines into the box rows: text as written first; then closing up spaces row by row (never in a
    fixed name); then letting the address continue straight after the name instead of a new row."""
    rows: list = []
    for item in items:
        _wrap_into_rows(item, widths, rows)
    if len(rows) <= len(widths):
        return rows
    for continuous in (False, True):
        rows = _flow_adaptive(items, widths, fixed_first, continuous)
        if rows is not None:
            return rows
    return None


def _fit_rows(items, raw, widths, label: str, warnings: list, protect: str):
    """Return (rows, country_removed_from_text).

    Nothing is ever abbreviated. If the text does not fit as written, spaces are closed up row by row (never
    in the company name), the address may continue right after the name, and a country at the end is left
    out of the lines (it has its own box). If it still does not fit, whatever does not fit the boxes is cut
    off at the end (the company name is only touched when the name alone is longer than all the boxes), and
    the app says what was cut.

    protect='all': the first line (company name) is never changed.
    """
    fixed_first = protect == 'all'
    rows = _layout(items, widths, fixed_first)
    if rows is not None:
        return rows, ''

    # a country at the end already has its own box on the form, so leave it out of the lines
    items = list(raw)
    removed = ''
    if len(items) > 1 or not protect:
        stripped, country = strip_trailing_country(items[-1])
        if country:
            removed = country
            items = items[:-1] + ([stripped] if stripped else [])
            rows = _layout(items, widths, fixed_first)
            if rows is not None:
                warnings.append(f'"{label}": the country {country} was left out of the lines to make it fit '
                                f'(it is in the country box).')
                return rows, removed

    # cut off the end: find the most text (from the start) that still fits the boxes
    def head(k):
        out, left = [], k
        for text in items:
            if left <= 0:
                break
            piece = text[:left].rstrip()
            if piece:
                out.append(piece)
            left -= len(text)
        return out

    lo, hi = 0, sum(len(t) for t in items)
    while lo < hi:
        mid = (lo + hi + 1) // 2
        if _layout(head(mid), widths, fixed_first) is not None:
            lo = mid
        else:
            hi = mid - 1
    kept = head(lo)
    rows = _layout(kept, widths, fixed_first) if kept else []
    left, rest = lo, []
    for text in items:
        if left >= len(text):
            left -= len(text)
            continue
        rest.append(text[left:])
        left = 0
    warnings.append(f'"{label}" is longer than the boxes, so the end was cut off: "{" ".join(rest).strip()}". '
                    f'The company name was not shortened.')
    return rows or [], removed


def _sheet_lines(value, widths, label: str, warnings: list, comma_pack: bool = False, protect: str = ''):
    """Spread a sheet value over the form's box rows.

    Lines are kept as written in the sheet. For the bank address, when the sheet has fewer than 3 lines,
    the comma-separated parts are grouped onto lines (as the old Word version did). Long lines continue on
    the next row, so every letter stays inside its own box. See _fit_rows for what happens if it is still
    too long. Returns (lines, country_removed_from_the_lines).
    """
    raw = [x.strip() for x in str(value or '').splitlines() if x.strip()]
    items = raw
    if comma_pack and len(raw) < len(widths):
        items = _regroup(raw, widths)

    rows, removed_country = _fit_rows(items, raw, widths, label, warnings, protect)
    rows += [''] * (len(widths) - len(rows))
    return [rows[i] for i in range(len(widths))], removed_country


def _regroup(lines, widths):
    """Group the comma separated parts of `lines` onto rows (the old Word version's rule)."""
    parts = [x.strip() for x in ', '.join(lines).split(',') if x.strip()]
    out, current = [], ''
    for part in parts:
        candidate = f'{current}, {part}' if current else part
        if len(candidate) <= widths[min(len(out), len(widths) - 1)]:
            current = candidate
        else:
            if current:
                out.append(current)
            current = part
    if current:
        out.append(current)
    return out


def layout_beneficiary(ben: dict, warnings: list):
    """The beneficiary name/address and the bank name/address as box rows.
    Returns (name_lines, country_left_out_of_name_lines, bank_lines, country_left_out_of_bank_lines)."""
    name_lines, name_country = _sheet_lines(
        name_and_address_lines(ben['beneficiary_name_address']), [w for _, w in BENEFICIARY_NAME_FIELDS],
        'Beneficiary name & address', warnings, protect='all')
    bank_lines, bank_country = _sheet_lines(
        ben['beneficiary_bank_name_address'], [w for _, w in BENEFICIARY_BANK_FIELDS],
        'Beneficiary bank name & address', warnings, comma_pack=True)
    return name_lines, name_country, bank_lines, bank_country


def check_beneficiaries(rows):
    """For every beneficiary row (dicts), what the form layout had to do. Used by the app's fit check."""
    report = []
    for ben in rows:
        notes: list = []
        layout_beneficiary(ben, notes)
        report.append({
            'account': ben.get('beneficiary_account_no', ''),
            'name': name_and_address_lines(ben.get('beneficiary_name_address', '')).split('\n')[0],
            'fits as written': not notes,
            'what changed / problem': ' | '.join(notes),
        })
    return report


def _amount_plain(value) -> str:
    """2750 -> '2750', 2750.5 -> '2750.50' (the sample form shows whole amounts without decimals)."""
    n = Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    return str(int(n)) if n == n.to_integral_value() else str(n)


_ONES = ['ZERO', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE', 'TEN', 'ELEVEN',
         'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN', 'SEVENTEEN', 'EIGHTEEN', 'NINETEEN']
_TENS = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY']


def _words(n: int) -> str:
    if n < 20:
        return _ONES[n]
    if n < 100:
        return _TENS[n // 10] + ('' if n % 10 == 0 else ' ' + _ONES[n % 10])
    for size, name in ((1_000_000_000, 'BILLION'), (1_000_000, 'MILLION'), (1_000, 'THOUSAND'), (100, 'HUNDRED')):
        if n >= size:
            rest = n % size
            head = f'{_words(n // size)} {name}'
            if not rest:
                return head
            return f'{head} AND {_words(rest)}' if rest < 100 else f'{head} {_words(rest)}'
    return str(n)


def amount_in_words(value) -> str:
    """'TWO THOUSAND SEVEN HUNDRED AND FIFTY ONLY' - the wording used on the new SBI form."""
    n = Decimal(str(value)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    whole = int(n)
    cents = int((n - whole) * 100)
    out = _words(whole)
    if cents:
        out += f' AND {_words(cents)} CENTS'
    return out + ' ONLY'


def _words_for_boxes(words: str, boxes: int, warnings: list) -> str:
    """Fit the amount in words into its one row of boxes without ever cutting a word short.

    Order: as written -> without spaces (like the bank sample) -> also without 'AND' -> also without
    'ONLY'. If it still does not fit, the full wording is kept (shown as plain text) and a warning is raised.
    """
    candidates = [
        words,
        words.replace(' ', ''),
        words.replace(' AND ', ' ').replace(' ', ''),
        words.replace(' AND ', ' ').replace(' ONLY', '').replace(' ', ''),
    ]
    for c in candidates:
        if len(c) <= boxes:
            return c
    warnings.append(f'Amount in words is too long for the {boxes} boxes, so it is shown as plain text: "{words}".')
    return words


def _ddmmyyyy(d) -> str:
    return d.strftime('%d%m%Y') if isinstance(d, date) else _clean(d).replace('.', '').replace('/', '')


def build_sbi_fields(user_input: dict, ben: dict, prod: dict, form_dt: date, exp_dt: date):
    """Return ({pdf field name: value}, [warnings]) for the new SBI form."""
    fx = SBI_FIXED
    warnings: list = []
    ccy = CURRENCY_ISO.get(user_input['currency'], user_input['currency'])
    amount = _amount_plain(user_input['amount'])
    form_date = _ddmmyyyy(form_dt)

    # company name on the first line (never changed), the address from the second line
    name_lines, name_country, bank_lines, bank_country = layout_beneficiary(ben, warnings)

    words = amount_in_words(user_input['amount'])
    # never cut the amount in words: if it does not fit the 36 boxes even without spaces,
    # fill_sbi_pdf() writes it as plain (non-boxed) text instead.
    words_fit = _words_for_boxes(words, 36, warnings)

    terms = str(user_input.get('payment_terms', '')).strip()
    pct = re.search(r'\d+', terms)
    invoice_no = _clean(user_input['invoice_no_date'])
    invoice_date = _clean(user_input.get('a1_invoice_date'))
    invoice_text = f'{invoice_no} AND {invoice_date}' if invoice_date else invoice_no

    # City / ZIP / country come from the app's boxes (pre-filled from the sheet / address there)
    def _given(key):
        return str(user_input.get(key) or ben.get(key) or '').strip()

    ben_city = _given('beneficiary_city')
    ben_zip = _given('beneficiary_zip')
    ben_country = _given('beneficiary_country') or name_country

    f = {
        # ---- page 1 -------------------------------------------------------
        'Branch': fx['branch'],
        'Text1': form_date,
        'Text2': ccy,
        'Text3': amount,
        'Check Box46': True,                                  # Current Account
        'Text6': ccy,
        'FCY_3': amount,
        'The relative charges may please be recovered my Cash Credit  Current Account No': fx['operating_account_no'],
        'Name of the Applicant': _fit(fx['applicant_name'], 35, 'Applicant name', warnings),
        'Address of the Applicant': _fit(fx['applicant_address_line1'], 35, 'Applicant address', warnings),
        'City': _fit(fx['applicant_address_line2'], 35, 'Applicant address line 2', warnings),
        'Text7': fx['applicant_city'],
        'Text8': fx['applicant_pin'],
        'Text9': fx['applicant_state_country'],
        'undefined_3': fx['iec'],
        'undefined_4': fx['gstin'],
        'Name': fx['contact_name'],
        'Mobile No': fx['contact_mobile'],
        'Email ID': fx['contact_email'],
        'Beneciary Bank SWIFTBIC CODE': _asis(ben['beneficiary_swift'], 11, 'Beneficiary SWIFT', warnings),
        'Beneciarys Account Number': _asis(ben['beneficiary_account_no'], 34, 'Beneficiary account no', warnings),
        'Text10': ben_city,
        'Text11': ben_zip,
        'Text12': ben_country,
        'Text13': str(user_input.get('beneficiary_bank_country') or ben.get('beneficiary_bank_country') or '').strip() or bank_country,
        'CCY': ccy,
        'Amount': _fit(amount, 16, 'Amount', warnings),
        'Amount to be remitted in words': words_fit,
        # ---- page 2 -------------------------------------------------------
        'Check Box18': True,                                  # OUR
        'Check Box21': True,                                  # Goods
        'undefined_13': fx['purpose_code'],
        'Full': pct.group(0) if pct else terms.upper(),
        'Place': _clean(user_input.get('incoterms')),
        'undefined_14': _clean(user_input.get('incoterms_place')),
        'Text17': _clean(user_input['description_goods']),
        'HSN  SAC Code': _fit(prod['hsn_code'], 8, 'HSN code', warnings),
        'Check Box28': True,                                  # Air
        'Text31': _clean(user_input['country_of_origin']),
        'Text32': _clean(user_input.get('place_of_shipment') or user_input['port_of_loading']),
        'Text33': _clean(user_input['port_of_loading']),
        'Text34': fx['port_of_discharge'],
        'Text35': fx['place_of_delivery'],
        'Text36': _ddmmyyyy(exp_dt),
        'Text37': invoice_text,
        'Combo Box1': 'Not Applicable',
        'Combo Box40': 'No',
        'Combo Box41': 'No',
        'Combo Box43': 'No',
        # ---- page 5 -------------------------------------------------------
        'Text42': form_date,
        'Place_2': fx['signing_place'],
    }

    for (field, _), text in zip(BENEFICIARY_NAME_FIELDS, name_lines):
        f[field] = text
    for (field, _), text in zip(BENEFICIARY_BANK_FIELDS, bank_lines):
        f[field] = text

    # previous advance payments made for the same invoice (up to 3 rows)
    for i, row in enumerate(user_input.get('previous_advances') or [], start=1):
        if i > 3:
            break
        prev_date = _ddmmyyyy(row.get('date'))
        if prev_date and not re.fullmatch(r'\d{8}', prev_date):
            raise ValueError(f'Previous advance {i}: date must be DD.MM.YYYY, got "{row.get("date")}"')
        f[f'DateRow{i}'] = prev_date
        f[f'AmountRow{i}'] = _clean(row.get('amount'))
        f[f'Ref NoRow{i}'] = _clean(row.get('ref_no'))

    for field, label in (('Text10', 'Beneficiary city'), ('Text11', 'Beneficiary ZIP code'),
                         ('Text12', 'Beneficiary state & country')):
        if not f[field]:
            warnings.append(f'{label} is empty - type it in the SBI city / ZIP / country boxes '
                            f'(the form needs it).')

    # fields that are optional/blank should not be written at all
    return {k: v for k, v in f.items() if v not in ('', None)}, warnings


def fill_sbi_pdf(template_path: Path, values: dict) -> bytes:
    template_path = Path(template_path)
    if not template_path.exists():
        raise FileNotFoundError(f'Template not found: {template_path}')

    doc = fitz.open(str(template_path))
    remaining = dict(values)
    for page in doc:
        for w in page.widgets():
            if w.field_name not in remaining:
                continue
            value = remaining.pop(w.field_name)
            COMB = 1 << 24
            if (w.field_type_string == 'Text' and w.field_flags & COMB and w.text_maxlen
                    and len(str(value)) > w.text_maxlen):
                w.field_flags &= ~COMB   # too long for the boxes: show as plain text rather than cut it
                w.text_maxlen = 0
            if w.field_type_string == 'CheckBox':
                w.field_value = w.on_state() if value else 'Off'
            else:
                w.field_value = str(value)
            w.update()
    if remaining:
        raise KeyError(f'SBI PDF template has no field(s): {sorted(remaining)}')
    out = doc.tobytes(deflate=True)
    doc.close()
    return out
