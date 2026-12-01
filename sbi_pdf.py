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

from address_parts import name_and_address_lines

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


def _flow_rows(items, widths, level: int) -> list:
    """Lay the lines out over the box rows, closing up spaces only as far as needed.

    level 0: text as written, broken at commas where possible
    level 1: text as written, packed word by word
    level 2: no space after commas
    level 3: no spaces at all (rows are still broken between words, so words are never split)
    """
    rows: list = []
    for idx, item in enumerate(items):
        # the first line (company / bank name) is left as written whenever it fits its own row
        lvl = 0 if idx == 0 and not rows and len(item) <= widths[0] else level
        if lvl == 0:
            _wrap_into_rows(item, widths, rows)
            continue
        if lvl >= 2:
            item = re.sub(r',\s+', ',', item)
        glue = '' if lvl == 3 else ' '
        current = ''
        for word in item.split():
            width = widths[min(len(rows), len(widths) - 1)]
            candidate = f'{current}{glue}{word}' if current else word
            if len(candidate) <= width:
                current = candidate
                continue
            if current:
                rows.append(current)
                width = widths[min(len(rows), len(widths) - 1)]
            while len(word) > width:                      # a single word longer than a row
                rows.append(word[:width])
                word = word[width:]
                width = widths[min(len(rows), len(widths) - 1)]
            current = word
        if current:
            rows.append(current)
    return rows


def _sheet_lines(value, widths, label: str, warnings: list, comma_pack: bool = False):
    """Spread a sheet value over the form's box rows without changing the text.

    Lines are kept as written in the sheet. For the bank address, when the sheet has fewer than 3
    lines, the comma-separated parts are grouped onto lines (as the old Word version did). Anything
    longer than a row continues on the next row, so every letter stays inside its own box.
    """
    raw = [x.strip() for x in str(value or '').splitlines() if x.strip()]
    items = raw
    if comma_pack and len(raw) < len(widths):
        parts = [x.strip() for x in ', '.join(raw).split(',') if x.strip()]
        items = []
        current = ''
        for part in parts:
            candidate = f'{current}, {part}' if current else part
            if len(candidate) <= widths[min(len(items), len(widths) - 1)]:
                current = candidate
            else:
                if current:
                    items.append(current)
                current = part
        if current:
            items.append(current)

    # Try the text as written first. Only if it needs more rows than the form has, close up the spaces
    # after commas, and then all spaces (the bank sample does the same), before giving up.
    for level in (0, 1, 2, 3):
        rows = _flow_rows(items, widths, level)
        if len(rows) <= len(widths):
            break

    if len(rows) > len(widths):
        warnings.append(f'"{label}" needs {len(rows)} lines but the form only has {len(widths)}; the last line '
                        f'holds the rest and is not in boxes. Please check it.')
        rows = rows[:len(widths) - 1] + [' '.join(rows[len(widths) - 1:])]
    rows += [''] * (len(widths) - len(rows))
    return [_asis(rows[i], w, f'{label} line {i + 1}', warnings) for i, w in enumerate(widths)]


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

    # company name on the first line, the address from the second line
    name_lines = _sheet_lines(name_and_address_lines(ben['beneficiary_name_address']),
                              [w for _, w in BENEFICIARY_NAME_FIELDS],
                              'Beneficiary name & address', warnings)
    bank_lines = _sheet_lines(ben['beneficiary_bank_name_address'], [w for _, w in BENEFICIARY_BANK_FIELDS],
                              'Beneficiary bank name & address', warnings, comma_pack=True)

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
    ben_country = _given('beneficiary_country')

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
        'Text13': str(user_input.get('beneficiary_bank_country') or ben.get('beneficiary_bank_country') or '').strip(),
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
