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


def _sheet_lines(value, widths, label: str, warnings: list, comma_pack: bool = False):
    """Spread a sheet value over the form's lines without changing the text.

    Same rules the old Word version used: lines are kept as written in the sheet; only for the bank
    address, when the sheet has fewer than 3 lines, the comma-separated parts are grouped onto lines.
    """
    raw = [x.strip() for x in str(value or '').splitlines() if x.strip()]
    if comma_pack and len(raw) < len(widths):
        parts = [x.strip() for x in ' , '.join(raw).replace('\n', ',').split(',') if x.strip()]
        raw = []
        current = ''
        for part in parts:
            candidate = f'{current}, {part}' if current else part
            if len(candidate) <= widths[min(len(raw), len(widths) - 1)]:
                current = candidate
            else:
                if current:
                    raw.append(current)
                current = part
        if current:
            raw.append(current)
    if len(raw) > len(widths):
        warnings.append(f'"{label}" has {len(raw)} lines but the form only has {len(widths)}; '
                        f'the extra text was left out. Please check it.')
    return [_asis(raw[i], w, f'{label} line {i + 1}', warnings) if i < len(raw) else '' for i, w in enumerate(widths)]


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


def _ddmmyyyy(d) -> str:
    return d.strftime('%d%m%Y') if isinstance(d, date) else _clean(d).replace('.', '').replace('/', '')


def build_sbi_fields(user_input: dict, ben: dict, prod: dict, form_dt: date, exp_dt: date):
    """Return ({pdf field name: value}, [warnings]) for the new SBI form."""
    fx = SBI_FIXED
    warnings: list = []
    ccy = CURRENCY_ISO.get(user_input['currency'], user_input['currency'])
    amount = _amount_plain(user_input['amount'])
    form_date = _ddmmyyyy(form_dt)

    name_lines = _sheet_lines(ben['beneficiary_name_address'], [w for _, w in BENEFICIARY_NAME_FIELDS],
                              'Beneficiary name & address', warnings)
    bank_lines = _sheet_lines(ben['beneficiary_bank_name_address'], [w for _, w in BENEFICIARY_BANK_FIELDS],
                              'Beneficiary bank name & address', warnings, comma_pack=True)

    words = amount_in_words(user_input['amount'])
    # never cut the amount in words: if it does not fit the 36 boxes even without spaces,
    # fill_sbi_pdf() writes it as plain (non-boxed) text instead.
    words_fit = words if len(words.replace(' ', '')) > 36 else _fit(words, 36, 'Amount in words', warnings)

    terms = str(user_input.get('payment_terms', '')).strip()
    pct = re.search(r'\d+', terms)
    invoice_no = _clean(user_input['invoice_no_date'])
    invoice_date = _clean(user_input.get('a1_invoice_date'))
    invoice_text = f'{invoice_no} AND {invoice_date}' if invoice_date else invoice_no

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
        'Text10': str(user_input.get('beneficiary_city') or ben.get('beneficiary_city') or '').strip(),
        'Text11': str(user_input.get('beneficiary_zip') or ben.get('beneficiary_zip') or '').strip(),
        'Text12': str(user_input.get('beneficiary_country') or ben.get('beneficiary_country') or '').strip(),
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
            warnings.append(f'{label} is empty - add it in the sheet or in the "SBI extras" box, it is mandatory on the new form.')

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
