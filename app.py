import io
import re
from datetime import date
from decimal import Decimal, ROUND_HALF_UP
from pathlib import Path

import gspread
import pandas as pd
import streamlit as st
from docxtpl import DocxTemplate

from address_parts import name_and_address_lines, parse_address
from sbi_pdf import build_sbi_fields, check_beneficiaries, fill_sbi_pdf

BASE_DIR = Path(__file__).resolve().parent
TEMPLATE_DIR = BASE_DIR / 'templates'
SBI_TEMPLATE = TEMPLATE_DIR / 'SBI_template.pdf'  # new SBI format is a fillable PDF
A1_TEMPLATE = TEMPLATE_DIR / 'A1_template.docx'

st.set_page_config(page_title='SBI / A1 Form Generator', layout='wide')

FIXED_DEFAULTS = {
    'applicant_name': 'HEADPHONEZONE PRIVATE LIMITED',
    'applicant_address_line1': '63/18, DEV APARTMENT 1ST MAIN ROAD',
    'applicant_address_line2': 'GANDHI NAGAR ADYAR CHENNAI-600020.',
    'iec': 'AAECH2136D',
    'gstin': '33AAECH2136D1Z7',
    'operating_account_no': '43198445014',
    'contact_name_line': 'Name: PRADEEP KUMAR SOMANI',
    'contact_mobile_line': 'Mobile No:9841036888',
    'contact_email_line': 'Email ID:PKS@HEADPHONEZONE.IN',
    'debit_account': '43198445014',
    'foreign_bank_charges_display': 'OUR ✔ BEN □ SHA □',
    'purpose_code': 'S0101',
    'port_of_discharge': 'CHENNAI (INDIA)',
    'supplier_other_than_beneficiary': 'N/A',
    'country_of_destination': 'INDIA',
    'previous_remittance': 'NIL',
    'license_details': 'N/A',
    'exchange_rate_ref_no': '',
    'a1_ifsc': 'SBIN0005056',
    'a1_ad_code': '00050569000009',
    'a1_branch_code': '05056',
    'a1_invoice_terms': 'FOB',
    'a1_licence_no': 'NIL',
    'a1_btn_classification': '',
    'a1_applicant_name': 'PRADEEP KUMAR SOMANI',
    'a1_applicant_address': '63/18 Dev apartment, Gandhi nagar, 1st Main road, Adyar , Chennai-600020.',
    'a1_nationality': 'INDIA',
    'a1_place': 'CHENNAI',
}

BENEFICIARY_COL_MAP = {
    'beneficiary_swift': ['beneficiary_swift', 'swift', 'swift_code', 'swift bic', 'beneficiary bank swift'],
    'beneficiary_name_address': ['beneficiary_name_address', 'beneficiary name and address', 'beneficiary details', 'beneficiary'],
    'beneficiary_account_no': ['beneficiary_account_no', 'account_no', 'account number', 'beneficiary account number'],
    'beneficiary_bank_name_address': ['beneficiary_bank_name_address', 'bank name and address', 'beneficiary bank name address', 'bank_details'],
}

# Optional extra columns for the new SBI format (city / ZIP / country are separate boxes now).
# Add them to Beneficiary_Master to have them filled automatically; otherwise type them in the app.
BENEFICIARY_OPTIONAL_COL_MAP = {
    'beneficiary_city': ['beneficiary_city', 'city', 'beneficiary city'],
    'beneficiary_zip': ['beneficiary_zip', 'zip', 'zip code', 'zipcode', 'postal code', 'beneficiary zip'],
    'beneficiary_country': ['beneficiary_country', 'country', 'state and country', 'state & country', 'beneficiary country'],
    'beneficiary_bank_country': ['beneficiary_bank_country', 'bank country', 'beneficiary bank country'],
}

PRODUCT_COL_MAP = {
    'description_goods': ['description_goods', 'product', 'product_name', 'description of goods', 'description'],
    'hsn_code': ['hsn_code', 'hsn', 'hsn codes', 'hsn code'],
}


def normalize_col(name: str) -> str:
    return re.sub(r'[^a-z0-9]+', ' ', str(name).strip().lower()).strip()


def rename_using_map(df: pd.DataFrame, mapping: dict) -> pd.DataFrame:
    renamed = {}
    normalized = {c: normalize_col(c) for c in df.columns}
    for target, options in mapping.items():
        option_set = {normalize_col(x) for x in options + [target]}
        for col, norm in normalized.items():
            if norm in option_set:
                renamed[col] = target
                break
    return df.rename(columns=renamed)


def get_google_credentials_and_sheet_id():
    creds = None
    sheet_id = None

    if 'google_service_account' in st.secrets:
        creds = dict(st.secrets['google_service_account'])
    elif 'gcp_service_account' in st.secrets:
        creds = dict(st.secrets['gcp_service_account'])
    elif 'connections' in st.secrets and 'gsheets' in st.secrets['connections']:
        gs = dict(st.secrets['connections']['gsheets'])
        cred_keys = ['type', 'project_id', 'private_key_id', 'private_key', 'client_email', 'client_id',
                     'auth_uri', 'token_uri', 'auth_provider_x509_cert_url', 'client_x509_cert_url', 'universe_domain']
        creds = {k: gs[k] for k in cred_keys if k in gs}
        if 'spreadsheet' in gs and gs['spreadsheet']:
            m = re.search(r'/spreadsheets/d/([a-zA-Z0-9-_]+)', gs['spreadsheet'])
            if m:
                sheet_id = m.group(1)

    if 'gsheets' in st.secrets and 'spreadsheet_id' in st.secrets['gsheets']:
        sheet_id = st.secrets['gsheets']['spreadsheet_id']

    if not creds:
        raise KeyError('No Google service account found in Streamlit secrets.')
    if not sheet_id:
        raise KeyError('No spreadsheet_id found in secrets.')

    return creds, sheet_id


@st.cache_data(ttl=300)
def load_master_data():
    creds, sheet_id = get_google_credentials_and_sheet_id()
    gc = gspread.service_account_from_dict(creds)
    sh = gc.open_by_key(sheet_id)

    ben_df = pd.DataFrame(sh.worksheet('Beneficiary_Master').get_all_records())
    prod_df = pd.DataFrame(sh.worksheet('Product_Master').get_all_records())

    ben_df = rename_using_map(ben_df, {**BENEFICIARY_COL_MAP, **BENEFICIARY_OPTIONAL_COL_MAP})
    prod_df = rename_using_map(prod_df, PRODUCT_COL_MAP)

    ben_required = ['beneficiary_swift', 'beneficiary_name_address', 'beneficiary_account_no', 'beneficiary_bank_name_address']
    prod_required = ['description_goods', 'hsn_code']

    missing_ben = [c for c in ben_required if c not in ben_df.columns]
    missing_prod = [c for c in prod_required if c not in prod_df.columns]
    if missing_ben:
        raise ValueError(f'Missing Beneficiary_Master columns: {missing_ben}')
    if missing_prod:
        raise ValueError(f'Missing Product_Master columns: {missing_prod}')

    for col in BENEFICIARY_OPTIONAL_COL_MAP:
        if col not in ben_df.columns:
            ben_df[col] = ''
    ben_df = ben_df[ben_required + list(BENEFICIARY_OPTIONAL_COL_MAP)].fillna('').astype(str)
    prod_df = prod_df[prod_required].fillna('').astype(str)

    ben_df = ben_df[ben_df['beneficiary_account_no'].str.strip() != '']
    prod_df = prod_df[prod_df['description_goods'].str.strip() != '']

    return ben_df, prod_df


def add_one_month(d: date) -> date:
    month = d.month + 1
    year = d.year
    if month > 12:
        month = 1
        year += 1
    max_days = [31, 29 if year % 4 == 0 and (year % 100 != 0 or year % 400 == 0) else 28,
                31, 30, 31, 30, 31, 31, 30, 31, 30, 31]
    day = min(d.day, max_days[month - 1])
    return date(year, month, day)


def amount_to_words(amount) -> str:
    n = Decimal(str(amount)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)
    integer = int(n)
    cents = int((n - integer) * 100)
    ones = ['ZERO', 'ONE', 'TWO', 'THREE', 'FOUR', 'FIVE', 'SIX', 'SEVEN', 'EIGHT', 'NINE',
            'TEN', 'ELEVEN', 'TWELVE', 'THIRTEEN', 'FOURTEEN', 'FIFTEEN', 'SIXTEEN',
            'SEVENTEEN', 'EIGHTEEN', 'NINETEEN']
    tens = ['', '', 'TWENTY', 'THIRTY', 'FORTY', 'FIFTY', 'SIXTY', 'SEVENTY', 'EIGHTY', 'NINETY']

    def words(num):
        if num < 20:
            return ones[num]
        if num < 100:
            return tens[num // 10] + ('' if num % 10 == 0 else ' ' + ones[num % 10])
        if num < 1000:
            return ones[num // 100] + ' HUNDRED' + ('' if num % 100 == 0 else ' ' + words(num % 100))
        if num < 1000000:
            return words(num // 1000) + ' THOUSAND' + ('' if num % 1000 == 0 else ' ' + words(num % 1000))
        if num < 1000000000:
            return words(num // 1000000) + ' MILLION' + ('' if num % 1000000 == 0 else ' ' + words(num % 1000000))
        return str(num)

    out = words(integer)
    if cents:
        out += ' AND ' + words(cents) + ' CENTS'
    return out


def currency_symbol(code: str) -> str:
    return {'USD': 'US$', 'SGD': 'SGD', 'GBP': 'GBP', 'EURO': 'EURO'}.get(code, code)


def format_amount(val) -> str:
    return f"{Decimal(str(val)).quantize(Decimal('0.01'), rounding=ROUND_HALF_UP)}"


def split_lines(value: str, count: int):
    parts = [x.strip() for x in str(value).splitlines() if x.strip()]
    parts = parts[:count] + [''] * max(0, count - len(parts))
    return parts[:count]


def split_bank_address(value: str):
    text = str(value).strip()
    if not text:
        return ['', '', '']

    raw_lines = [x.strip() for x in text.splitlines() if x.strip()]
    if len(raw_lines) >= 3:
        return raw_lines[:3]

    parts = [x.strip() for x in text.replace('\n', ',').split(',') if x.strip()]
    grouped = []
    current = ''

    for part in parts:
        candidate = f"{current}, {part}" if current else part
        if len(candidate) <= 40:
            current = candidate
        else:
            if current:
                grouped.append(current)
            current = part

    if current:
        grouped.append(current)

    grouped = grouped[:3]
    grouped += [''] * (3 - len(grouped))
    return grouped


def build_payload(user_input: dict, ben_df: pd.DataFrame, prod_df: pd.DataFrame) -> dict:
    # Lookup by account number (dropdown selection)
    ben_row = ben_df[ben_df['beneficiary_account_no'] == user_input['beneficiary_account_no']]
    if ben_row.empty:
        raise ValueError('Selected account number not found in Beneficiary_Master')
    ben = ben_row.iloc[0].to_dict()

    prod_row = prod_df[prod_df['description_goods'] == user_input['description_goods']]
    if prod_row.empty:
        raise ValueError('Selected product not found in Product_Master')
    prod = prod_row.iloc[0].to_dict()

    form_dt = user_input['form_date']
    exp_dt = add_one_month(form_dt)
    form_day = form_dt.strftime('%d')
    form_month = form_dt.strftime('%m')
    form_year = form_dt.strftime('%Y')

    ben_name_lines = split_lines(ben['beneficiary_name_address'], 3)
    ben_bank_lines = split_bank_address(ben['beneficiary_bank_name_address'])
    amount = format_amount(user_input['amount'])

    payload = {
        **FIXED_DEFAULTS,
        'form_date': form_dt.strftime('%d.%m.%Y'),
        'a1_short_date': form_dt.strftime('%d.%m.%y'),
        'form_day_1': form_day[0],
        'form_day_2': form_day[1],
        'form_month_1': form_month[0],
        'form_month_2': form_month[1],
        'form_year_1': form_year[0],
        'form_year_2': form_year[1],
        'form_year_3': form_year[2],
        'form_year_4': form_year[3],
        'currency': user_input['currency'],
        'currency_symbol': currency_symbol(user_input['currency']),
        'amount': amount,
        'amount_words': amount_to_words(user_input['amount']),
        'a1_amount_remitted': f"{user_input['currency']} {amount}",
        'payment_terms': user_input['payment_terms'],
        'description_goods': user_input['description_goods'],
        'hsn_code': prod['hsn_code'],
        'country_of_origin': user_input['country_of_origin'],
        'country_consigned': user_input['country_consigned'],
        'port_of_loading': user_input['port_of_loading'],
        'invoice_no_date': user_input['invoice_no_date'],
        'a1_invoice_number': user_input['invoice_no_date'],
        'a1_invoice_date': user_input['a1_invoice_date'],
        'a1_invoice_no_date': f"{user_input['invoice_no_date']}AND {user_input['a1_invoice_date']}".strip(),
        'quantity': str(user_input['quantity']),
        'beneficiary_swift': ben['beneficiary_swift'],
        'beneficiary_name_address': ben['beneficiary_name_address'],
        'beneficiary_account_no': ben['beneficiary_account_no'],
        'beneficiary_bank_name_address': ben['beneficiary_bank_name_address'],
        'beneficiary_name_line1': ben_name_lines[0],
        'beneficiary_name_line2': ben_name_lines[1],
        'beneficiary_name_line3': ben_name_lines[2],
        'beneficiary_bank_line1': ben_bank_lines[0],
        'beneficiary_bank_line2': ben_bank_lines[1],
        'beneficiary_bank_line3': ben_bank_lines[2],
        'expected_shipment_date': exp_dt.strftime('%d.%m.%Y'),
        'debit_currency': currency_symbol(user_input['currency']),
        'debit_amount': amount,
        'mode_of_transport': 'AIR',
    }
    return payload


def build_sbi_pdf(user_input: dict, ben_df: pd.DataFrame, prod_df: pd.DataFrame):
    """Fill the new fillable SBI PDF. Returns (pdf_bytes, warnings)."""
    ben_row = ben_df[ben_df['beneficiary_account_no'] == user_input['beneficiary_account_no']]
    if ben_row.empty:
        raise ValueError('Selected account number not found in Beneficiary_Master')
    prod_row = prod_df[prod_df['description_goods'] == user_input['description_goods']]
    if prod_row.empty:
        raise ValueError('Selected product not found in Product_Master')

    form_dt = user_input['form_date']
    values, warnings = build_sbi_fields(
        user_input, ben_row.iloc[0].to_dict(), prod_row.iloc[0].to_dict(), form_dt, add_one_month(form_dt)
    )
    return fill_sbi_pdf(SBI_TEMPLATE, values), warnings


def render_docx(template_path: Path, context: dict) -> bytes:
    if not template_path.exists():
        raise FileNotFoundError(f'Template not found: {template_path}')
    doc = DocxTemplate(template_path)
    doc.render(context)
    bio = io.BytesIO()
    doc.save(bio)
    bio.seek(0)
    return bio.getvalue()


# ── UI ──────────────────────────────────────────────────────────────────────

st.title('SBI (PDF) and A1 (DOCX) Generator')
st.caption("Uses Google Sheets tabs Beneficiary_Master and Product_Master. SBI fills the bank's fillable PDF; A1 fills the Word template with docxtpl.")
st.info('Templates live in the templates folder: SBI_template.pdf (fillable SBI form) and A1_template.docx.')

try:
    ben_df, prod_df = load_master_data()
    st.success(f"Loaded {len(ben_df)} beneficiaries and {len(prod_df)} products from Google Sheets.")
except Exception as e:
    st.error(f'Failed to load Google Sheets masters: {e}')
    st.stop()

# Build a label for the dropdown: "Account No  |  Beneficiary Name (first line)"
def account_label(row):
    name_first = name_and_address_lines(row['beneficiary_name_address']).splitlines()[0] if row['beneficiary_name_address'] else ''
    return f"{row['beneficiary_account_no']}  |  {name_first}"

ben_df['_dropdown_label'] = ben_df.apply(account_label, axis=1)
account_options = ben_df['_dropdown_label'].tolist()
account_no_list = ben_df['beneficiary_account_no'].tolist()

with st.expander('Check every beneficiary in the sheet against the SBI boxes'):
    st.caption('Shows which beneficiaries need their address shortened (or cannot fit) on the new SBI form. '
               'The company name is never changed.')
    if st.button('Check beneficiaries', key='check_fit'):
        fit_report = pd.DataFrame(check_beneficiaries(ben_df.to_dict('records')))
        needs_attention = fit_report[~fit_report['fits as written']]
        st.write(f'{len(fit_report)} beneficiaries checked - {len(needs_attention)} need attention.')
        st.dataframe(needs_attention if len(needs_attention) else fit_report)

PAYMENT_TERMS = ['100% in Advance', 'Credit', '50% in advance', '30% in advance', '70% in advance']
payment_terms = st.selectbox('Payment Terms', PAYMENT_TERMS)
_pct = re.search(r'\d+', payment_terms)
# previous advance payments only exist when part of the invoice is paid in advance (below 100%)
needs_previous_advance = bool(_pct) and int(_pct.group(0)) < 100

selected_label = st.selectbox(
    'Beneficiary Account No.',
    options=account_options,
    help='Select account number — beneficiary details auto-filled from Google Sheets',
)
selected_ben = ben_df.iloc[account_options.index(selected_label)]
# City / ZIP / country boxes: the sheet columns if filled, otherwise read from the address.
# Anything the address does not give stays empty and has to be typed.
_found = parse_address(selected_ben['beneficiary_name_address'])
ben_defaults = {
    'city': str(selected_ben.get('beneficiary_city', '')).strip() or _found['city'],
    'zip': str(selected_ben.get('beneficiary_zip', '')).strip() or _found['zip'],
    'country': str(selected_ben.get('beneficiary_country', '')).strip() or _found['country'],
    'bank_country': str(selected_ben.get('beneficiary_bank_country', '')).strip(),
}
_acct_key = re.sub(r'\W+', '_', str(selected_ben['beneficiary_account_no']))  # new boxes per beneficiary

with st.form('docx_form'):
    col1, col2 = st.columns(2)

    with col1:
        form_date = st.date_input('Form date', value=date.today())
        currency = st.selectbox('Currency', ['USD', 'SGD', 'GBP', 'EURO'])
        amount = st.number_input('Amount', min_value=0.0, step=0.01, format='%.2f')

        description_goods = st.selectbox('Description of Goods', prod_df['description_goods'].dropna().astype(str).tolist())

    with col2:
        country_of_origin = st.text_input('Country of Origin')
        country_consigned = st.text_input('Country Consigned')
        port_of_loading = st.text_input('Port of Loading / Shipment / Airport of Departure')
        invoice_no_date = st.text_input('Invoice No. / Underlying Document No. and Date')
        a1_invoice_date = st.text_input('A1 Invoice Date (DD.MM.YY)')
        quantity = st.text_input('Quantity')
        incoterms = st.selectbox('Incoterms (SBI)', ['EX WORKS', 'FOB', 'FCA', 'CIF', 'CFR', 'CPT', 'CIP', 'DAP', 'DPU', 'DDP', 'FAS'])
        incoterms_place = st.text_input('Incoterms Place (SBI, optional)')
        place_of_shipment = st.text_input('Place of Shipment / Dispatch (SBI, blank = same as Port of Loading)')

    st.markdown('**SBI: beneficiary city / ZIP / country**')
    st.caption('Filled automatically when the beneficiary has them. If a box is empty, please type it.')
    e1, e2, e3, e4 = st.columns(4)
    beneficiary_city = e1.text_input('Beneficiary City', value=ben_defaults['city'], key=f'ben_city_{_acct_key}')
    beneficiary_zip = e2.text_input('ZIP Code', value=ben_defaults['zip'], key=f'ben_zip_{_acct_key}')
    beneficiary_country = e3.text_input('State & Country', value=ben_defaults['country'], key=f'ben_country_{_acct_key}')
    beneficiary_bank_country = e4.text_input('Bank country name (optional)', value=ben_defaults['bank_country'],
                                             key=f'ben_bank_country_{_acct_key}')

    previous_advances = []
    if needs_previous_advance:
        with st.expander('SBI: previous advance payments made for the same invoice', expanded=True):
            for i in range(1, 4):
                r1, r2, r3 = st.columns(3)
                prev_date = r1.text_input(f'Date {i} (DD.MM.YYYY)', key=f'prev_date_{i}')
                prev_amount = r2.text_input(f'Amount {i}', key=f'prev_amount_{i}')
                prev_ref = r3.text_input(f'Ref. No. {i}', key=f'prev_ref_{i}')
                if prev_date.strip() or prev_amount.strip() or prev_ref.strip():
                    previous_advances.append({'date': prev_date, 'amount': prev_amount, 'ref_no': prev_ref})

    submitted = st.form_submit_button('Generate SBI and A1')

if submitted:
    try:
        # Resolve account_no from selected label
        selected_idx = account_options.index(selected_label)
        selected_account_no = account_no_list[selected_idx]

        user_input = {
            'form_date': form_date,
            'currency': currency,
            'amount': amount,
            'beneficiary_account_no': selected_account_no,
            'payment_terms': payment_terms,
            'description_goods': description_goods,
            'country_of_origin': country_of_origin,
            'country_consigned': country_consigned,
            'port_of_loading': port_of_loading,
            'invoice_no_date': invoice_no_date,
            'a1_invoice_date': a1_invoice_date,
            'quantity': quantity,
            # SBI-only inputs (A1 does not use these)
            'incoterms': incoterms,
            'incoterms_place': incoterms_place,
            'place_of_shipment': place_of_shipment,
            'beneficiary_city': beneficiary_city,
            'beneficiary_zip': beneficiary_zip,
            'beneficiary_country': beneficiary_country,
            'beneficiary_bank_country': beneficiary_bank_country,
            'previous_advances': previous_advances,
        }

        payload = build_payload(user_input, ben_df, prod_df)

        sbi_bytes, sbi_warnings = build_sbi_pdf(user_input, ben_df, prod_df)
        a1_bytes = render_docx(A1_TEMPLATE, payload)

        safe_name = re.sub(r'[^A-Za-z0-9._-]+', '-', payload['invoice_no_date']).strip('-') or 'output'

        st.session_state['generated_docs'] = {
            'sbi_bytes': sbi_bytes,
            'a1_bytes': a1_bytes,
            'safe_name': safe_name,
            'warnings': sbi_warnings,
        }

        st.success('Files generated successfully. Use the download buttons below.')
    except Exception as e:
        st.error(f'Generation failed: {e}')

if 'generated_docs' in st.session_state:
    for msg in st.session_state['generated_docs'].get('warnings', []):
        st.warning(msg)
    st.markdown('### Downloads')
    d1, d2 = st.columns(2)
    with d1:
        st.download_button(
            'Download SBI PDF',
            data=st.session_state['generated_docs']['sbi_bytes'],
            file_name=f"SBI_{st.session_state['generated_docs']['safe_name']}.pdf",
            mime='application/pdf',
            key='download_sbi_pdf',
        )
    with d2:
        st.download_button(
            'Download A1 DOCX',
            data=st.session_state['generated_docs']['a1_bytes'],
            file_name=f"A1_{st.session_state['generated_docs']['safe_name']}.docx",
            mime='application/vnd.openxmlformats-officedocument.wordprocessingml.document',
            key='download_a1_docx',
        )