"""Read city, ZIP / postal code and country out of a free-text beneficiary address.

The Beneficiary_Master sheet keeps name + address as one block of text, but the new SBI form has
separate City / ZIP Code / State & Country boxes. This is a best-effort reader; the app shows what it
found so it can be checked, and anything typed in the app or stored in sheet columns wins over it.
"""
import re

COUNTRIES = """AFGHANISTAN|ALBANIA|ALGERIA|ANDORRA|ANGOLA|ARGENTINA|ARMENIA|AUSTRALIA|AUSTRIA|AZERBAIJAN|BAHAMAS|BAHRAIN|
BANGLADESH|BARBADOS|BELARUS|BELGIUM|BELIZE|BENIN|BHUTAN|BOLIVIA|BOSNIA AND HERZEGOVINA|BOTSWANA|BRAZIL|BRUNEI|
BULGARIA|CAMBODIA|CAMEROON|CANADA|CHILE|CHINA|COLOMBIA|COSTA RICA|CROATIA|CUBA|CYPRUS|CZECH REPUBLIC|DENMARK|
DOMINICAN REPUBLIC|ECUADOR|EGYPT|EL SALVADOR|ESTONIA|ETHIOPIA|FIJI|FINLAND|FRANCE|GEORGIA|GERMANY|GHANA|GREECE|
GUATEMALA|HONDURAS|HONG KONG|HUNGARY|ICELAND|INDIA|INDONESIA|IRAN|IRAQ|IRELAND|ISRAEL|ITALY|JAMAICA|JAPAN|JORDAN|
KAZAKHSTAN|KENYA|KUWAIT|KYRGYZSTAN|LAOS|LATVIA|LEBANON|LIBYA|LIECHTENSTEIN|LITHUANIA|LUXEMBOURG|MACAU|MADAGASCAR|
MALAYSIA|MALDIVES|MALTA|MAURITIUS|MEXICO|MOLDOVA|MONACO|MONGOLIA|MONTENEGRO|MOROCCO|MOZAMBIQUE|MYANMAR|NAMIBIA|
NEPAL|NETHERLANDS|NEW ZEALAND|NICARAGUA|NIGERIA|NORTH MACEDONIA|NORWAY|OMAN|PAKISTAN|PALESTINE|PANAMA|PARAGUAY|
PERU|PHILIPPINES|POLAND|PORTUGAL|QATAR|ROMANIA|RUSSIA|SAUDI ARABIA|SENEGAL|SERBIA|SINGAPORE|SLOVAKIA|SLOVENIA|
SOUTH AFRICA|SOUTH KOREA|SPAIN|SRI LANKA|SUDAN|SWEDEN|SWITZERLAND|SYRIA|TAIWAN|TAJIKISTAN|TANZANIA|THAILAND|
TUNISIA|TURKEY|TURKMENISTAN|UGANDA|UKRAINE|UNITED ARAB EMIRATES|UNITED KINGDOM|UNITED STATES|URUGUAY|UZBEKISTAN|
VENEZUELA|VIETNAM|YEMEN|ZAMBIA|ZIMBABWE""".replace('\n', '').split('|')

# spelling used in addresses -> name written on the form
ALIASES = {
    'USA': 'UNITED STATES', 'U.S.A': 'UNITED STATES', 'U.S.A.': 'UNITED STATES', 'US': 'UNITED STATES',
    'U.S.': 'UNITED STATES', 'UNITED STATES OF AMERICA': 'UNITED STATES', 'AMERICA': 'UNITED STATES',
    'UK': 'UNITED KINGDOM', 'U.K.': 'UNITED KINGDOM', 'GREAT BRITAIN': 'UNITED KINGDOM', 'ENGLAND': 'UNITED KINGDOM',
    'UAE': 'UNITED ARAB EMIRATES', 'U.A.E.': 'UNITED ARAB EMIRATES', 'HK': 'HONG KONG', 'P.R.C.': 'CHINA',
    'PRC': 'CHINA', "PEOPLE'S REPUBLIC OF CHINA": 'CHINA', 'P.R. CHINA': 'CHINA', 'KOREA': 'SOUTH KOREA',
    'REPUBLIC OF KOREA': 'SOUTH KOREA', 'VIET NAM': 'VIETNAM', 'TURKIYE': 'TURKEY', 'CZECHIA': 'CZECH REPUBLIC',
    'SG': 'SINGAPORE', 'KSA': 'SAUDI ARABIA',
}

# longest first so "UNITED STATES OF AMERICA" wins over "UNITED STATES"
_COUNTRY_NAMES = sorted({*COUNTRIES, *ALIASES}, key=len, reverse=True)
_CANONICAL = {**{c: c for c in COUNTRIES}, **ALIASES}

_ZIP_PATTERNS = [
    r'[A-Z]{1,2}\d[A-Z\d]?\s?\d[A-Z]{2}',      # UK  SW1A 1AA
    r'[A-Z]\d[A-Z]\s?\d[A-Z]\d',                # Canada  M5V 3L9
    r'\d{5}(?:-\d{4})?',                         # US  10003 / 10003-1234
    r'\d{6}',                                    # Singapore, India, China...
    r'\d{4}',                                    # Australia, Hong Kong-less 4 digit codes
]
_US_STATE = re.compile(r'(?:^|[\s,])([A-Z]{2})\s*$')


def _norm(text: str) -> str:
    return re.sub(r'[ \t]+', ' ', str(text or '').upper().replace('\r', '')).strip()


def find_country(text: str) -> str:
    """Country named in the address: one at the very end wins, otherwise the last one mentioned."""
    t = _norm(text)
    tail = re.sub(r'[\s,.;]+$', '', t)
    for name in _COUNTRY_NAMES:
        if re.search(rf'(?:^|[\s,;])(?:{re.escape(name)})$', tail):
            return _CANONICAL[name]
    best = ('', -1)
    for name in _COUNTRY_NAMES:
        for m in re.finditer(rf'(?<![A-Z0-9])(?:{re.escape(name)})(?![A-Z0-9])', t):
            if m.start() > best[1] and len(name) > 2:      # skip 2-letter codes (US, UK...) in the middle
                best = (_CANONICAL[name], m.start())
    return best[0]


def _strip_country(text: str, country: str) -> str:
    t = re.sub(r'[\s,.;]+$', '', _norm(text))
    for name in _COUNTRY_NAMES:
        if _CANONICAL[name] == country and re.search(rf'(?:^|[\s,;])(?:{re.escape(name)})$', t):
            return re.sub(rf'[\s,;]*(?:{re.escape(name)})$', '', t).strip(' ,;')
    return t


def find_zip(text: str):
    """(zip, start, end) of the most likely postal code, or ('', -1, -1)."""
    t = _norm(text)
    for pat in _ZIP_PATTERNS:
        matches = [m for m in re.finditer(rf'(?<![A-Z0-9#\-/])({pat})(?![A-Z0-9\-/])', t)]
        if not matches:
            continue
        # prefer a code that follows a 2-letter state ("NY 10003") or that ends the text/line
        for m in reversed(matches):
            before = t[:m.start()].rstrip()
            if re.search(r'(?:^|[\s,])[A-Z]{2}$', before) and pat.startswith(r'\d{5}'):
                return m.group(1), m.start(1), m.end(1)
        for m in reversed(matches):
            rest = t[m.end():]
            if not rest.strip(' ,.;\n') :
                return m.group(1), m.start(1), m.end(1)
        m = matches[-1]
        return m.group(1), m.start(1), m.end(1)
    return '', -1, -1


_STREET_WORDS = {'ST', 'STREET', 'AVE', 'AVENUE', 'RD', 'ROAD', 'BLVD', 'BOULEVARD', 'DR', 'DRIVE', 'LN', 'LANE',
                 'WAY', 'HWY', 'HIGHWAY', 'PKWY', 'PARKWAY', 'FL', 'FLOOR', 'STE', 'SUITE', 'UNIT', 'BLDG',
                 'BUILDING', 'TOWER', 'PLAZA', 'SQUARE', 'COURT', 'CT', 'PL', 'PLACE', 'TERRACE', 'DISTRICT'}
_DIRECTIONS = {'N', 'S', 'E', 'W', 'NE', 'NW', 'SE', 'SW'}


def _trailing_words(segment: str) -> str:
    """Trailing run of purely alphabetic words ('ROAD #05-01 SINGAPORE' -> 'SINGAPORE'),
    without street words in front ('MAIN ST CITY OF INDUSTRY' -> 'CITY OF INDUSTRY')."""
    run = []
    for w in reversed(segment.split()):
        if re.search(r'\d|#', w):
            break
        run.append(w)
    run.reverse()
    for i in range(len(run) - 1, -1, -1):            # cut at the last street word
        if run[i].strip('.,') in _STREET_WORDS:
            run = run[i + 1:]
            break
    while run and run[0].strip('.,') in _DIRECTIONS:
        run = run[1:]
    return ' '.join(run).strip(' ,.;')


def parse_address(text: str, fallback_country: str = '') -> dict:
    """Return {'city', 'zip', 'country'} (empty string when not found)."""
    t = _norm(text)
    country = find_country(t)
    body = _strip_country(t, country) if country else re.sub(r'[\s,.;]+$', '', t)

    zip_code, zs, ze = find_zip(body)
    city = ''
    after_words = body[ze:].strip(' ,;\n') if zip_code else ''
    if zip_code and after_words and not re.search(r'\d', after_words) and len(after_words.split()) <= 3:
        city = after_words                                    # "10115 BERLIN" / "79525 NEW YORK"
    elif zip_code:
        before = body[:zs].rstrip(' ,;\n')
        # the text before the ZIP: "..., NEW YORK, NY" / "... SINGAPORE" / "... CA"
        segments = [s.strip() for s in re.split(r'[,\n;]+', before) if s.strip()]
        if segments:
            last = segments[-1]
            words = last.split()
            if len(words) == 1 and re.fullmatch(r'[A-Z]{2}', words[0]) and len(segments) > 1:
                city = _trailing_words(segments[-2])           # "NEW YORK, NY 10003"
            else:
                run = _trailing_words(last)
                parts = run.split()
                if len(parts) > 1 and re.fullmatch(r'[A-Z]{2}', parts[-1]):
                    parts = parts[:-1]                           # "NEW YORK NY 10003"
                city = ' '.join(parts)
                if not city and len(segments) > 1:
                    city = _trailing_words(segments[-2])
    else:
        segments = [s.strip() for s in re.split(r'[,\n;]+', body) if s.strip()]
        if segments:
            city = _trailing_words(segments[-1]) if not re.search(r'\d', segments[-1]) else ''

    return {'city': city, 'zip': zip_code, 'country': country or _norm(fallback_country)}


# ---- name / address split ----------------------------------------------------------------------
_LEGAL_SUFFIX = re.compile(
    r'(?<![A-Z0-9])(?:(?:PTE|PVT|PRIVATE|CO|COMPANY|SDN)\.?,?\s+)?'
    r'(?:LTD|LIMITED|LLC|L\.L\.C|INC|CORP|CORPORATION|GMBH|LLP|PLC|BHD|FZE|FZCO)\b\.?',
    re.IGNORECASE)


def split_name_address(first_line: str):
    """Split 'IEF SPACES PTE. LTD 725 NORTH BRIDGE ROAD' into ('IEF SPACES PTE. LTD', '725 NORTH BRIDGE ROAD').

    The company name ends at its legal suffix (LTD, INC, LLC...); without one, the address is taken to
    start at the first word containing a digit. If nothing separates them the whole line is the name.
    """
    text = re.sub(r'\s+', ' ', str(first_line or '')).strip()
    digit = re.search(r'(?:(?<=\s)|^)\S*\d\S*', text)
    # the name ends at its first legal ending (LTD, INC, ...), even if a number appears inside the name
    ends = [m.end() for m in _LEGAL_SUFFIX.finditer(text)]
    cut = ends[0] if ends else (digit.start() if digit and digit.start() > 0 else len(text))
    name, address = text[:cut].strip(' ,;'), text[cut:].strip(' ,;')
    return name, address


def name_and_address_lines(value) -> str:
    """Sheet text with the company name alone on line 1 and the address from line 2 onwards."""
    lines = [x.strip() for x in str(value or '').splitlines() if x.strip()]
    if not lines:
        return ''
    name, address = split_name_address(lines[0])
    out = [name] + ([address] if address else []) + lines[1:]
    return '\n'.join(out)


def strip_trailing_country(text: str):
    """('4F Building, Shilong Town, Guangdong, China') -> ('4F Building, Shilong Town, Guangdong', 'CHINA').

    Only a country at the very end is removed. The text is otherwise returned exactly as written.
    """
    original = str(text or '').rstrip()
    body = re.sub(r'[\s,.;]+$', '', original)
    for name in _COUNTRY_NAMES:
        m = re.search(rf'(?:^|[\s,;])({re.escape(name)})$', body, re.IGNORECASE)
        if m:
            cut = m.start(1)
            rest = body[:cut].rstrip(' ,;')
            return rest, _CANONICAL[name]
    return original, ''
