import re, pandas as pd

# cl_cat groups that already identify one client (combine every row of that cl_cat)
CAT_CLIENT = {
    "FTPL": "Meesho (FTPL)", "FLIPKART": "Flipkart", "AMAZON": "Amazon", "NYKAA": "Nykaa", "AJIO": "Ajio",
    "KARTROCKET": "KartRocket", "SHIPROCKET": "Shiprocket", "NUSHOP": "Nushop", "NIMBUS": "Nimbus",
    "JIOMART": "JioMart", "MYNTRA": "Myntra", "HANDM": "H&M", "MAMAEARTH": "Mamaearth", "FEDEX": "FedEx",
    "SHIPSTREAK": "Shipstreak",
}
# explicit brand rules for Others / BFSI names (checked against the cleaned name, first match wins)
ALIASES = [
    (r"^SNAPDEAL", "Snapdeal"), (r"^FIRST ?CRY", "FirstCry"), (r"^PURPLLE", "Purplle"),
    (r"^MOSAIC", "Mosaic Wellness"), (r"^VELOCITY", "Velocity"), (r"^GOEX", "GoEx"),
    (r"^SHIPWAY", "Shipway"), (r"HOPSCOTCH", "Hopscotch"), (r"^SOULED ?STORE", "The Souled Store"),
    (r"^ANKW", "ANKW"), (r"^ITHINK", "iThink Logistics"), (r"^SHIPMOZO", "Shipmozo"), (r"^RAPIDSHYP", "RapidShyp"),
    (r"^TENSOR(?!TACTIC)", "Tensor"), (r"^SAVANA(?!ENTERPRISES)", "Savana"), (r"^RASHANBOX", "RashanBox"), (r"^PROZO", "Prozo"),
    (r"^FYND", "Fynd"), (r"^LANDMARK", "Landmark Group"), (r"^PHONEPE", "PhonePe"), (r"^AXIS(?!GLOBAL)", "Axis Bank"),
    (r"^CRED\b", "CRED"), (r"^THEJEWELLERY", "The Jewellery"), (r"^ZARA$", "Zara"), (r"^MCAFFEINE", "mCaffeine"),
    (r"^HEALTHKART", "HealthKart"), (r"^ESHOPBOX", "Eshopbox"), (r"^SHIPFAST", "Shipfast"), (r"^FRIDO", "Frido"),
    (r"^EFLOGISTICS", "EF Logistics"), (r"^SRMSP", "SRMSP"), (r"^SHP\b", "SHP"), (r"^SBI\b", "SBI Card"),
    (r"^ICICI", "ICICI Bank"), (r"^AUSMALL", "AU Small Finance Bank"), (r"^RBL", "RBL Bank"),
    (r"^HERBALIFE", "Herbalife"), (r"^LENSKART", "Lenskart"), (r"^PHYSICSWALLAH", "Physics Wallah"),
    (r"^1MG", "Tata 1mg"), (r"^APOLLO", "Apollo"), (r"^PHARMEASY", "PharmEasy"), (r"^NETMEDS", "Netmeds"),
    (r"^BOMBAYSHAVING", "Bombay Shaving Co"), (r"^BEWAKOOF", "Bewakoof"), (r"^CLOVIA", "Clovia"),
    (r"^ZIVAME", "Zivame"), (r"^TIRA BEAUTY", "Tira Beauty"), (r"^SHEIN", "Shein"), (r"^TRAYA\b", "Traya"),
    (r"^NAAPTOL", "Naaptol"), (r"^DECATHLON", "Decathlon"), (r"^IMAGINEMARKETING|^BOAT\b", "boAt"),
    (r"^SHIPDELIGHT", "ShipDelight"), (r"^SHIPEASO", "Shipeaso"), (r"^SELLOSHIP", "Selloship"),
    (r"^NESTASIA", "Nestasia"), (r"^PAYTM", "Paytm"), (r"^MAHINDRA", "Mahindra"), (r"^DISCOVERPILGRIM", "Discover Pilgrim"),
    (r"^MARKS\b", "Marks & Spencer"), (r"^TRENT", "Trent"), (r"^SMYTTEN", "Smytten"), (r"^HYPHEN", "Hyphen"),
]
SERVICE = r"SURFACE|EXPRESS|B2C|C2C|B2B|FRANCHISE|HEAVY|SMALL|LARGE|SPL|ENT|WH|NDD|SDD|RVP|PREPAID|COD|AIR|SE|SR|HD|DFS|MEPL|MMD|PPSL|PU|SERVICE|DROPDASH|TIER|LS|PV|BRAND|MENDIX|D2D|QUICK|NEW|DC|HOLD|RL|E2E|SB|DO|SECURED|NONSECURED|CARDS?|CREDIT|DEBIT|WELCOME|RTO|WALLET|PHARMA|HC|1MG HC"

def clean_name(raw):
    s = str(raw).strip()
    s = re.sub(r"^[0-9a-f]{6}-", "", s, flags=re.I)          # hex prefix on '-do' seller accounts
    s = re.sub(r"-do$", "", s, flags=re.I)
    s = re.sub(r"^DFS\s*-\s*", "", s, flags=re.I)
    s = re.sub(r"\s*-\s*(DFS|NDD)$", "", s, flags=re.I)
    s = s.upper()
    s = re.sub(r"\d+(\.\d+)?\s*(KG|KGS|GM|GMS|G)\b", " ", s)    # weight slabs
    s = re.sub(r"(\D)\d+(\s|$)", r"\1\2", s)                    # MOSAIC1 -> MOSAIC, ENT2 -> ENT
    s = re.sub(r"\b\d+\b", " ", s)                              # standalone numbers (SHP 50, SBI 0055725)
    words = [w for w in re.split(r"[\s_/]+", s) if w]
    while len(words) > 1 and re.fullmatch(SERVICE, words[-1]):  # strip trailing service / channel words
        words.pop()
    words = [w for w in words if not (len(words) > 1 and re.fullmatch(r"SURFACE|EXPRESS|B2C|C2C|FRANCHISE", w))]
    return " ".join(words).strip() or str(raw).strip().upper()

def combined_client(cl, cl_cat):
    cat = re.sub(r"[^A-Z]", "", str(cl_cat).upper())
    up = str(cl).strip().upper()
    cloud = re.match(r"^CLOUD\s*(\d+)", up)
    if cloud:  # CLOUD, CLOUD9, CLOUD13 are different clients (user confirmed)
        return f"Cloud{cloud.group(1)}", "name rule: CLOUD number kept (different clients)"
    if cat == "HANDM" and up.startswith("HANDMADE"):  # tagged HANDM in source but not H&M (user confirmed)
        return "Handmade", "HANDMADE accounts separated from H&M"
    if cat in CAT_CLIENT:
        return CAT_CLIENT[cat], f"cl_cat = {cl_cat}"
    c = clean_name(cl)
    for pat, name in ALIASES:
        if re.search(pat, c):
            return name, f"name rule {pat}"
    seller = re.match(r"^([0-9a-f]{6})-", str(cl).strip(), flags=re.I)
    if seller:  # '-do' seller accounts: different seller ids are different sellers even if the store name matches
        return f"{c.title()} [seller {seller.group(1).lower()}]", "seller account (own seller id)"
    return c.title(), "cleaned name (service / weight / channel suffix removed)"
