import re
def alnum(s): return re.sub(r"[^a-z0-9]", "", s.lower())

STRIP = r"\b(SURFACE|EXPRESS|B2C|C2C|B2B|FRANCHISE|SMALL|HEAVY|AIR|LARGE|E2E|SB|CONSOL|REVERSE|RVP|WH|FWD|PVT|LTD|PRIVATE|LIMITED|QC|COD|PREPAID|NEW)\b"
def keys(acc):
    """candidate normalised keys for an account name"""
    a = acc.strip()
    m = re.match(r"^[0-9a-f]{6}-(.*)-do$", a, re.I)
    ks = []
    if m:
        core = m.group(1); ks.append(alnum(core)[:20]); ks.append(alnum(core))
    b = re.sub(STRIP, " ", a, flags=re.I)
    b = re.sub(r"\b\d+[A-Z]*\b", " ", b)
    ks += [alnum(b), alnum(a)]
    return [k for k in dict.fromkeys(ks) if k]

FAMILY = {
    "Shiprocket": r"^SRMSP|SHIPROCKET|BIGFOOT RETAIL|^SR BFSI|^SR ", "Axis Bank": r"AXIS(BANK|DEBIT|WELCOME|CB)|^Axis (Debit|Welcome|Credit)",
    "Herbalife": r"HERBALIFE", "HealthKart": r"HEALTHKART", "SBI Card": r"^SBI\b|SBI CARD", "H&M": r"^HANDM|H&M",
    "Velocity": r"VELOCITY", "Tata 1mg": r"1MG", "Pilgrim": r"PILGRIM", "Exyte Solutions": r"EXYTE", "The Souled Store": r"SOULED",
    "boAt (Imagine Marketing)": r"\bBOAT\b|IMAGINE ?MARKETING", "Plum": r"PLUM", "Ayurveda (various)": r"AYURVED", "Herbal (various)": r"HERBAL(?!IFE)",
    "Onestop": r"ONESTO", "Quickship": r"QUICKSHIP", "Atiya Herbs": r"ATIYA", "Uniqlo": r"UNIQLO", "Vijaya": r"^VIJAYA", "Hopscotch": r"HOPSCOTCH",
    "Delta Brands": r"^DELTA", "Gautam": r"^GAUTAM", "Akexpress": r"^AK ?EXPRESS", "Galaxy Enterprises": r"GALAXY", "Healthunbox250dry": r"HEALTHUNBOX",
}

