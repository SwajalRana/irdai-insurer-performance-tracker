"""
Master Insurer Name Normalization & Dimension Builder.

Why this file exists (for interviews!):
In IRDAI's Excel handbook, the exact same company appears with different spellings,
extra spaces, footnote symbols (*, #, ^, ^^, $, $$), or shortened names across tables:
  - "LIC ", "LIC of India", "Life Insurance Corporation of India" -> all mean LIC!
  - "Axis MaxLife  Insurance Company Ltd." (double space) vs "Axis Max Life"
  - "Exide Life Insurance Company Ltd.*" (merged into HDFC Life in Oct 2022)
  - "Zuno General Insurance Co. Ltd.$" (formerly Edelweiss General)
  - "Zurich Kotak General Insurance Co. (India) Ltd.$$" (formerly Kotak Mahindra General)

This module maps every raw name from any IRDAI sheet to one clean, consistent
canonical_name and insurer_id so all SQL tables can JOIN cleanly.
"""

import re
import pandas as pd


def clean_raw_label(name: str) -> str:
    """Strip footnote symbols, extra spaces, and stray quotes from a raw Excel cell."""
    if name is None:
        return ""
    text = str(name).replace("\n", " ").strip()
    # Remove trailing/leading footnote markers: *, #, ^, &, %, $, @, '
    text = re.sub(r"[\*\#\^\&\%\$\@']+", "", text)
    # Collapse multiple spaces into a single space
    text = re.sub(r"\s+", " ", text).strip()
    return text


def normalize_for_lookup(name: str) -> str:
    """Standardize punctuation and corporate suffixes (Ltd./Limited, Co./Company) for matching."""
    t = clean_raw_label(name).lower()
    t = t.replace(".", "").replace("-", " ")
    t = re.sub(r"\s+", " ", t).strip()
    # Normalize common legal suffixes so 'Ltd' == 'Limited' and 'Co' == 'Company'
    t = re.sub(r"\blimited\b", "ltd", t)
    t = re.sub(r"\bcompany\b", "co", t)
    return t


# Canonical insurer master list:
# Each entry: (insurer_id, canonical_name, segment, sector, status_note)
CANONICAL_INSURERS = [
    # ---------------- LIFE INSURERS (Part I) ----------------
    ("LIFE_LIC", "Life Insurance Corporation of India", "Life", "Public", "Active"),
    ("LIFE_ACKO", "Acko Life Insurance Ltd.", "Life", "Private", "Started FY 2023-24"),
    ("LIFE_ABSL", "Aditya Birla Sun Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_AGEAS", "Ageas Federal Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_AVIVA", "Aviva Life Insurance Co. India Ltd.", "Life", "Private", "Active"),
    ("LIFE_AXIS_MAX", "Axis Max Life Insurance Ltd.", "Life", "Private", "Renamed from Max Life Dec 2024"),
    ("LIFE_BAJAJ", "Bajaj Allianz Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_BANDHAN", "Bandhan Life Insurance Ltd.", "Life", "Private", "Renamed from Aegon Life Apr 2024"),
    ("LIFE_BHARTI_AXA", "Bharti AXA Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_CANARA_HSBC", "Canara HSBC Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_CREDITACCESS", "CreditAccess Life Insurance Ltd.", "Life", "Private", "Started FY 2023-24"),
    ("LIFE_EDELWEISS", "Edelweiss Life Insurance Co. Ltd.", "Life", "Private", "Renamed from Edelweiss Tokio Jun 2024"),
    ("LIFE_EXIDE", "Exide Life Insurance Co. Ltd.", "Life", "Private", "Merged into HDFC Life Oct 2022"),
    ("LIFE_FUTURE", "Future Generali India Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_GODIGIT", "Go Digit Life Insurance Ltd.", "Life", "Private", "Started FY 2023-24"),
    ("LIFE_HDFC", "HDFC Life Insurance Co. Ltd.", "Life", "Private", "Active (Absorbed Exide Life Oct 2022)"),
    ("LIFE_ICICI_PRU", "ICICI Prudential Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_INDIAFIRST", "IndiaFirst Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_KOTAK", "Kotak Mahindra Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_PNB_METLIFE", "PNB MetLife India Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_PRAMERICA", "Pramerica Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_RELIANCE", "Reliance Nippon Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_SAHARA", "Sahara India Life Insurance Co. Ltd.", "Life", "Private", "Business transferred to SBI Life Jun 2023"),
    ("LIFE_SBI", "SBI Life Insurance Co. Ltd.", "Life", "Private", "Active (Absorbed Sahara portfolio Jun 2023)"),
    ("LIFE_SHRIRAM", "Shriram Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_SUD", "Star Union Dai-ichi Life Insurance Co. Ltd.", "Life", "Private", "Active"),
    ("LIFE_TATA_AIA", "Tata AIA Life Insurance Co. Ltd.", "Life", "Private", "Active"),

    # ---------------- GENERAL & HEALTH INSURERS (Part II) ----------------
    # Public Sector General
    ("NL_NATIONAL", "National Insurance Co. Ltd.", "General", "Public", "Active"),
    ("NL_NEW_INDIA", "The New India Assurance Co. Ltd.", "General", "Public", "Active"),
    ("NL_ORIENTAL", "The Oriental Insurance Co. Ltd.", "General", "Public", "Active"),
    ("NL_UNITED_INDIA", "United India Insurance Co. Ltd.", "General", "Public", "Active"),

    # Private Sector General
    ("NL_ACKO", "Acko General Insurance Ltd.", "General", "Private", "Active"),
    ("NL_BAJAJ", "Bajaj Allianz General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_BHARTI_AXA", "Bharti AXA General Insurance Co. Ltd.", "General", "Private", "Demerged into ICICI Lombard Apr 2021"),
    ("NL_CHOLA", "Cholamandalam MS General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_FUTURE", "Future Generali India Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_GODIGIT", "Go Digit General Insurance Ltd.", "General", "Private", "Active"),
    ("NL_HDFC_ERGO", "HDFC ERGO General Insurance Co. Ltd.", "General", "Private", "Active (Merged L&T GI & HDFC ERGO Health)"),
    ("NL_HDFC_ERGO_PRE", "HDFC ERGO General Insurance Co. Ltd. (Pre-Merger)", "General", "Private", "Pre-2017 entity before L&T GI merger"),
    ("NL_ICICI_LOMBARD", "ICICI Lombard General Insurance Co. Ltd.", "General", "Private", "Active (Absorbed Bharti AXA GI Apr 2021)"),
    ("NL_IFFCO_TOKIO", "IFFCO Tokio General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_KSHEMA", "Kshema General Insurance Ltd.", "General", "Private", "Started FY 2023-24"),
    ("NL_LIBERTY", "Liberty General Insurance Ltd.", "General", "Private", "Active"),
    ("NL_MAGMA", "Magma HDI General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_NAVI", "Navi General Insurance Ltd.", "General", "Private", "Active"),
    ("NL_RAHEJA_QBE", "Raheja QBE General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_RELIANCE_GEN", "Reliance General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_ROYAL_SUNDARAM", "Royal Sundaram General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_SBI_GEN", "SBI General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_SHRIRAM_GEN", "Shriram General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_TATA_AIG", "Tata AIG General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_UNIVERSAL_SOMPO", "Universal Sompo General Insurance Co. Ltd.", "General", "Private", "Active"),
    ("NL_ZUNO", "Zuno General Insurance Co. Ltd.", "General", "Private", "Formerly Edelweiss General"),
    ("NL_ZURICH_KOTAK", "Zurich Kotak General Insurance Co. (India) Ltd.", "General", "Private", "Formerly Kotak Mahindra General"),

    # Specialized Insurers (Public)
    ("NL_AIC", "Agriculture Insurance Company of India Ltd.", "Specialized", "Public", "Active"),
    ("NL_ECGC", "ECGC Ltd.", "Specialized", "Public", "Active"),

    # Stand-alone Health Insurers (SAHI)
    ("SAHI_ADITYA_BIRLA", "Aditya Birla Health Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Active"),
    ("SAHI_CARE", "Care Health Insurance Ltd.", "Stand-Alone Health", "Private", "Active"),
    ("SAHI_GALAXY", "Galaxy Health and Allied Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Started FY 2024-25"),
    ("SAHI_HDFC_HEALTH", "HDFC ERGO Health Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Merged into HDFC ERGO General Mar 2020"),
    ("SAHI_MANIPAL_CIGNA", "ManipalCigna Health Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Active"),
    ("SAHI_NARAYANA", "Narayana Health Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Started FY 2024-25"),
    ("SAHI_NIVA_BUPA", "Niva Bupa Health Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Active"),
    ("SAHI_RELIANCE_HEALTH", "Reliance Health Insurance Ltd.", "Stand-Alone Health", "Private", "Stopped new business Nov 2019; portfolio moved to Reliance General"),
    ("SAHI_STAR", "Star Health & Allied Insurance Co. Ltd.", "Stand-Alone Health", "Private", "Active"),

    # Reinsurer (appears in Table 49 Solvency)
    ("RE_GIC", "General Insurance Corporation of India", "Reinsurance", "Public", "Active"),
]

# Lowercase raw aliases (after clean_raw_label) -> insurer_id
# Grouped by segment ("Life" vs "NonLife") to avoid any ambiguity between sister companies
# like "Acko Life" vs "Acko General" or "Future Generali Life" vs "Future Generali General".
ALIASES = {
    "Life": {
        "life insurance corporation of india": "LIFE_LIC",
        "lic of india": "LIFE_LIC",
        "lic": "LIFE_LIC",
        "acko life insurance ltd.": "LIFE_ACKO",
        "acko life insurance limited": "LIFE_ACKO",
        "acko life insurance company ltd.": "LIFE_ACKO",
        "acko life": "LIFE_ACKO",
        "acko": "LIFE_ACKO",
        "aditya birla sunlife insurance company ltd.": "LIFE_ABSL",
        "aditya birla sun life insurance company ltd.": "LIFE_ABSL",
        "aditya birla sun life": "LIFE_ABSL",
        "ageas federal life insurance company ltd.": "LIFE_AGEAS",
        "aegas federal life insurance company limited": "LIFE_AGEAS",  # IRDAI typo in Table 23 & 28!
        "ageas federal": "LIFE_AGEAS",
        "aviva life insurance company india ltd.": "LIFE_AVIVA",
        "aviva": "LIFE_AVIVA",
        "axis maxlife insurance company ltd.": "LIFE_AXIS_MAX",
        "axis max life insurance company ltd": "LIFE_AXIS_MAX",
        "axis max life": "LIFE_AXIS_MAX",
        "bajaj allianz life insurance company ltd.": "LIFE_BAJAJ",
        "bajaj allianz life insurance co ltd": "LIFE_BAJAJ",
        "bajaj allianz": "LIFE_BAJAJ",
        "bandhan life insurance company ltd.": "LIFE_BANDHAN",
        "bandhan life insurance company limited": "LIFE_BANDHAN",
        "bandhan": "LIFE_BANDHAN",
        "aegon life": "LIFE_BANDHAN",
        "bharti axa life insurance company ltd.": "LIFE_BHARTI_AXA",
        "bharti-axa life insurance co ltd": "LIFE_BHARTI_AXA",
        "bharti axa": "LIFE_BHARTI_AXA",
        "canara hsbc life insurance company ltd.": "LIFE_CANARA_HSBC",
        "canara hsbc": "LIFE_CANARA_HSBC",
        "creditaccess life insurance ltd.": "LIFE_CREDITACCESS",
        "credit access life insurance ltd": "LIFE_CREDITACCESS",
        "credit access life insurance company limited": "LIFE_CREDITACCESS",
        "credit access life": "LIFE_CREDITACCESS",
        "credit access": "LIFE_CREDITACCESS",
        "edelweiss tokio life insurance company ltd.": "LIFE_EDELWEISS",
        "edelweiss tokio life insurance co. ltd.": "LIFE_EDELWEISS",
        "edelweiss life": "LIFE_EDELWEISS",
        "exide life insurance company ltd.": "LIFE_EXIDE",
        "exide life": "LIFE_EXIDE",
        "future generali india life insurance company ltd.": "LIFE_FUTURE",
        "future generali india life insurance company limited": "LIFE_FUTURE",
        "future generali": "LIFE_FUTURE",
        "go digit life insurance limited": "LIFE_GODIGIT",
        "go digit life insurance company limited": "LIFE_GODIGIT",
        "go digit life insurance company ltd.": "LIFE_GODIGIT",
        "godigit life": "LIFE_GODIGIT",
        "hdfc life insurance company ltd.": "LIFE_HDFC",
        "hdfc life": "LIFE_HDFC",
        "icici prudential life insurance company ltd.": "LIFE_ICICI_PRU",
        "icici prudential": "LIFE_ICICI_PRU",
        "indiafirst life insurance company ltd.": "LIFE_INDIAFIRST",
        "indiafirst life insurance company limited": "LIFE_INDIAFIRST",
        "india first": "LIFE_INDIAFIRST",
        "kotak mahindra life insurance ltd.": "LIFE_KOTAK",
        "kotak mahindra om life insurance co. ltd.": "LIFE_KOTAK",
        "kotak mahindra": "LIFE_KOTAK",
        "pnb metlife india insurance company ltd.": "LIFE_PNB_METLIFE",
        "pnb metlife india insurance co. ltd.": "LIFE_PNB_METLIFE",
        "pnb met life": "LIFE_PNB_METLIFE",
        "pramerica life insurance company ltd.": "LIFE_PRAMERICA",
        "pramerica life insurance company limited": "LIFE_PRAMERICA",
        "pramerica life": "LIFE_PRAMERICA",
        "reliance nippon life insurance company ltd.": "LIFE_RELIANCE",
        "reliance nippon life insurance company ltd": "LIFE_RELIANCE",
        "reliance nippon": "LIFE_RELIANCE",
        "sahara india life insurance company ltd.": "LIFE_SAHARA",
        "sahara": "LIFE_SAHARA",
        "sbi life insurance company ltd.": "LIFE_SBI",
        "sbi life insurance company limited": "LIFE_SBI",
        "sbi life": "LIFE_SBI",
        "shriram life insurance company ltd.": "LIFE_SHRIRAM",
        "shriram life insurance co. ltd.": "LIFE_SHRIRAM",
        "shriram": "LIFE_SHRIRAM",
        "star union dai-ichi life insurance company ltd.": "LIFE_SUD",
        "star union dai-ichi life insurance company": "LIFE_SUD",
        "star union": "LIFE_SUD",
        "tata aia life insurance company ltd.": "LIFE_TATA_AIA",
        "tata aia life insurance co. ltd": "LIFE_TATA_AIA",
        "tata aia": "LIFE_TATA_AIA",
    },
    "NonLife": {
        "national insurance co. ltd.": "NL_NATIONAL",
        "national": "NL_NATIONAL",
        "the new india assurance co. ltd.": "NL_NEW_INDIA",
        "new india": "NL_NEW_INDIA",
        "the oriental insurance co. ltd.": "NL_ORIENTAL",
        "oriental": "NL_ORIENTAL",
        "united india insurance co. ltd.": "NL_UNITED_INDIA",
        "united india": "NL_UNITED_INDIA",
        "acko general insurance ltd.": "NL_ACKO",
        "acko general": "NL_ACKO",
        "bajaj allianz general insurance co. ltd.": "NL_BAJAJ",
        "bajaj allianz": "NL_BAJAJ",
        "bharti axa general insurance co. ltd.": "NL_BHARTI_AXA",
        "bharti axa": "NL_BHARTI_AXA",
        "cholamandalam ms general insurance co. ltd.": "NL_CHOLA",
        "cholamandalam": "NL_CHOLA",
        "future generali india insurance co. ltd.": "NL_FUTURE",
        "future generali": "NL_FUTURE",
        "go digit general insurance ltd.": "NL_GODIGIT",
        "go digit": "NL_GODIGIT",
        "hdfc ergo general insurance co. ltd.": "NL_HDFC_ERGO",
        "hdfc ergo": "NL_HDFC_ERGO",
        "l&t general insurance co. ltd.": "NL_HDFC_ERGO",
        "icici lombard general insurance co. ltd.": "NL_ICICI_LOMBARD",
        "icici lombard": "NL_ICICI_LOMBARD",
        "iffco tokio general insurance co. ltd.": "NL_IFFCO_TOKIO",
        "iffco tokio": "NL_IFFCO_TOKIO",
        "kshema general insurance limited": "NL_KSHEMA",
        "kshema general insurance co. ltd.": "NL_KSHEMA",
        "kshema": "NL_KSHEMA",
        "liberty general insurance ltd.": "NL_LIBERTY",
        "liberty general": "NL_LIBERTY",
        "magma general insurance co. ltd.": "NL_MAGMA",
        "magma hdi general insurance co. ltd.": "NL_MAGMA",
        "magma": "NL_MAGMA",
        "navi general insurance limited": "NL_NAVI",
        "navi": "NL_NAVI",
        "raheja qbe general insurance co. ltd.": "NL_RAHEJA_QBE",
        "raheja qbe": "NL_RAHEJA_QBE",
        "reliance general insurance co. ltd.": "NL_RELIANCE_GEN",
        "reliance": "NL_RELIANCE_GEN",
        "royal sundaram general insurance co. ltd.": "NL_ROYAL_SUNDARAM",
        "royal sundaram": "NL_ROYAL_SUNDARAM",
        "sbi general insurance co. ltd.": "NL_SBI_GEN",
        "sbi general": "NL_SBI_GEN",
        "shriram general insurance co. ltd.": "NL_SHRIRAM_GEN",
        "shriram": "NL_SHRIRAM_GEN",
        "tata aig general insurance co. ltd.": "NL_TATA_AIG",
        "tata aig": "NL_TATA_AIG",
        "universal sompo general insurance co. ltd.": "NL_UNIVERSAL_SOMPO",
        "universal sompo": "NL_UNIVERSAL_SOMPO",
        "zuno general insurance co. ltd.": "NL_ZUNO",
        "zuno general insurance co. ltd": "NL_ZUNO",
        "zuno": "NL_ZUNO",
        "zurich kotak general insurance co. (india) ltd.": "NL_ZURICH_KOTAK",
        "zurich kotak general insurance company (india) ltd": "NL_ZURICH_KOTAK",
        "zurich kotak": "NL_ZURICH_KOTAK",
        "kotak mahindra general insurance co. ltd.": "NL_ZURICH_KOTAK",
        "agriculture insurance company of india ltd.": "NL_AIC",
        "aic": "NL_AIC",
        "ecgc ltd.": "NL_ECGC",
        "ecgc": "NL_ECGC",
        "aditya birla health insurance co. ltd.": "SAHI_ADITYA_BIRLA",
        "aditya birla": "SAHI_ADITYA_BIRLA",
        "care health insurance ltd.": "SAHI_CARE",
        "care health": "SAHI_CARE",
        "galaxy health and allied insurance company limited": "SAHI_GALAXY",
        "galaxy health": "SAHI_GALAXY",
        "hdfc ergo health insurance co. ltd.": "SAHI_HDFC_HEALTH",
        "hdfc ergo health": "SAHI_HDFC_HEALTH",
        "manipalcigna health insurance co. ltd.": "SAHI_MANIPAL_CIGNA",
        "manipalcigna": "SAHI_MANIPAL_CIGNA",
        "narayana health insurance co. ltd": "SAHI_NARAYANA",
        "narayana health insurance co. ltd.": "SAHI_NARAYANA",
        "narayana health insurance ltd": "SAHI_NARAYANA",
        "narayana health": "SAHI_NARAYANA",
        "niva bupa health insurance co. ltd.": "SAHI_NIVA_BUPA",
        "niva bupa": "SAHI_NIVA_BUPA",
        "reliance health insurance ltd.": "SAHI_RELIANCE_HEALTH",
        "reliance health": "SAHI_RELIANCE_HEALTH",
        "star health & allied insurance co. ltd.": "SAHI_STAR",
        "star health": "SAHI_STAR",
        "general insurance corporation of india": "RE_GIC",
    },
}


_NORMALIZED_ALIASES = {
    family: {normalize_for_lookup(k): v for k, v in mapping.items()}
    for family, mapping in ALIASES.items()
}


def resolve_insurer(raw_name: str, family: str, pre_merger_double_caret: bool = False) -> str:
    """
    Map a raw insurer label to its canonical insurer_id.
    Note: In Tables 40 and 49, 'HDFC ERGO General Insurance Co. Ltd.^' (row 15) is the
    pre-2017 entity before merging with L&T GI ('HDFC ERGO General Insurance Co. Ltd.^^').
    """
    if family == "NonLife" and raw_name and "^" in str(raw_name) and "^^" not in str(raw_name):
        return "NL_HDFC_ERGO_PRE"

    cleaned = normalize_for_lookup(raw_name)
    mapping = _NORMALIZED_ALIASES[family]
    if cleaned not in mapping:
        raise ValueError(f"Unmapped {family} insurer name: raw={raw_name!r}, normalized={cleaned!r}")
    return mapping[cleaned]


def build_dim_insurer() -> pd.DataFrame:
    """Return the master dimension table of all canonical insurers."""
    return pd.DataFrame(
        CANONICAL_INSURERS,
        columns=["insurer_id", "canonical_name", "segment", "sector", "status_note"],
    )
