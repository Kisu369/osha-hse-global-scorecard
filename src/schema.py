"""Regulatory schema, site catalog (56 global sites), and scoring logic for the
Multi-Region Regulatory Compliance & Audit Tracker (OSHA & HSE Global Scorecard).
"""

from __future__ import annotations

from dataclasses import dataclass
from typing import Dict, List, Tuple


OSHA_BASE_HOURS = 200_000.0
ISO_BASE_HOURS = 1_000_000.0
ISO_TO_OSHA_FACTOR = OSHA_BASE_HOURS / ISO_BASE_HOURS  # 0.2

SLA_TARGET_LAG_DAYS = 5.0

# Industry / corporate benchmark thresholds (per 200,000 hours)
BENCHMARK_TRIR = 1.50
BENCHMARK_DART = 0.85
BENCHMARK_LTIR = 0.60


@dataclass(frozen=True)
class SiteSpec:
    site_id: str
    site_name: str
    region: str
    country: str
    iso3: str
    city: str
    latitude: float
    longitude: float
    facility_type: str
    regulatory_framework: str
    native_denominator: float
    headcount: int
    base_risk_profile: float  # 0.6 (very safe) to 1.8 (elevated operational hazard)


# 56 realistic global industrial, manufacturing, logistics, R&D, and energy sites
# across 4 regions (NA: 18, EMEA: 16, APAC: 14, LATAM: 8) = 56 sites ("50+ Sites").
GLOBAL_SITES: List[SiteSpec] = [
    # --- North America (18 sites) --- OSHA 29 CFR 1904 / CCOHS (200,000 hrs) ---
    SiteSpec("NA-US-01", "Houston Gulf Refinery & Logistics", "NA", "United States", "USA", "Houston, TX", 29.7604, -95.3698, "Chemical & Refining", "OSHA 29 CFR 1904", 200_000.0, 480, 1.35),
    SiteSpec("NA-US-02", "Chicago Midwest Fulfillment Hub", "NA", "United States", "USA", "Chicago, IL", 41.8781, -87.6298, "Distribution Center", "OSHA 29 CFR 1904", 200_000.0, 620, 1.15),
    SiteSpec("NA-US-03", "Detroit Precision Assembly Plant", "NA", "United States", "USA", "Detroit, MI", 42.3314, -83.0458, "Heavy Manufacturing", "OSHA 29 CFR 1904", 200_000.0, 740, 1.45),
    SiteSpec("NA-US-04", "Phoenix Semiconductor Cleanroom", "NA", "United States", "USA", "Phoenix, AZ", 33.4484, -112.0740, "High-Tech Fab", "OSHA 29 CFR 1904", 200_000.0, 510, 0.72),
    SiteSpec("NA-US-05", "Atlanta Southeast Cold Chain", "NA", "United States", "USA", "Atlanta, GA", 33.7490, -84.3880, "Cold Logistics", "OSHA 29 CFR 1904", 200_000.0, 390, 1.18),
    SiteSpec("NA-US-06", "Seattle Port Terminal Operations", "NA", "United States", "USA", "Seattle, WA", 47.6062, -122.3321, "Marine Terminal", "OSHA 29 CFR 1917", 200_000.0, 340, 1.32),
    SiteSpec("NA-US-07", "Dallas Regional Distribution Hub", "NA", "United States", "USA", "Dallas, TX", 32.7767, -96.7970, "Distribution Center", "OSHA 29 CFR 1904", 200_000.0, 530, 0.98),
    SiteSpec("NA-US-08", "Pittsburgh Steel & Fabrication", "NA", "United States", "USA", "Pittsburgh, PA", 40.4406, -79.9959, "Heavy Manufacturing", "OSHA 29 CFR 1904", 200_000.0, 410, 1.58),
    SiteSpec("NA-US-09", "Charlotte Packaging & Converting", "NA", "United States", "USA", "Charlotte, NC", 35.2271, -80.8431, "Light Manufacturing", "OSHA 29 CFR 1904", 200_000.0, 295, 0.92),
    SiteSpec("NA-US-10", "Denver Mountain Fleet Depot", "NA", "United States", "USA", "Denver, CO", 39.7392, -104.9903, "Fleet & Maintenance", "OSHA 29 CFR 1904", 200_000.0, 260, 1.08),
    SiteSpec("NA-US-11", "Newark Northeast Port Warehouse", "NA", "United States", "USA", "Newark, NJ", 40.7357, -74.1724, "Distribution Center", "OSHA 29 CFR 1904", 200_000.0, 580, 1.26),
    SiteSpec("NA-US-12", "Los Angeles Intermodal Yard", "NA", "United States", "USA", "Los Angeles, CA", 34.0522, -118.2437, "Intermodal Logistics", "Cal/OSHA Title 8", 200_000.0, 640, 1.22),
    SiteSpec("NA-US-13", "Columbus Automated Sortation", "NA", "United States", "USA", "Columbus, OH", 39.9612, -82.9988, "Distribution Center", "OSHA 29 CFR 1904", 200_000.0, 450, 0.85),
    SiteSpec("NA-US-14", "Baton Rouge Specialty Chemicals", "NA", "United States", "USA", "Baton Rouge, LA", 30.4515, -91.1871, "Chemical & Refining", "OSHA PSM 1910.119", 200_000.0, 370, 1.52),
    SiteSpec("NA-CA-15", "Toronto Ontario Assembly", "NA", "Canada", "CAN", "Toronto, ON", 43.6532, -79.3832, "Light Manufacturing", "OHSA Ontario / CCOHS", 200_000.0, 430, 0.88),
    SiteSpec("NA-CA-16", "Vancouver Pacific Gateway", "NA", "Canada", "CAN", "Vancouver, BC", 49.2827, -123.1207, "Marine Terminal", "WorkSafeBC / CCOHS", 200_000.0, 310, 1.05),
    SiteSpec("NA-CA-17", "Edmonton Energy Services Yard", "NA", "Canada", "CAN", "Edmonton, AB", 53.5461, -113.4938, "Energy Services", "Alberta OHS Code", 200_000.0, 285, 1.44),
    SiteSpec("NA-CA-18", "Montreal Pharma & BioLab", "NA", "Canada", "CAN", "Montreal, QC", 45.5017, -73.5673, "Pharma & R&D", "CNESST Quebec", 200_000.0, 320, 0.70),

    # --- EMEA (16 sites) --- EU-OSHA / ISO 45001 / HSE UK (1,000,000 hrs) ---
    SiteSpec("EM-UK-01", "Birmingham Midlands Plant", "EMEA", "United Kingdom", "GBR", "Birmingham", 52.4862, -1.8904, "Heavy Manufacturing", "UK HSE RIDDOR / ISO 45001", 1_000_000.0, 460, 1.02),
    SiteSpec("EM-UK-02", "London Thames Gateway Hub", "EMEA", "United Kingdom", "GBR", "London", 51.5074, -0.1278, "Distribution Center", "UK HSE RIDDOR / ISO 45001", 1_000_000.0, 520, 0.86),
    SiteSpec("EM-DE-03", "Munich Industrial Automation", "EMEA", "Germany", "DEU", "Munich", 48.1351, 11.5820, "Precision Manufacturing", "DGUV / ISO 45001", 1_000_000.0, 590, 0.74),
    SiteSpec("EM-DE-04", "Hamburg North Sea Logistics", "EMEA", "Germany", "DEU", "Hamburg", 53.5511, 9.9937, "Marine Terminal", "DGUV / ISO 45001", 1_000_000.0, 410, 1.12),
    SiteSpec("EM-NL-05", "Rotterdam Europort Terminal", "EMEA", "Netherlands", "NLD", "Rotterdam", 51.9244, 4.4777, "Chemical & Refining", "Arbowet / ISO 45001", 1_000_000.0, 490, 1.19),
    SiteSpec("EM-FR-06", "Lyon Rhone Valley Components", "EMEA", "France", "FRA", "Lyon", 45.7640, 4.8357, "Light Manufacturing", "Code du Travail / ISO 45001", 1_000_000.0, 360, 0.94),
    SiteSpec("EM-FR-07", "Paris Roissy Air Cargo Hub", "EMEA", "France", "FRA", "Paris", 48.8566, 2.3522, "Air Cargo Logistics", "Code du Travail / ISO 45001", 1_000_000.0, 430, 0.99),
    SiteSpec("EM-ES-08", "Madrid Iberian Distribution", "EMEA", "Spain", "ESP", "Madrid", 40.4168, -3.7038, "Distribution Center", "INSST PRL / ISO 45001", 1_000_000.0, 340, 1.06),
    SiteSpec("EM-IT-09", "Milan Lombardy Machinery", "EMEA", "Italy", "ITA", "Milan", 45.4642, 9.1900, "Heavy Manufacturing", "D.Lgs 81/08 / ISO 45001", 1_000_000.0, 380, 1.24),
    SiteSpec("EM-PL-10", "Warsaw Central Fulfillment", "EMEA", "Poland", "POL", "Warsaw", 52.2297, 21.0122, "Distribution Center", "PIP Poland / ISO 45001", 1_000_000.0, 540, 1.30),
    SiteSpec("EM-PL-11", "Wroclaw Battery Assembly", "EMEA", "Poland", "POL", "Wroclaw", 51.1079, 17.0385, "High-Tech Fab", "PIP Poland / ISO 45001", 1_000_000.0, 470, 1.28),
    SiteSpec("EM-SE-12", "Gothenburg Nordic Robotics", "EMEA", "Sweden", "SWE", "Gothenburg", 57.7089, 11.9746, "Precision Manufacturing", "AFS Sweden / ISO 45001", 1_000_000.0, 310, 0.65),
    SiteSpec("EM-IE-13", "Dublin Biopharma Operations", "EMEA", "Ireland", "IRL", "Dublin", 53.3498, -6.2603, "Pharma & R&D", "HSA Ireland / ISO 45001", 1_000_000.0, 350, 0.68),
    SiteSpec("EM-AE-14", "Dubai Jebel Ali Logistics", "EMEA", "United Arab Emirates", "ARE", "Dubai", 25.2048, 55.2708, "Marine Terminal", "DM / OSHAD / ISO 45001", 1_000_000.0, 480, 1.21),
    SiteSpec("EM-SA-15", "Jubail Petrochemical Annex", "EMEA", "Saudi Arabia", "SAU", "Jubail", 27.0112, 49.6583, "Chemical & Refining", "Royal Commission HSE / ISO 45001", 1_000_000.0, 420, 1.49),
    SiteSpec("EM-ZA-16", "Johannesburg Mining Supply", "EMEA", "South Africa", "ZAF", "Johannesburg", -26.2041, 28.0473, "Heavy Manufacturing", "OHSA SA / ISO 45001", 1_000_000.0, 390, 1.55),

    # --- APAC (14 sites) --- MOM / JISHA / SafeWork / DISH (1,000,000 hrs) ---
    SiteSpec("AP-SG-01", "Singapore Jurong Chemical Hub", "APAC", "Singapore", "SGP", "Singapore", 1.3521, 103.8198, "Chemical & Refining", "SG MOM WSH Act", 1_000_000.0, 440, 0.78),
    SiteSpec("AP-JP-02", "Tokyo Keihin Automation", "APAC", "Japan", "JPN", "Tokyo", 35.6762, 139.6503, "Precision Manufacturing", "JISHA / MHLW", 1_000_000.0, 530, 0.64),
    SiteSpec("AP-JP-03", "Osaka Kansai Logistics", "APAC", "Japan", "JPN", "Osaka", 34.6937, 135.5023, "Distribution Center", "JISHA / MHLW", 1_000_000.0, 390, 0.72),
    SiteSpec("AP-KR-04", "Seoul Incheon Electronics", "APAC", "South Korea", "KOR", "Incheon", 37.4563, 126.7052, "High-Tech Fab", "KOSHA / SAPA", 1_000_000.0, 610, 0.88),
    SiteSpec("AP-IN-05", "Pune Chakan Automotive", "APAC", "India", "IND", "Pune", 18.5204, 73.8567, "Heavy Manufacturing", "Factories Act / DISH", 1_000_000.0, 720, 1.42),
    SiteSpec("AP-IN-06", "Chennai Sriperumbudur Plant", "APAC", "India", "IND", "Chennai", 13.0827, 80.2707, "Heavy Manufacturing", "Factories Act / DISH", 1_000_000.0, 650, 1.36),
    SiteSpec("AP-IN-07", "Bengaluru R&D & Testing Lab", "APAC", "India", "IND", "Bengaluru", 12.9716, 77.5946, "Pharma & R&D", "OSHWC Code / ISO 45001", 1_000_000.0, 410, 0.80),
    SiteSpec("AP-IN-08", "Mumbai Nhava Sheva CFS", "APAC", "India", "IND", "Mumbai", 19.0760, 72.8777, "Marine Terminal", "Dock Workers Safety Regs", 1_000_000.0, 490, 1.50),
    SiteSpec("AP-CN-09", "Shanghai Pudong Assembly", "APAC", "China", "CHN", "Shanghai", 31.2304, 121.4737, "Precision Manufacturing", "PRC Work Safety Law", 1_000_000.0, 780, 1.09),
    SiteSpec("AP-CN-10", "Shenzhen Baoan Electronics", "APAC", "China", "CHN", "Shenzhen", 22.5431, 114.0579, "High-Tech Fab", "PRC Work Safety Law", 1_000_000.0, 690, 1.04),
    SiteSpec("AP-AU-11", "Sydney Western Distribution", "APAC", "Australia", "AUS", "Sydney", -33.8688, 151.2093, "Distribution Center", "SafeWork NSW WHS", 1_000_000.0, 350, 0.90),
    SiteSpec("AP-AU-12", "Perth Pilbara Logistics Base", "APAC", "Australia", "AUS", "Perth", -31.9505, 115.8605, "Energy Services", "WorkSafe WA WHS", 1_000_000.0, 320, 1.34),
    SiteSpec("AP-VN-13", "Ho Chi Minh Industrial Park", "APAC", "Vietnam", "VNM", "Ho Chi Minh City", 10.8231, 106.6297, "Light Manufacturing", "MOLISA OSH Law", 1_000_000.0, 560, 1.38),
    SiteSpec("AP-TH-14", "Bangkok Eastern Seaboard", "APAC", "Thailand", "THA", "Bangkok", 13.7563, 100.5018, "Light Manufacturing", "DLPW OSH Act", 1_000_000.0, 470, 1.25),

    # --- LATAM (8 sites) --- STPS Mexico / Brazil NR / SUSESO (Mixed 200k & 1M) ---
    SiteSpec("LA-MX-01", "Monterrey Apodaca Plant", "LATAM", "Mexico", "MEX", "Monterrey", 25.6866, -100.3161, "Heavy Manufacturing", "NOM-019-STPS", 200_000.0, 580, 1.39),
    SiteSpec("LA-MX-02", "Guadalajara Electronics Park", "LATAM", "Mexico", "MEX", "Guadalajara", 20.6597, -103.3496, "High-Tech Fab", "NOM-019-STPS", 200_000.0, 440, 0.96),
    SiteSpec("LA-MX-03", "Mexico City Central Depot", "LATAM", "Mexico", "MEX", "Mexico City", 19.4326, -99.1332, "Distribution Center", "NOM-030-STPS", 200_000.0, 490, 1.24),
    SiteSpec("LA-BR-04", "Sao Paulo ABC Manufacturing", "LATAM", "Brazil", "BRA", "Sao Paulo", -23.5505, -46.6333, "Heavy Manufacturing", "Brazil NR-12 / eSocial", 1_000_000.0, 630, 1.48),
    SiteSpec("LA-BR-05", "Manaus Industrial Free Zone", "LATAM", "Brazil", "BRA", "Manaus", -3.1190, -60.0217, "Light Manufacturing", "Brazil NR-35 / eSocial", 1_000_000.0, 410, 1.56),
    SiteSpec("LA-BR-06", "Rio de Janeiro Offshore Base", "LATAM", "Brazil", "BRA", "Rio de Janeiro", -22.9068, -43.1729, "Marine Terminal", "Brazil NR-30 / ANP", 1_000_000.0, 360, 1.41),
    SiteSpec("LA-CL-07", "Santiago Andean Supply Hub", "LATAM", "Chile", "CHL", "Santiago", -33.4489, -70.6693, "Energy Services", "Ley 16.744 / SUSESO", 1_000_000.0, 330, 1.14),
    SiteSpec("LA-CO-08", "Bogota Andean Fulfillment", "LATAM", "Colombia", "COL", "Bogota", 4.7110, -74.0721, "Distribution Center", "Decreto 1072 SG-SST", 1_000_000.0, 370, 1.29),
]


REGIONAL_CROSSWALK: List[Dict[str, str]] = [
    {
        "region": "NA",
        "framework": "US OSHA 29 CFR 1904 / Canada CCOHS",
        "native_denominator": "200,000",
        "native_date_format": "MM/DD/YYYY",
        "native_lti_term": "DAFW (Days Away From Work)",
        "native_restricted_term": "DJTR (Job Transfer / Restriction)",
        "native_other_term": "Other Recordable Cases",
        "conversion_to_osha_200k": "1.0",
        "conversion_to_iso_1m": "5.0",
        "global_standard_mapping": "Unified OSHA 200k Base + ISO 45001 Dual Feed",
    },
    {
        "region": "EMEA",
        "framework": "EU-OSHA / UK RIDDOR / ISO 45001",
        "native_denominator": "1,000,000",
        "native_date_format": "DD/MM/YYYY",
        "native_lti_term": "Lost Time Injury (LTI > 1 or > 3 days)",
        "native_restricted_term": "Restricted Work Case (RWC)",
        "native_other_term": "Medical Treatment Case (MTC)",
        "conversion_to_osha_200k": "0.2",
        "conversion_to_iso_1m": "1.0",
        "global_standard_mapping": "Normalize 1M frequency rates -> 200k OSHA equivalent (x0.2); harmonize RIDDOR >7d to DAFW >1d",
    },
    {
        "region": "APAC",
        "framework": "SG MOM WSH / JISHA / SafeWork AU / DISH IN",
        "native_denominator": "1,000,000",
        "native_date_format": "YYYY/MM/DD",
        "native_lti_term": "Lost Time Injury / Fatal & Non-Fatal",
        "native_restricted_term": "Light Duty / Restricted Case",
        "native_other_term": "Medical Treatment / Occupational Illness",
        "conversion_to_osha_200k": "0.2",
        "conversion_to_iso_1m": "1.0",
        "global_standard_mapping": "Convert FTE-estimated hours to actual exposure hours; normalize 1M -> 200k OSHA equivalent (x0.2)",
    },
    {
        "region": "LATAM",
        "framework": "Mexico STPS NOM / Brazil NR / Ley 16.744",
        "native_denominator": "Mixed (200k MX / 1M BR,CL,CO)",
        "native_date_format": "DD-MM-YYYY",
        "native_lti_term": "Accidente con Incapacidad / Afastamento",
        "native_restricted_term": "Trabajo Restringido / Readaptacao",
        "native_other_term": "Atencion Medica sin Incapacidad",
        "conversion_to_osha_200k": "1.0 (MX) / 0.2 (BR,CL,CO)",
        "conversion_to_iso_1m": "5.0 (MX) / 1.0 (BR,CL,CO)",
        "global_standard_mapping": "Per-country denominator lookup + Spanish/Portuguese severity taxonomy harmonization",
    },
]


def compute_osha_rate(count: float, hours_worked: float, base_hours: float = OSHA_BASE_HOURS) -> float:
    """Compute standardized incident rate per base_hours (default 200,000)."""
    if hours_worked <= 0:
        return 0.0
    return round((count * base_hours) / hours_worked, 3)


def compute_compliance_and_risk_score(
    trir: float,
    dart_rate: float,
    capa_on_time_pct: float,
    critical_open_capas: int,
    training_pct: float,
    near_miss_rate: float,
    sla_on_time_pct: float,
) -> Tuple[float, float, str]:
    """Compute standardized Compliance Score (0-100), Risk Index (0-100), and Risk Tier.

    Pillars:
      - Lagging Safety Performance (35 pts): TRIR & DART vs corporate benchmarks
      - Audit & CAPA Discipline (30 pts): On-time CAPA closure minus critical finding penalty
      - Training & Leading Culture (20 pts): Training completion % + proactive near-miss reporting
      - Reporting SLA Timeliness (15 pts): On-time monthly submission adherence
    """
    # 1. Lagging safety (35 max)
    trir_ratio = min(trir / BENCHMARK_TRIR, 2.5)
    dart_ratio = min(dart_rate / BENCHMARK_DART, 2.5)
    trir_pts = max(0.0, 20.0 * (1.0 - 0.40 * trir_ratio))
    dart_pts = max(0.0, 15.0 * (1.0 - 0.40 * dart_ratio))
    lagging_pts = trir_pts + dart_pts

    # 2. Audit & CAPA closure (30 max)
    capa_pts = max(0.0, min(30.0, 30.0 * (capa_on_time_pct / 100.0)))
    capa_pts = max(0.0, capa_pts - (critical_open_capas * 10.0))

    # 3. Training & proactive near-miss culture (20 max)
    train_pts = max(0.0, min(14.0, 14.0 * (training_pct / 100.0)))
    # Ideal proactive near-miss reporting >= 6.0 per 200k hrs
    nm_pts = max(0.0, min(6.0, 6.0 * min(near_miss_rate / 6.0, 1.0)))
    leading_pts = train_pts + nm_pts

    # 4. Reporting SLA timeliness (15 max)
    sla_pts = max(0.0, min(15.0, 15.0 * (sla_on_time_pct / 100.0)))

    compliance_score = round(max(0.0, min(100.0, lagging_pts + capa_pts + leading_pts + sla_pts)), 1)
    risk_index = round(100.0 - compliance_score, 1)

    if compliance_score < 55.0 or critical_open_capas >= 2:
        tier = "Critical"
    elif compliance_score < 70.0 or critical_open_capas == 1:
        tier = "High"
    elif compliance_score < 85.0:
        tier = "Moderate"
    else:
        tier = "Low"

    return compliance_score, risk_index, tier
