
"""
Proposal App - NiceGUI
5-tab layout matching the legacy app layout

Run:
    pip install -r requirements.txt
    python app.py
"""

from __future__ import annotations

from nicegui import ui
from typing import Dict, Any, Optional, List
import json
import pathlib
import re
import requests
import datetime
import os
import docx
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ROW_HEIGHT_RULE, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from bs4 import BeautifulSoup
from requests.adapters import HTTPAdapter
from urllib3.util.retry import Retry
from urllib.parse import urlparse, parse_qs, urlencode, urlunparse, quote


BASE_DIR = pathlib.Path(__file__).parent
CITY_LOOKUP_PATH = BASE_DIR / "data" / "pinellas_county_cities_lookup.json"
TEMPLATE_DOC_PATH = BASE_DIR / "Proposal_Edit 2-10-26.docx"

# ---------------------------------------------------------------------
# City lookup + map helpers
# ---------------------------------------------------------------------
PINELLAS_CITY_MAP = {
    "SP": "St. Petersburg",
    "ST PETERSBURG": "St. Petersburg",
    "ST. PETERSBURG": "St. Petersburg",
    "CLEARWATER": "Clearwater",
    "CW": "Clearwater",
    "CWD": "Clearwater",
    "LARGO": "Largo",
    "LA": "Largo",
    "PINELLAS PARK": "Pinellas Park",
    "PP": "Pinellas Park",
    "PPW": "Pinellas Park",
    "DUNEDIN": "Dunedin",
    "TARPON SPRINGS": "Tarpon Springs",
    "TS": "Tarpon Springs",
    "SEMINOLE": "Seminole",
    "KENNETH CITY": "Kenneth City",
    "GULFPORT": "Gulfport",
    "MB": "Madeira Beach",
    "MADEIRA BEACH": "Madeira Beach",
    "REDINGTON BEACH": "Redington Beach",
    "TREASURE ISLAND": "Treasure Island",
    "ST PETE BEACH": "St. Pete Beach",
    "SOUTH PASADENA": "South Pasadena",
    "BELLEAIR": "Belleair",
    "BELLEAIR BEACH": "Belleair Beach",
    "BELLEAIR BLUFFS": "Belleair Bluffs",
    "INDIAN ROCKS BEACH": "Indian Rocks Beach",
    "INDIAN SHORES": "Indian Shores",
    "NORTH REDINGTON BEACH": "North Redington Beach",
    "OLDSMAR": "Oldsmar",
    "SAFETY HARBOR": "Safety Harbor",
    "LFPW": "Unincorporated Pinellas (Lealman)",
    "LEALMAN": "Unincorporated Pinellas (Lealman)",
    "UNINCORPORATED": "Unincorporated Pinellas",
    "COUNTY": "Unincorporated Pinellas",
}


def _load_city_lookup() -> Dict[str, Any]:
    try:
        with open(CITY_LOOKUP_PATH, "r", encoding="utf-8") as f:
            return json.load(f)
    except Exception:
        return {}


CITY_LOOKUP = _load_city_lookup()
CITY_LOOKUP_BY_NAME = {k.strip().lower(): v for k, v in CITY_LOOKUP.items() if isinstance(v, dict)}

CITY_NAMES_FROM_LOOKUP = {
    name.strip().upper()
    for name, meta in CITY_LOOKUP.items()
    if isinstance(meta, dict) and meta.get("type") == "city_app"
}
for city_name in CITY_NAMES_FROM_LOOKUP:
    PINELLAS_CITY_MAP.setdefault(city_name, city_name.title())


def _get_city_map_url(city_name: str) -> Optional[str]:
    if not city_name:
        return None
    key = city_name.strip().lower()
    if "pinellas park" in key or key in {"pinellas pk", "pinellas park city"}:
        return "https://pinellas-park.maps.arcgis.com/apps/webappviewer/index.html?id=0e17a532289848c4b7fcc2de3c993771"
    meta = None
    if "unincorporated" in key:
        for _, data in CITY_LOOKUP.items():
            if isinstance(data, dict) and data.get("type") == "county_service":
                meta = data
                break
    if not meta:
        meta = CITY_LOOKUP_BY_NAME.get(key)
    if not meta:
        # Fuzzy match for entries like "Pinellas Park" vs "Pinellas Park (something)"
        for name_key, data in CITY_LOOKUP_BY_NAME.items():
            if name_key in key or key in name_key:
                meta = data
                break
    if not meta:
        return None
    for k in (
        "zoning_flu_app",
        "zoning_flu_lookup_app",
        "zoning_lookup_app",
        "zoning_app",
        "gis_viewer_app",
        "future_land_use_2045_app",
        "open_data_hub",
        "mapserver",
    ):
        if meta.get(k):
            return meta.get(k)
    return None


def _build_map_url_with_address(map_url: Optional[str], address: str, city: str, zip_code: str) -> Optional[str]:
    if not map_url or not address:
        return map_url
    if not any(token in map_url.lower() for token in ("arcgis.com/apps", "webappviewer", "informationlookup", "experiencebuilder")):
        return map_url

    search = address.strip()
    if city:
        city_lower = city.strip().lower()
        if city_lower and city_lower not in search.lower():
            search = f"{search}, {city}, FL"
        else:
            search = f"{search}, FL"
    if zip_code:
        zip_clean = zip_code.strip()
        if zip_clean and zip_clean not in search:
            search = f"{search} {zip_clean}"

    parsed = urlparse(map_url)
    query = parse_qs(parsed.query)
    if "find" in query:
        return map_url
    query["find"] = [search]
    new_query = urlencode(query, doseq=True, quote_via=quote)
    return urlunparse(parsed._replace(query=new_query))


def expand_city_name(city_abbr: str) -> str:
    if not city_abbr:
        return "Unincorporated Pinellas"
    city_upper = city_abbr.strip().upper()
    return PINELLAS_CITY_MAP.get(city_upper, city_abbr)


def validate_parcel_id(parcel_id: str) -> tuple[bool, str]:
    if not parcel_id:
        return False, "Parcel ID cannot be empty"
    if len(parcel_id) > 30:
        return False, "Parcel ID must be 30 characters or less"
    if not re.match(r"^[A-Za-z0-9\-\s\.]+$", parcel_id):
        return False, "Invalid characters in parcel ID"
    return True, ""


def strip_dor_code(land_use_text: str) -> str:
    if not land_use_text:
        return ""
    text = land_use_text.strip()
    if text and text[0].isdigit():
        parts = text.split(" ", 1)
        if len(parts) > 1:
            return parts[1].strip()
    return text


def format_currency(value: Optional[float]) -> str:
    if value is None or value == "":
        return ""
    try:
        return f"${float(value):,.2f}"
    except (TypeError, ValueError):
        return ""


def parse_number(value: Any, default: float = 0.0) -> float:
    if value is None or value == "":
        return default
    try:
        if isinstance(value, str):
            cleaned = re.sub(r"[^\d.\-]", "", value)
            if cleaned in {"", ".", "-", "-.", ".-"}:
                return default
            return float(cleaned)
        return float(value)
    except (TypeError, ValueError):
        return default


def labeled_input(
    label: str,
    *,
    value: Any = "",
    placeholder: str = "",
    classes: str = "w-full",
    input_classes: str = "w-full",
    input_props: str = "",
) -> ui.input:
    with ui.column().classes(classes):
        ui.label(label).classes("field-label")
        input_el = ui.input(value=value, placeholder=placeholder)
        if input_classes:
            input_el.classes(input_classes)
        if input_props:
            input_el.props(input_props)
        return input_el


def labeled_select(
    label: str,
    options: List[str],
    *,
    value: Any = None,
    classes: str = "w-full",
    select_classes: str = "w-full",
    select_props: str = "",
) -> ui.select:
    with ui.column().classes(classes):
        ui.label(label).classes("field-label")
        select_el = ui.select(options, value=value)
        if select_classes:
            select_el.classes(select_classes)
        if select_props:
            select_el.props(select_props)
        return select_el


def labeled_textarea(
    label: str,
    *,
    value: Any = "",
    placeholder: str = "",
    classes: str = "w-full",
    textarea_classes: str = "w-full",
    textarea_props: str = "",
) -> ui.textarea:
    with ui.column().classes(classes):
        ui.label(label).classes("field-label")
        textarea_el = ui.textarea(value=value, placeholder=placeholder)
        if textarea_classes:
            textarea_el.classes(textarea_classes)
        if textarea_props:
            textarea_el.props(textarea_props)
        return textarea_el


def get_resilient_session() -> requests.Session:
    session = requests.Session()
    retry_strategy = Retry(
        total=3,
        backoff_factor=1.0,
        status_forcelist=[429, 500, 502, 503, 504],
        allowed_methods=["GET", "POST"],
    )
    adapter = HTTPAdapter(max_retries=retry_strategy)
    session.mount("http://", adapter)
    session.mount("https://", adapter)
    return session


def scrape_pinellas_property(parcel_id: str) -> Dict[str, Any]:
    session = get_resilient_session()
    url = "https://www.pcpao.gov/dal/quicksearch/searchProperty"

    normalized_parcel = parcel_id.strip()
    if "-" not in normalized_parcel and len(normalized_parcel) == 18:
        normalized_parcel = (
            f"{normalized_parcel[0:2]}-{normalized_parcel[2:4]}-{normalized_parcel[4:6]}-"
            f"{normalized_parcel[6:11]}-{normalized_parcel[11:14]}-{normalized_parcel[14:18]}"
        )

    payload = {
        "draw": "1",
        "start": "0",
        "length": "10",
        "search[value]": "",
        "search[regex]": "false",
        "input": normalized_parcel,
        "searchsort": "parcel_number",
        "url": "https://www.pcpao.gov",
    }
    for i in range(11):
        payload[f"columns[{i}][data]"] = str(i)
        payload[f"columns[{i}][name]"] = ""
        payload[f"columns[{i}][searchable]"] = "true"
        payload[f"columns[{i}][orderable]"] = "true" if i >= 2 else "false"
        payload[f"columns[{i}][search][value]"] = ""
        payload[f"columns[{i}][search][regex]"] = "false"

    try:
        response = session.post(url, data=payload, timeout=15)
        response.raise_for_status()
        data = response.json()

        if data.get("recordsTotal", 0) == 0:
            return {"success": False, "error": "Parcel not found in PCPAO database"}

        if not data.get("data"):
            return {"success": False, "error": "No property data returned"}

        row = data["data"][0]

        owner = BeautifulSoup(row[2] if len(row) > 2 else "", "lxml").get_text(strip=True)
        address = BeautifulSoup(row[5] if len(row) > 5 else "", "lxml").get_text(strip=True)
        tax_district = BeautifulSoup(row[6] if len(row) > 6 else "", "lxml").get_text(strip=True)
        city = expand_city_name(tax_district)
        property_use = strip_dor_code(
            BeautifulSoup(row[7] if len(row) > 7 else "", "lxml").get_text(strip=True)
        )
        legal_desc = BeautifulSoup(row[8] if len(row) > 8 else "", "lxml").get_text(strip=True)

        sqft = None
        acres = None
        zip_code = None
        strap = None

        try:
            parts = normalized_parcel.split("-")
            if len(parts) == 6:
                parts[0], parts[2] = parts[2], parts[0]
                strap = "".join(parts)
            else:
                strap = normalized_parcel.replace("-", "")

            detail_url = (
                f"https://www.pcpao.gov/property-details"
                f"?s={strap}&input={normalized_parcel}&search_option=parcel_number"
            )
            html = session.get(detail_url, timeout=30).text
            soup = BeautifulSoup(html, "html.parser")
            txt = soup.get_text(" ", strip=True)

            m = re.search(
                r"Land Area:\s*[^\d]*([\d,]+)\s*sf\s*\|\s*[^\d]*([\d.]+)\s*acres",
                txt,
                flags=re.IGNORECASE,
            )
            if m:
                sqft = int(m.group(1).replace(",", ""))
                acres = float(m.group(2))

            z = re.search(r"FL\s*(\d{5})", txt)
            if z:
                zip_code = z.group(1)
        except Exception:
            pass

        return {
            "success": True,
            "address": address,
            "city": city,
            "zip": zip_code or "",
            "owner": owner,
            "land_use": property_use,
            "site_area_sqft": f"{sqft:,}" if sqft else "",
            "site_area_acres": f"{acres:.2f}" if acres else "",
            "legal_description": legal_desc,
            "strap": strap or "",
        }
    except Exception as exc:
        return {"success": False, "error": f"Error querying PCPAO API: {str(exc)}"}


# ---------------------------------------------------------------------
# Data for tabs
# ---------------------------------------------------------------------
DEFAULT_FEES = {
    "120": {"name": "Civil Schematic Design", "amount": 35000, "type": "Hourly, Not-to-Exceed"},
    "130": {"name": "Civil Design Development", "amount": 45000, "type": "Hourly, Not-to-Exceed"},
    "140": {"name": "Civil Construction Documents", "amount": 50000, "type": "Hourly, Not-to-Exceed"},
    "150": {"name": "Civil Permitting", "amount": 40000, "type": "Hourly, Not-to-Exceed"},
    "210": {"name": "Meetings and Coordination", "amount": 20000, "type": "Hourly, Not-to-Exceed"},
    "310": {"name": "Civil Construction Phase Services", "amount": 35000, "type": "Lump Sum"},
}

TASK_DESCRIPTIONS = {
    "120": [
        "Kimley-Horn will prepare Civil Schematic Design deliverables in accordance with the Client's Design Project Deliverables Checklist. For the Civil Schematic Design task, the deliverables that Kimley-Horn will provide consist of Civil Site Plan, Establish Finish Floor Elevations, Utility Will Serve Letters and Points of Service, Utility Routing and Easement Requirements.",
    ],
    "130": [
        "Upon Client approval of the Schematic Design task, Kimley-Horn will prepare Design Development Plans of the civil design in accordance with the Client's Design Project Deliverables Checklist for Civil Design Development Deliverables. These documents will be approximately 50% complete and will include detail for City code review and preliminary pricing but will not include enough detail for construction bidding.",
    ],
    "140": [
        "Based on the approved Development Plan, Kimley-Horn will provide engineering and design services for the preparation of site construction plans for on-site improvements.",
        "Cover Sheet",
        "The cover sheet includes plan contents, vicinity map, legal description and team identification.",
        "General Notes",
        "These sheets will provide general notes for the construction of the project.",
        "Existing Conditions / Demolition Plan",
        "Consisting of the boundary, topographic, and tree survey provided by others. This sheet will include and identify the required demolition of the existing items on the project site and facilities improvements prior to construction of the proposed site and facilities improvements.",
        "Stormwater Pollution Prevention Plan",
        "This sheet will include and identify stormwater best management practices for the construction of the proposed site including erosion control and stormwater management areas; applicable details, and specifications. This sheet may also be combined with the Existing Conditions/Demolition Plan sheets depending on the scope of the work.",
        "Site Plan (Horizontal Control & Signing and Marking Plan)",
        "Kimley-Horn shall prepare a Site Plan, as indicated above, with associated parking and infrastructure. Site Plan shall consist of the following: site geometry, building setbacks; roadway and parking dimensions including handicap spaces; landscape island locations and dimensions; storm water detention area locations and dimensions; boundary dimensions; dimensions and locations of pedestrian walks; signing and marking design. Signing and Marking within the structured parking as well as loading areas and compactors (if applicable) to be designed by the Architect.",
        "Paving, Grading, and Drainage Plan",
        "Kimley-Horn shall design and prepare a plan for the site paving, grading and drainage systems in accordance with the City, the FDOT, and the Water Management District (SWFWMD) to consist of: flood routing; pipe materials and sizing; grate and invert elevations; surface parking including pavement structural section (as provided by owner's geotechnical report); subgrade treatment; curbs; horizontal control; sidewalks; driveway connections; spot elevations and elevation contours; and construction details and specifications, and erosion and sedimentation control measures.",
        "**NOTE:**Any structural retaining walls are not included with this scope and shall be designed and permitted by others. Hardscape areas shall be designed by others, therefore paving, grading and drainage of these areas is not included. Stub-out connections for the hardscape drainage areas will be shown per direction from the Hardscape designer.",
        "Detailed grading and drainage design for any proposed pool deck or amenity area is to be designed and coordinated by the Architect and the MEP. Kimley-Horn can provide these services if requested by the client as additional services.",
        "Utility Plans",
        "Kimley-Horn shall prepare a plan for the site water distribution and sanitary sewer collection systems consisting of: sewer main locations; pipe sizing; manhole locations; rim and invert elevations; sewer lateral locations and size; existing sewer main connection; main location; materials and sizing; fire hydrant locations; water service locations; fire service locations and sizes; pipe materials; meter locations; sample points; existing water main connections; and construction details and specifications. Kimley-Horn will design the sanitary sewer to discharge to the adjacent development collection system. No upgrades to the off-site infrastructure. Should this be required during design and permitting, this will be submitted as an additional service.",
        "**NOTE:**Kimley-Horn's contract does not include the design of the fire lines from the designated point of service (P.O.S.) up to 1' above the building finished floor as those lines will need to be sized and designed by a licensed fire sprinkler engineer and permitted separately.",
        "Kimley-Horn has assumed utilities are available and have adequate capacity to accommodate the proposed development. Kimley-Horn assumes the utilities are located at the project boundary and will not require off-site utility extensions. If off-site extensions are needed, they will be provided as additional services. Lift station, force main, and pump design and permitting, if needed, is not included but can be provided as an Additional Service if needed.",
        "It is assumed a private lift station will not be required to serve this development, therefore lift station design is not included in this scope.",
        "Kimley-Horn shall show any existing utility locations on the utility plans as provided by the surveyor, and research applicable utility records for locations in accordance with best available information.",
        "Dedicated Fire Lines and Combination Domestic Water / Fire Lines, if needed, shall be designed and permitted by a licensed Fire Contractor Class I, II or V per NFPA 24 and is not included in this scope of services. Those lines will be shown on the Civil plans for permitting and reference only.",
        "Routing of proposed dry utilities such as gas, electric, telephone or cable service connections is not included in this scope of services and should be provided by others. Kimley-Horn will meet with the project team to incorporate dry utility routing as provided to us into our utility plans for coordination purposes.",
        "Street lighting design, photometrics and site electrical plans will be provided by the Client's Architect or Architect's MEP. Overhead electrical lines and transformers will be designed and located by the site electrical designer or local provider but will be placed on the Construction plans for coordination.",
        "Civil Details and Construction Specifications",
        "Kimley-Horn shall prepare construction details for site work improvements and erosion and sediment control measures. Typically, these details will correspond with City standard details. Standard FDOT details will not be provided but will be referenced throughout the plans.",
        "**NOTE:**A specifications package is not included in this scope of services as specifications are per authority having jurisdiction (AHJ). Preparation of detailed specifications to be supplied with the architect's specifications can be provided, per request, as additional services.",
    ],
    "150": [
        "Prepare and submit on the Client's behalf the following permitting packages for review/approval of construction documents, and attend meetings required to obtain the following Agency approvals:",
        "Southwest Florida Water Management District Environmental Resource Permit xxx Minor Modification",
        "City of Tampa Water Department Commitment / Construction Plan Approval",
        "Hillsborough County Environmental Protection Commission",
        "Kimley-Horn will coordinate with the City of Tampa Development Review and coordination with the Florida Department of Transportation and the Hillsborough County departments as needed to obtain the necessary regulatory and utility approval of the site plans and associated drainage facilities. We will assist the Client with meetings necessary to gain site plan approval.",
        "This scope does not anticipate a Geotechnical or Environmental Assessment Report, Survey, Topographic Survey, or Arborist Report be required for this permit application.",
        "It is assumed Client will provide the needed information regarding the development program and requirements. Kimley-Horn will work with the Owner and their team to integrate the necessary design requirements into the Civil design to support entitlement, platting, and development approvals.",
        "These permit applications will be submitted using the electronic permitting submittal system (web-based system) for the respective jurisdictions where applicable.",
    ],
    "210": [
        "Kimley-Horn will be available to provide miscellaneous project support at the direction of the Client. This task may include design meetings, additional permit support, permit research, or other miscellaneous tasks associated with the initial and future development of the project site. This task will also cover tasks such as design coordination meetings, scheduling, coordination with other client consultants, responses to additional rounds of agency comments.",
    ],
    "310": [
        "Engineering construction phase services will be performed in connection with site improvements designed by Kimley-Horn. The scope of this task assumes construction phase services will be performed concurrent and in coordination with one General Contractor for the entire project. This task does not include constructing the project in multiple phases. Kimley-Horn construction phase services will include the following:",
        "Provide for review of shop drawings and submittals required for the site improvements controlled by our design documents. Kimley-Horn has included up to {shop_drawing_hours} hours for review of shop drawings and samples.",
        "Review and reply to Contractor's request(s) for information during construction phase. Kimley-Horn has included up to {rfi_hours} hours for response to RFI's.",
        "Attendance at up to {oac_meetings} one-hour each Owner-Architect-Contractor (OAC) virtual meetings.",
        "Kimley-Horn will visit the construction site during the duration of construction for an estimated total of up to {site_visits} site visits at two-hours each to observe the progress of the civil components of work completed.",
        "Provide up to two (2) reviews of 'as-built' documents, submitted by General Contractor's registered land surveyor.",
        "Kimley-Horn will prepare Record Drawings for potable water and sanitary sewer only. Kimley-Horn has included up to {record_drawing_hours} hours for record drawing preparation.",
        "Kimley-Horn will submit FDEP water and sewer clearance submittals based on as-built information provided by the Contractor.",
        "Kimley-Horn shall submit a Letter of General Compliance for the civil related components of construction to the AHJ.",
        "Submit Certification of Completion to the Water Management District (WMD).",
        "The above hours allocated to the respective construction phase services may be interchangeable amongst the construction phase services outlined in this task, however the total number of hours included within the entirety of the task is up to {total_hours} hours.",
    ],
}

DEFAULT_TASK_120_TEXT = (
    "Based on the conceptual plan provided by the Client, Kimley-Horn will provide Schematic Development "
    "to include preliminary engineering plans for water, sanitary sewer, storm water collection and grading "
    "for the development. Schematic engineering plans are defined as approximate 30% documents to include "
    "site plan, locations of water, sanitary sewer and storm drainage. These documents will be prepared and "
    "submitted to the Client only.\n\n"
    "This task includes up to one (1) revision to the schematic site plan."
)

DEFAULT_TASK_130_PARAGRAPH = (
    "Design Development (DD) Plans will include engineering plans at a 60% level including details and "
    "general notes. The plans provided will be submitted to the Client only."
)

DEFAULT_TASK_130_ITEMS = [
    "Project Name",
    "Identification of owners, developers and the consultants involved.",
    "Legal Description and gross acreage of the proposed development including and identifying land and any applicable water bodies",
    "Site Topography",
    "Existing streets or rights-of-way",
    "Site Plan including proposed uses",
    "Density and Building Coverage",
    "Building Height(s)",
    "Storm Water Management Plan",
    "Soils",
    "Existing or proposed easements (as provided by Client’s Surveyor)",
    "Parking spaces and locations",
    "Preliminary engineering plans for roads, water, sewer, and stormwater collection systems",
]



PERMIT_MAPPING = {
    "Pinellas": {
        "ahj_name": "Pinellas County",
        "wmd_short": "SWFWMD",
        "default_permits": ["ahj", "wmd_erp", "sewer", "water"],
    },
    "Hillsborough": {
        "ahj_name": "Hillsborough County",
        "wmd_short": "SWFWMD",
        "default_permits": ["ahj", "wmd_erp", "sewer", "water"],
    },
    "Pasco": {
        "ahj_name": "Pasco County",
        "wmd_short": "SWFWMD",
        "default_permits": ["ahj", "wmd_erp", "sewer", "water"],
    },
}

ADDITIONAL_SERVICES_LIST = [
    ("offsite_roadway", "Off-site roadway, traffic signal design or utility improvements", False, 25000),
    ("offsite_utility", "Off-site utility capacity analysis and extensions", False, 15000),
    ("utility_relocation", "Utility relocation design and plans", False, 12000),
    ("cost_opinions", "Preparation of opinions of probable construction costs", False, 5000),
    ("dewatering", "Dewatering permitting (to be provided by Contractor)", False, 3000),
    ("site_lighting", "Site lighting, photometric, and site electrical plan", False, 8000),
    ("dry_utility", "Dry utility coordination and design", False, 10000),
    ("landscape", "Landscape, irrigation, hardscape design and tree mitigation", False, 20000),
    ("fire_line", "Fire line design", False, 6000),
    ("row_permitting", "Right-of-way permitting", False, 8000),
    ("concurrency", "Concurrency application assistance", False, 5000),
    ("3d_modeling", "3D modeling and graphic/presentations", False, 8000),
    ("leed", "LEED certification and review", False, 20000),
    ("schematic_dd", "Schematic and design development plans", False, 15000),
    ("extra_meetings", "Meetings other than those described in the tasks above", False, 5000),
    ("surveying", "Boundary, topographic and tree surveying, platting and subsurface utility exploration", False, 25000),
    ("platting", "Platting or easement assistance", False, 8000),
    ("traffic_studies", "Traffic studies, analysis, property share agreement", False, 30000),
    ("mot_plans", "Maintenance of traffic plans", False, 12000),
    ("structural", "Structural engineering (including retaining walls)", False, 35000),
    ("signage", "Signage design", False, 4000),
    ("extra_design", "Design elements beyond those outlined in the above project understanding", False, 10000),
    ("peer_review", "Responding to comments from third-party peer review", False, 8000),
]

TASK_310_SERVICES = [
    ("shop_drawings", "Shop Drawing Review", 30, 165, 4950),
    ("rfi", "RFI Response", 50, 165, 8250),
    ("oac", "OAC Meetings", 24, 0, 3000),
    ("site_visits", "Site Visits (2 hrs each)", 4, 0, 1000),
    ("asbuilt", "As-Built Reviews", 2, 0, 500),
    ("inspection_tv", "Inspection & TV Reports", 0, 165, 0),
    ("record_drawings", "Record Drawings (Water/Sewer)", 40, 165, 6600),
    ("fdep", "FDEP Clearance Submittals", 0, 0, 0),
    ("compliance", "Letter of General Compliance", 0, 0, 0),
    ("wmd", "WMD Certification", 0, 0, 0),
]


def init_state() -> Dict[str, Any]:
    return {
        "intake": {
            "county": "Pinellas",
            "municipality": "",
            "jurisdiction_display": "",
            "parcel_id": "",
            "address": "",
            "city": "",
            "zip": "",
            "owner": "",
            "land_use": "",
            "site_area_acres": "",
            "site_area_sqft": "",
            "zoning": "",
            "future_land_use": "",
        },
        "client": {
            "client_name": "",
            "client_contact_name": "",
            "entity_name": "",
            "entity_address_line1": "",
            "entity_address_line2": "",
            "entity_address_city_state_zip": "",
        },
        "project": {
            "project_name": "",
            "property_name": "",
            "property_address_line1": "",
            "property_address_line2": "",
            "property_address_city_state_zip": "",
            "proposal_date": "",
            "project_description_short": "",
            "assumptions_checked": {},
            "assumptions_other": "",
            "project_understanding": "",
            "project_understanding_auto": "",
        },
        "scope": {
            "selected_tasks": {},
            "task_310_cache": {
                "services": {},
                "total_hours": 180,
            },
            "task_text_overrides": {},
            "task_120_text": DEFAULT_TASK_120_TEXT,
            "task_130_paragraph": DEFAULT_TASK_130_PARAGRAPH,
            "task_130_items": list(DEFAULT_TASK_130_ITEMS),
        },
        "permits": {
            "permit_flags": {},
            "included_additional_services": [],
            "included_additional_services_with_fees": {},
            "excluded_additional_services": [],
        },
        "invoice": {
            "invoice_email": "",
            "invoice_cc_email": "",
            "kh_signer_name": "",
            "kh_signer_title": "",
            "use_retainer": False,
            "retainer_amount": 0,
        },
        "meta": {
            "last_intake_address": "",
            "last_intake_csz": "",
        },
    }


state = init_state()
ui_refs: Dict[str, Any] = {}


def compute_total_proposal_cost() -> int:
    scope = state["scope"]
    permits = state["permits"]
    invoice = state["invoice"]
    selected_tasks = scope.get("selected_tasks", {})

    total = 0
    for task_num, task in selected_tasks.items():
        total += int(task.get("fee", 0) or 0)
        if task_num == "310":
            svc_total = task.get("services_total_cost")
            if svc_total is None:
                services = task.get("services", {}) or {}
                svc_total = sum(int(s.get("cost", 0) or 0) for s in services.values())
            total += int(svc_total or 0)

    addl = permits.get("included_additional_services_with_fees", {}) or {}
    total += sum(int(v or 0) for v in addl.values())
    if invoice.get("use_retainer"):
        total += int(invoice.get("retainer_amount", 0) or 0)
    return total


def update_total_label() -> None:
    if "total_badge" in ui_refs:
        ui_refs["total_badge"].text = f"Total Proposal Cost: {format_currency(compute_total_proposal_cost())}"


def _normalize_sentence(text: str) -> str:
    cleaned = re.sub(r"\s+", " ", (text or "")).strip()
    if not cleaned:
        return ""
    if cleaned[-1] not in ".!?":
        cleaned += "."
    return cleaned


def _format_short_description(desc: str) -> str:
    cleaned = re.sub(r"\s+", " ", (desc or "")).strip()
    if not cleaned:
        return ""
    starts_as_sentence = re.match(
        r"^(client|the project|this project|the site|site|project)\b",
        cleaned,
        flags=re.IGNORECASE,
    )
    if not starts_as_sentence:
        cleaned = f"Project description: {cleaned}"
    return _normalize_sentence(cleaned)


def _merge_short_description(current_text: str, desc_sentence: str) -> str:
    if not desc_sentence:
        return current_text
    current_clean = re.sub(r"\s+", " ", (current_text or "")).strip()
    desc_norm = desc_sentence.rstrip(".!?").strip()
    if not current_clean:
        return desc_sentence
    if desc_norm and desc_norm.lower() in current_clean.lower():
        return current_text
    return f"{desc_sentence} {current_text.lstrip()}"


def build_project_understanding_paragraph() -> str:
    proj = state["project"]
    intake = state["intake"]

    parts: List[str] = []
    desc_sentence = _format_short_description(proj.get("project_description_short", ""))
    if desc_sentence:
        parts.append(desc_sentence)

    parcel_id = intake.get("parcel_id", "")
    address = intake.get("address", "")
    city = intake.get("city", "")
    county = intake.get("county", "")
    land_use = intake.get("land_use", "")
    acres = intake.get("site_area_acres", "")
    zoning = (intake.get("zoning", "") or "").strip()
    flu = (intake.get("future_land_use", "") or "").strip()

    detail_sentences: List[str] = []
    loc_bits: List[str] = []
    if address:
        loc_bits.append(address)
    if city:
        loc_bits.append(city)
    if county:
        loc_bits.append(f"{county} County")
    if loc_bits:
        detail_sentences.append(_normalize_sentence(f"The site is located at {', '.join(loc_bits)}"))
    if parcel_id:
        detail_sentences.append(_normalize_sentence(f"Parcel ID {parcel_id}"))
    if land_use:
        detail_sentences.append(_normalize_sentence(f"Current land use is {land_use}"))
    if acres:
        detail_sentences.append(_normalize_sentence(f"Site area is {acres} acres"))
    if zoning:
        detail_sentences.append(_normalize_sentence(f"Zoning: {zoning}"))
    if flu:
        detail_sentences.append(_normalize_sentence(f"Future Land Use: {flu}"))

    combined = " ".join([p for p in parts + detail_sentences if p]).strip()
    if combined:
        return combined
    return "Enter project details in Tab 1 and the short description above to generate this paragraph."


def refresh_project_understanding_if_auto() -> None:
    proj = state["project"]
    auto_text = build_project_understanding_paragraph()
    current_text = proj.get("project_understanding", "")
    last_auto = proj.get("project_understanding_auto", "")
    desc_sentence = _format_short_description(proj.get("project_description_short", ""))
    if not current_text or current_text == last_auto:
        proj["project_understanding"] = auto_text
        if "project_understanding_input" in ui_refs:
            ui_refs["project_understanding_input"].value = auto_text
    else:
        merged = _merge_short_description(current_text, desc_sentence)
        if merged != current_text:
            proj["project_understanding"] = merged
            if "project_understanding_input" in ui_refs:
                ui_refs["project_understanding_input"].value = merged
    proj["project_understanding_auto"] = auto_text


def build_tab2_preview_stub() -> str:
    proj = state["project"]
    intake = state["intake"]
    desc = (proj.get("project_description_short", "") or "").strip()
    if intake.get("parcel_id"):
        return f"{desc} (Parcel ID: {intake.get('parcel_id','')}; Address: {intake.get('address','')})".strip()
    return desc


def refresh_tab2_stub() -> None:
    if "tab2_stub" in ui_refs:
        ui_refs["tab2_stub"].text = build_tab2_preview_stub()


def refresh_zoning_controls() -> None:
    intake = state["intake"]
    city = expand_city_name(intake.get("city", "") or "")
    map_url = _build_map_url_with_address(
        _get_city_map_url(city),
        intake.get("address", "") or "",
        city,
        intake.get("zip", "") or "",
    )
    label_city = city.upper() if city else ""
    if "unincorporated" in (city or "").lower():
        label_city = "PINELLAS COUNTY"
    label = f"OPEN {label_city} ZONING AND LAND USE MAP" if label_city else "OPEN ZONING AND LAND USE MAP"
    if "zoning_button" in ui_refs:
        ui_refs["zoning_button"].text = label
        if map_url:
            ui_refs["zoning_button"].enable()
        else:
            ui_refs["zoning_button"].disable()

    if "zoning_hint" in ui_refs:
        ui_refs["zoning_hint"].text = ""
        ui_refs["zoning_hint"].visible = False

    status = "" if map_url else "No city map link found for this municipality."
    if "zoning_status" in ui_refs:
        ui_refs["zoning_status"].text = status
        ui_refs["zoning_status"].visible = bool(status)


def sync_project_address_from_intake() -> None:
    intake = state["intake"]
    project = state["project"]
    meta = state["meta"]

    current_addr = intake.get("address", "") or ""
    prev_addr = meta.get("last_intake_address", "")
    if current_addr and (not project.get("property_address_line1") or project.get("property_address_line1") == prev_addr):
        project["property_address_line1"] = current_addr
        if "property_address_line1" in ui_refs:
            ui_refs["property_address_line1"].value = current_addr
    meta["last_intake_address"] = current_addr

    csz = ""
    if intake.get("city") or intake.get("zip"):
        city = expand_city_name(intake.get("city", "")) if intake.get("city") else ""
        zip_code = intake.get("zip", "")
        csz = f"{city}, FL {zip_code}".strip().replace("  ", " ").strip(", ")

    prev_csz = meta.get("last_intake_csz", "")
    if csz and (not project.get("property_address_city_state_zip") or project.get("property_address_city_state_zip") == prev_csz):
        project["property_address_city_state_zip"] = csz
        if "property_address_city_state_zip" in ui_refs:
            ui_refs["property_address_city_state_zip"].value = csz
    meta["last_intake_csz"] = csz


def set_intake_field(key: str, value: Any) -> None:
    intake = state["intake"]
    intake[key] = value
    if key == "parcel_id" and "parcel_id_input" in ui_refs:
        if ui_refs["parcel_id_input"].value != value:
            ui_refs["parcel_id_input"].value = value
            ui_refs["parcel_id_input"].update()
    if key == "county" and "county_input" in ui_refs:
        if ui_refs["county_input"].value != value:
            ui_refs["county_input"].value = value
            ui_refs["county_input"].update()
    if key in {"address", "city", "zip"}:
        sync_project_address_from_intake()
        refresh_zoning_controls()
    refresh_project_understanding_if_auto()
    refresh_tab2_stub()

def build_tab4_summary_markdown() -> str:
    scope = state["scope"]
    permits = state["permits"]
    selected_tasks = scope.get("selected_tasks", {})
    included_with_fees = permits.get("included_additional_services_with_fees", {}) or {}

    if not selected_tasks and not included_with_fees:
        return "Select at least one task in the Scope of Services tab"

    lines: List[str] = []
    total_fee = 0

    for task_num in sorted(selected_tasks.keys(), key=int):
        task = selected_tasks[task_num]
        fee = int(task.get("fee", 0) or 0)
        lines.append(f"- Task {task_num}: {task.get('name','')} - **{format_currency(fee)}**")
        total_fee += fee
        if task_num == "310":
            svc_total = task.get("services_total_cost", 0)
            if svc_total:
                lines.append(f"  - Construction Phase Services (detail): **{format_currency(svc_total)}**")
                total_fee += int(svc_total or 0)

    if included_with_fees:
        lines.append("")
        lines.append("**Additional Services Included:**")
        for service_name, service_fee in included_with_fees.items():
            lines.append(f"- {service_name} - **{format_currency(service_fee)}**")
            total_fee += int(service_fee or 0)

    lines.append("")
    lines.append(f"### **Total Fee: {format_currency(total_fee)}**")
    return "\n".join(lines)


def build_tab5_preview_markdown() -> str:
    scope = state["scope"]
    permits = state["permits"]
    intake = state["intake"]
    invoice = state["invoice"]
    selected_tasks = scope.get("selected_tasks", {})
    task_text_overrides = scope.get("task_text_overrides", {}) or {}

    lines: List[str] = []
    if selected_tasks:
        lines.append("## Scope of Services (selected)")
        for task_num in sorted(selected_tasks.keys(), key=int):
            task = selected_tasks[task_num]
            lines.append(f"### Task {task_num}: {task.get('name','')} - {format_currency(task.get('fee'))}")
            descs = TASK_DESCRIPTIONS.get(task_num, [])
            override_text = (task_text_overrides.get(task_num) or "").strip()
            if task_num == "310":
                hours = task.get("hours", {})
                fmt = {
                    "shop_drawing_hours": hours.get("shop_drawing", 0),
                    "rfi_hours": hours.get("rfi", 0),
                    "oac_meetings": hours.get("oac_meetings", 0),
                    "site_visits": hours.get("site_visits", 0),
                    "record_drawing_hours": hours.get("record_drawing", 0),
                    "total_hours": task.get("total_hours", hours.get("total", 0)),
                }
                descs = [d.format(**fmt) for d in descs]
            if override_text:
                lines.extend(override_text.splitlines())
            else:
                for line in descs:
                    lines.append(f"- {line}")
    else:
        lines.append("Select tasks in Tab 3 to see the generated scope output.")

    permit_config = PERMIT_MAPPING.get(intake.get("county", ""), {})
    ahj_name = permit_config.get("ahj_name", "Authority Having Jurisdiction")
    wmd_name = permit_config.get("wmd_short", "Water Management District")

    permit_flags = permits.get("permit_flags", {})
    permit_list: List[str] = []
    if permit_flags.get("permit_ahj"):
        permit_list.append(ahj_name)
    if permit_flags.get("permit_sewer"):
        permit_list.append("Sewer Provider")
    if permit_flags.get("permit_water"):
        permit_list.append("Water Provider")
    if permit_flags.get("permit_site_plan_review"):
        permit_list.append("Site Plan / Development Review")
    if permit_flags.get("permit_site_eng_grading"):
        permit_list.append("Site Engineering, Grading & Drainage")
    if permit_flags.get("permit_row_utilization"):
        permit_list.append("Right-of-Way Utilization Permit")
    if permit_flags.get("permit_zoning_clearance"):
        permit_list.append("Zoning Clearance")
    if permit_flags.get("permit_wmd_erp"):
        permit_list.append(f"{wmd_name} ERP")
    if permit_flags.get("permit_fdep"):
        permit_list.append("FDEP Potable Water/Wastewater")
    if permit_flags.get("permit_fdot_drainage"):
        permit_list.append("FDOT Drainage Connection")
    if permit_flags.get("permit_floodplain"):
        permit_list.append("Floodplain / Construction in Flood Zone")
    if permit_flags.get("permit_utilities_conn"):
        permit_list.append("Utilities Connection Request")
    if permit_flags.get("permit_reclaimed_water"):
        permit_list.append("Reclaimed Water Connection + Inspection")
    if permit_flags.get("permit_fdot_driveway"):
        permit_list.append("FDOT Driveway Connection")
    if permit_flags.get("permit_fdot_utility"):
        permit_list.append("FDOT Utility Connection")
    if permit_flags.get("permit_fdot_general_use"):
        permit_list.append("FDOT General Use Permit")
    if permit_flags.get("permit_fdot_construction"):
        permit_list.append("FDOT Construction Agreement")
    if permit_flags.get("permit_fema"):
        permit_list.append("FEMA")

    if permit_list:
        lines.append("")
        lines.append("## Permitting Requirements (selected)")
        for p in permit_list:
            lines.append(f"- {p}")

    included = permits.get("included_additional_services_with_fees", {}) or {}
    excluded = permits.get("excluded_additional_services", []) or []

    if included:
        lines.append("")
        lines.append("## Additional Services Included")
        for svc, fee in included.items():
            lines.append(f"- {svc} - {format_currency(fee)}")

    if excluded:
        lines.append("")
        lines.append("## Additional Services (Not Included)")
        for svc in excluded:
            lines.append(f"- {svc}")

    lines.append("")
    lines.append("## Invoice & Billing")
    lines.append(f"Invoice Email: {invoice.get('invoice_email', '')}")
    if invoice.get("invoice_cc_email"):
        lines.append(f"CC Email: {invoice.get('invoice_cc_email')}")
    lines.append(f"Signer: {invoice.get('kh_signer_name', '')} - {invoice.get('kh_signer_title', '')}")
    if invoice.get("use_retainer"):
        lines.append(f"Retainer: {format_currency(invoice.get('retainer_amount', 0))}")
    else:
        lines.append("Retainer: Not required")

    return "\n".join(lines)


def refresh_summary_outputs() -> None:
    if "tab4_summary" in ui_refs:
        ui_refs["tab4_summary"].set_content(build_tab4_summary_markdown())
    if "tab5_preview" in ui_refs:
        ui_refs["tab5_preview"].set_content(build_tab5_preview_markdown())


def refresh_all_outputs() -> None:
    update_total_label()
    refresh_summary_outputs()


def _replace_text_in_paragraph(paragraph: docx.text.paragraph.Paragraph, replacements: Dict[str, str]) -> bool:
    text = paragraph.text
    updated = text
    for key, value in replacements.items():
        if key in updated:
            updated = updated.replace(key, value)
    if updated != text:
        paragraph.text = updated
        return True
    return False


def _replace_in_doc(doc: docx.Document, replacements: Dict[str, str]) -> None:
    for paragraph in doc.paragraphs:
        _replace_text_in_paragraph(paragraph, replacements)
    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    _replace_text_in_paragraph(paragraph, replacements)


def _apply_targeted_replacements(doc: docx.Document) -> None:
    intake = state["intake"]
    project = state["project"]
    client = state["client"]
    permit_config = PERMIT_MAPPING.get(intake.get("county", ""), {})
    wmd_name = permit_config.get("wmd_short", "Water Management District")

    client_name = client.get("client_name", "") or "Client"
    entity_name = client.get("entity_name", "") or client_name
    entity_address = " ".join(
        part
        for part in [
            client.get("entity_address_line1", ""),
            client.get("entity_address_line2", ""),
            client.get("entity_address_city_state_zip", ""),
        ]
        if part
    ).strip()

    project_name = project.get("project_name", "") or project.get("property_name", "") or "Project"
    project_address = project.get("property_address_line1", "") or intake.get("address", "")
    city_state = project.get("property_address_city_state_zip", "")
    if not city_state and (intake.get("city") or intake.get("zip")):
        city_state = f"{expand_city_name(intake.get('city', ''))}, FL {intake.get('zip', '')}".strip().strip(",")

    parcel_id = intake.get("parcel_id", "")
    acres = intake.get("site_area_acres", "") or "X"
    flu = intake.get("future_land_use", "") or "X"
    zoning = intake.get("zoning", "") or "X"

    replacements = {
        "Client name": client_name,
        "Entity": entity_name,
        "Entity Address": entity_address,
        "Project name": project_name,
        "General location or address if available": project_address,
        "City, State": city_state,
        "{ ENSURE ENTITY NAME IS WRITTEN EXACTLY PER SUNBIZ }": "",
    }
    _replace_in_doc(doc, replacements)

    for paragraph in doc.paragraphs:
        text = paragraph.text
        if "pleased to submit this letter agreement" in text and "XX" in text:
            paragraph.text = text.replace("XX", entity_name or client_name)
        if "plans to develop XX on the property located at project general location or address" in text:
            updated = text.replace("XX", project_name)
            updated = updated.replace("project general location or address", project_address)
            updated = updated.replace("(Parcel #)", f"(Parcel #{parcel_id})" if parcel_id else "(Parcel #)")
            updated = updated.replace("The X-acre parcel", f"The {acres}-acre parcel")
            updated = updated.replace("Future Land Use designation of X", f"Future Land Use designation of {flu}")
            updated = updated.replace("Zoned X", f"Zoned {zoning}")
            paragraph.text = updated
        if "XX Water Management District Environmental Resources Permit" in text:
            paragraph.text = text.replace("XX", wmd_name)
        if "Client’s LEGAL Entity to match above" in text and entity_name:
            paragraph.text = text.replace("Client’s LEGAL Entity to match above", entity_name)


def _is_red_run(run: docx.text.run.Run) -> bool:
    color = run.font.color if run.font else None
    return bool(color and color.rgb == RGBColor(255, 0, 0))


def _clear_paragraph(paragraph: docx.text.paragraph.Paragraph) -> None:
    paragraph.text = ""
    for run in paragraph.runs:
        run.text = ""


def _apply_template_placeholders(doc: docx.Document) -> None:
    intake = state["intake"]
    project = state["project"]
    client = state["client"]
    permits_state = state["permits"]
    invoice = state["invoice"]

    permit_flags = permits_state.get("permit_flags", {}) or {}
    permit_config = PERMIT_MAPPING.get(intake.get("county", ""), {})
    ahj_name = permit_config.get("ahj_name", "Authority Having Jurisdiction")
    wmd_short = permit_config.get("wmd_short", "Water Management District")

    client_name = client.get("client_name", "") or "Client"
    entity_name = client.get("entity_name", "") or client_name
    contact_name = client.get("client_contact_name", "") or client_name
    entity_address = " ".join(
        part
        for part in [
            client.get("entity_address_line1", ""),
            client.get("entity_address_line2", ""),
            client.get("entity_address_city_state_zip", ""),
        ]
        if part
    ).strip()

    project_name = project.get("project_name", "") or project.get("property_name", "") or "Project"
    project_address = project.get("property_address_line1", "") or intake.get("address", "")
    city_state = project.get("property_address_city_state_zip", "")
    if not city_state and (intake.get("city") or intake.get("zip")):
        city_state = f"{expand_city_name(intake.get('city', ''))}, FL {intake.get('zip', '')}".strip().strip(",")

    parcel_id = intake.get("parcel_id", "")
    acres = intake.get("site_area_acres", "") or "X"
    flu = intake.get("future_land_use", "") or "X"
    zoning = intake.get("zoning", "") or "X"

    proposal_date = (project.get("proposal_date") or "").strip()
    if not proposal_date:
        proposal_date = datetime.date.today().strftime("%B %d, %Y")

    selected_tasks = _build_selected_tasks_for_doc()
    lump_sum_tasks = sorted([t for t, info in selected_tasks.items() if info.get("type") == "Lump Sum"], key=int)
    hourly_tasks = sorted([t for t, info in selected_tasks.items() if info.get("type") == "Hourly"], key=int)
    hourly_nte_tasks = sorted(
        [t for t, info in selected_tasks.items() if info.get("type") not in ("Hourly", "Lump Sum")],
        key=int,
    )

    hours = (selected_tasks.get("310", {}) or {}).get("hours", {}) or {}
    shop_hours = hours.get("shop_drawing", 30)
    rfi_hours = hours.get("rfi", 50)
    oac_meetings = hours.get("oac_meetings", 24)
    site_visits = hours.get("site_visits", 4)
    record_hours = hours.get("record_drawing", 40)
    total_hours = hours.get("total", 180)

    use_retainer = bool(invoice.get("use_retainer"))
    retainer_amount = format_currency(invoice.get("retainer_amount", 0)) if use_retainer else ""

    signer_name = (invoice.get("kh_signer_name") or "").strip()
    signer_title = (invoice.get("kh_signer_title") or "").strip()

    def format_task_list(task_nums: List[str]) -> str:
        if not task_nums:
            return ""
        return "Tasks " + ", ".join(task_nums)

    def _looks_like_date(token: str) -> bool:
        if not token:
            return False
        stripped = token.strip()
        month_match = re.search(
            r"\b(January|February|March|April|May|June|July|August|September|October|November|December)\b",
            stripped,
            flags=re.IGNORECASE,
        )
        if month_match and re.search(r"\d{1,2},\s*\d{4}", stripped):
            return True
        if re.fullmatch(r"\d{1,2}/\d{1,2}/\d{2,4}", stripped):
            return True
        return False

    def resolve_token(token: str, paragraph_text: str, x_seq: List[str]) -> str:
        raw = token
        trimmed = raw.strip()
        paragraph_lower = paragraph_text.lower()

        if _looks_like_date(raw):
            return proposal_date
        if "Re:" in raw and "Project" in raw:
            return f"Re: {project_name}"

        if "Task # – Meetings" in raw:
            return "Task 210 – Meetings and Coordination" if "210" in selected_tasks else ""
        if "Task # – Civil Construction Phase Services" in raw:
            return "Task 310 – Civil Construction Phase Services" if "310" in selected_tasks else ""
        if "Meetings other than those described in the tasks above" in raw:
            return "" if "210" in selected_tasks else "Meetings other than those described in the tasks above"
        if "Tasks __ - __" in raw:
            if "total lump sum labor fee" in paragraph_text:
                return format_task_list(lump_sum_tasks) if lump_sum_tasks else ""
            if "maximum labor fee shown below" in paragraph_text:
                return format_task_list(hourly_nte_tasks) if hourly_nte_tasks else ""
            if "labor fee plus expense basis" in paragraph_text:
                return format_task_list(hourly_tasks) if hourly_tasks else ""
            return ""
        if "Include if fee estimates are" in raw or "Based on current information" in raw:
            return ""
        if "COST PLUS MAX IS USED" in raw:
            return ""

        if "retainer" in raw and "[" in raw:
            if not use_retainer or not retainer_amount:
                return ""
            if "with a retainer" in raw:
                return f"with a retainer of {retainer_amount}"
            if "and a retainer" in raw:
                return f"and a retainer in the amount of {retainer_amount}"
            return ""

        if "REMOVE IF WE HAVE HOURLY MEETINGS" in raw:
            return "" if "210" in selected_tasks else raw.replace("{REMOVE IF WE HAVE HOURLY MEETINGS}", "")

        if "DEPENDS ON JURISDICTION" in raw:
            return raw.replace("{DEPENDS ON JURISDICTION - VERIFY WITH PM IF THIS IS REQUIRED}", "").strip()

        if "kimley-horn will perform the services in" in paragraph_lower and "310" not in paragraph_lower:
            tasks_except_310 = sorted([t for t in selected_tasks.keys() if t != "310"], key=int)
            if not tasks_except_310:
                return ""
            if "tasks" in trimmed.lower():
                return format_task_list(tasks_except_310)
            return ""

        if "kimley-horn will perform the services in tasks 310" in paragraph_lower or "kimley-horn will perform the services in task 310" in paragraph_lower:
            if "tasks 310" in trimmed.lower() or trimmed.lower() == "task 310" or trimmed.lower() == "tasks":
                return "Task 310" if "310" in selected_tasks else ""

        if "AHJ" == trimmed:
            return ahj_name if permit_flags.get("permit_ahj") else ""
        if "SEWER PROVIDER" in raw:
            return "Sewer Provider" if permit_flags.get("permit_sewer") else ""
        if "WATER PROVIDER" in raw:
            return "Water Provider" if permit_flags.get("permit_water") else ""
        if "Water Management District Environmental Resources Permit" in raw:
            return raw.replace("XX", wmd_short) if permit_flags.get("permit_wmd_erp") else ""
        if "FDOT" in raw and "Drainage Connection Permit" in raw:
            return "FDOT Drainage Connection Permit" if permit_flags.get("permit_fdot_drainage") else ""
        if "FDOT" in raw and "Driveway" in raw:
            return "FDOT Driveway Connection Permit" if permit_flags.get("permit_fdot_driveway") else ""
        if "FDOT" in raw and "Utility" in raw:
            return "FDOT Utility Connection Permit" if permit_flags.get("permit_fdot_utility") else ""
        if trimmed == "FEMA?":
            return "FEMA" if permit_flags.get("permit_fema") else ""

        if trimmed == "XX":
            if "plans to develop XX" in paragraph_text:
                return project_name
            return entity_name
        if trimmed == "X" and x_seq:
            return x_seq.pop(0)

        if trimmed == "Re:":
            return "Re:"
        if "Dear Client" in raw:
            return f"Dear {client_name}:"
        if trimmed == "Project":
            return project_name
        if "project general location or address" in raw.lower():
            return project_address

        if "parcel" in paragraph_lower and re.search(r"\d{2}-\d{2}-\d{2}-\d{5}-\d{3}-\d{4}", raw):
            return re.sub(
                r"\d{2}-\d{2}-\d{2}-\d{5}-\d{3}-\d{4}",
                parcel_id or raw,
                raw,
            )
        if "parcel" in paragraph_lower and re.search(r"\d", raw) and "-" in raw and parcel_id:
            return parcel_id
        if "acre parcel" in paragraph_lower and re.fullmatch(r"\d+(?:\.\d+)?", trimmed):
            return str(acres)
        if paragraph_text.strip() == raw.strip() and re.search(r"\d", raw) and project_address and not _looks_like_date(raw):
            return project_address
        if paragraph_text.strip() == raw.strip() and ("," in raw or " FL " in raw) and city_state:
            return city_state

        if "Client name" in raw:
            return raw.replace("Client name", client_name)
        if trimmed == "Client":
            if "water management district environmental resources permit" in paragraph_lower:
                return wmd_short if permit_flags.get("permit_wmd_erp") else ""
            return client_name
        if "Entity Address" in raw:
            return raw.replace("Entity Address", entity_address)
        if trimmed == "Entity":
            return entity_name
        if "Client’s LEGAL Entity" in raw or "Client's LEGAL Entity" in raw:
            return entity_name
        if "Project name" in raw:
            return raw.replace("Project name", project_name)
        if "General location or address if available" in raw:
            return raw.replace("General location or address if available", project_address)
        if "City, State" in raw:
            return raw.replace("City, State", city_state)
        if "Parcel #" in raw:
            return raw.replace("Parcel #", parcel_id or "Parcel #")
        if "December 23, 2025" in raw:
            return raw.replace("December 23, 2025", proposal_date)
        if "ENTER YOUR NAME" in raw:
            return raw.replace("ENTER YOUR NAME", signer_name)
        if "ENTER YOU TITLE" in raw:
            return raw.replace("ENTER YOU TITLE", signer_title)
        if "INSERT CLIENT NAME" in raw:
            return raw.replace("INSERT CLIENT NAME", client_name)

        if "{" in raw or "}" in raw:
            return ""

        if "30 hours" in raw:
            return raw.replace("30 hours for review", f"{shop_hours} hours for review")
        if "50 hours" in raw:
            return raw.replace("50 hours", f"{rfi_hours} hours")
        if "40 hours" in raw:
            return raw.replace("40 hours", f"{record_hours} hours")
        if "180 hours" in raw:
            return raw.replace("180 hours", f"{total_hours} hours")
        if "Attendance at up to" in raw and "OAC" in raw:
            return f"Attendance at up to {oac_meetings} one-hour each Owner-Architect-Contractor (OAC) virtual meeting."
        if "four (4)" in raw:
            return raw.replace("four (4)", str(site_visits))
        if "site visits" in paragraph_lower and trimmed.isdigit():
            return str(site_visits)

        if not trimmed:
            return ""
        if raw:
            return raw
        return ""

    def process_paragraph(paragraph: docx.text.paragraph.Paragraph) -> None:
        if not paragraph.runs:
            return
        paragraph_text = paragraph.text
        if not paragraph_text.strip():
            return

        if any(
            marker in paragraph_text
            for marker in (
                "THIS IS A GENERAL LIST",
                "BASELINE CIVIL TASKS LISTED HERE",
                "REVIEW PROPOSAL TASK TOOL",
            )
        ):
            _clear_paragraph(paragraph)
            return
        if "Water Management District Environmental Resources Permit" in paragraph_text and not permit_flags.get("permit_wmd_erp"):
            _clear_paragraph(paragraph)
            return

        x_seq: List[str] = []
        if "conceptual site plan dated" in paragraph_text:
            x_seq = [proposal_date, client_name]
        elif "acre parcel" in paragraph_text:
            x_seq = [str(acres), str(flu), str(zoning)]

        runs = paragraph.runs
        idx = 0
        while idx < len(runs):
            run = runs[idx]
            if _is_red_run(run):
                j = idx
                token = ""
                while j < len(runs) and _is_red_run(runs[j]):
                    token += runs[j].text
                    j += 1
                replacement = resolve_token(token, paragraph_text, x_seq)
                runs[idx].text = replacement
                if runs[idx].font and runs[idx].font.color:
                    runs[idx].font.color.rgb = RGBColor(0x00, 0x00, 0x00)
                for k in range(idx + 1, j):
                    runs[k].text = ""
                idx = j
            else:
                idx += 1

        if "kimley-horn will perform the services in" in paragraph.text.lower() and not [t for t in selected_tasks.keys() if t != "310"]:
            _clear_paragraph(paragraph)
        if "kimley-horn will perform the services in tasks 310" in paragraph.text.lower() and "310" not in selected_tasks:
            _clear_paragraph(paragraph)
        if "maximum labor fee shown below" in paragraph.text and not hourly_nte_tasks:
            _clear_paragraph(paragraph)
        if "labor fee plus expense basis with the maximum labor fee" in paragraph.text and not hourly_nte_tasks:
            _clear_paragraph(paragraph)
        if "labor fee plus expense basis" in paragraph.text and "maximum labor fee" not in paragraph.text and not hourly_tasks:
            _clear_paragraph(paragraph)
        if "total lump sum labor fee" in paragraph.text and not lump_sum_tasks:
            _clear_paragraph(paragraph)
        if "Kimley-Horn will not exceed the total maximum labor fee" in paragraph.text and not hourly_nte_tasks:
            _clear_paragraph(paragraph)

    for paragraph in doc.paragraphs:
        process_paragraph(paragraph)

    for table in doc.tables:
        for row in table.rows:
            for cell in row.cells:
                for paragraph in cell.paragraphs:
                    process_paragraph(paragraph)


def _add_generated_output(doc: docx.Document) -> None:
    doc.add_page_break()
    doc.add_heading("Generated Output", level=1)

    project_understanding = build_project_understanding_paragraph().strip()
    if project_understanding:
        doc.add_heading("Project Understanding", level=2)
        doc.add_paragraph(project_understanding)

    preview = build_tab5_preview_markdown()
    for line in preview.splitlines():
        if not line.strip():
            doc.add_paragraph("")
            continue
        if line.startswith("## "):
            doc.add_heading(line.replace("## ", "").strip(), level=2)
        elif line.startswith("### "):
            doc.add_heading(line.replace("### ", "").strip(), level=3)
        elif line.startswith("- "):
            doc.add_paragraph(line.replace("- ", "").strip(), style="List Bullet")
        else:
            doc.add_paragraph(line.strip())


def set_cell_background(cell, color: str) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement("w:shd")
    shd.set(qn("w:fill"), color)
    tc_pr.append(shd)


def set_cell_margins(cell, top=0, bottom=0, start=0, end=0) -> None:
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = OxmlElement("w:tcMar")
    for tag, value in (("top", top), ("bottom", bottom), ("start", start), ("end", end)):
        margin = OxmlElement(f"w:{tag}")
        margin.set(qn("w:w"), str(value))
        margin.set(qn("w:type"), "dxa")
        tc_mar.append(margin)
    tc_pr.append(tc_mar)


def remove_table_borders(table) -> None:
    tbl = table._tbl
    tbl_pr = tbl.tblPr
    if tbl_pr is None:
        tbl_pr = OxmlElement("w:tblPr")
        tbl.insert(0, tbl_pr)
    existing = tbl_pr.find(qn("w:tblBorders"))
    if existing is not None:
        tbl_pr.remove(existing)
    tbl_borders = OxmlElement("w:tblBorders")
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "nil")
        tbl_borders.append(border)
    tbl_pr.append(tbl_borders)


def create_header(section) -> None:
    header = section.header
    header.is_linked_to_previous = False

    header_table = header.add_table(rows=1, cols=2, width=Inches(6.5))
    header_table.autofit = False
    header_table.columns[0].width = Inches(5.0)
    header_table.columns[1].width = Inches(1.5)

    tbl = header_table._tbl
    tbl_pr = tbl.tblPr if tbl.tblPr is not None else OxmlElement("w:tblPr")
    tbl_borders = OxmlElement("w:tblBorders")
    for border_name in ["top", "left", "bottom", "right", "insideH", "insideV"]:
        border = OxmlElement(f"w:{border_name}")
        border.set(qn("w:val"), "none")
        tbl_borders.append(border)
    tbl_pr.append(tbl_borders)
    if tbl.tblPr is None:
        tbl.insert(0, tbl_pr)

    logo_cell = header_table.cell(0, 0)
    logo_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    logo_para = logo_cell.paragraphs[0]
    logo_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    logo_para.clear()

    run1 = logo_para.add_run("Kimley")
    run1.font.size = Pt(28)
    run1.font.bold = False
    run1.font.color.rgb = RGBColor(88, 89, 91)
    run1.font.name = "Arial Narrow"

    run2 = logo_para.add_run("»")
    run2.font.size = Pt(28)
    run2.font.bold = False
    run2.font.color.rgb = RGBColor(88, 89, 91)
    run2.font.name = "Arial Narrow"

    run3 = logo_para.add_run("Horn")
    run3.font.size = Pt(28)
    run3.font.bold = False
    run3.font.color.rgb = RGBColor(166, 25, 46)
    run3.font.name = "Arial Narrow"

    page_cell = header_table.cell(0, 1)
    page_cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    page_para = page_cell.paragraphs[0]
    page_para.alignment = WD_ALIGN_PARAGRAPH.RIGHT

    run = page_para.add_run("Page ")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.italic = True
    run.font.color.rgb = RGBColor(0, 0, 0)

    fld_char1 = OxmlElement("w:fldChar")
    fld_char1.set(qn("w:fldCharType"), "begin")
    instr_text = OxmlElement("w:instrText")
    instr_text.set(qn("xml:space"), "preserve")
    instr_text.text = "PAGE"
    fld_char2 = OxmlElement("w:fldChar")
    fld_char2.set(qn("w:fldCharType"), "end")
    run._r.append(fld_char1)
    run._r.append(instr_text)
    run._r.append(fld_char2)


def create_footer(section) -> None:
    footer = section.footer
    footer.is_linked_to_previous = False

    widths = [Inches(1.1), Inches(0.01), Inches(4.23), Inches(0.01), Inches(0.96)]
    colors = ["5F5F5F", None, "A20C33", None, "A20C33"]
    texts = [
        "kimley-horn.com",
        "",
        "200 Central Avenue Suite 600 St. Petersburg, FL 33701",
        "",
        "(727) 822-5150",
    ]

    table = footer.add_table(rows=1, cols=5, width=sum(widths))
    table.allow_autofit = False
    remove_table_borders(table)

    row = table.rows[0]
    row.height = Inches(0.22)
    row.height_rule = WD_ROW_HEIGHT_RULE.EXACTLY

    for idx, cell in enumerate(row.cells):
        table.columns[idx].width = widths[idx]
        cell.width = widths[idx]

        if colors[idx]:
            set_cell_background(cell, colors[idx])

        if colors[idx]:
            set_cell_margins(cell, top=20, bottom=20, start=40, end=40)
        else:
            set_cell_margins(cell, top=0, bottom=0, start=0, end=0)

        cell.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER

        if texts[idx]:
            para = cell.paragraphs[0]
            para.paragraph_format.space_before = Pt(0)
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.alignment = WD_ALIGN_PARAGRAPH.CENTER
            para.clear()

            run = para.add_run(texts[idx])
            run.font.name = "Arial"
            run.font.size = Pt(8)
            run.font.color.rgb = RGBColor(255, 255, 255)


def add_opening_section(doc: docx.Document, client_info: Dict[str, str], project_info: Dict[str, str]) -> None:
    date_para = doc.add_paragraph()
    date_para.alignment = WD_ALIGN_PARAGRAPH.LEFT
    run = date_para.add_run(project_info["date"])
    run.font.name = "Arial"
    run.font.size = Pt(10)
    date_para.paragraph_format.space_after = Pt(0)
    date_para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run(client_info["name"])
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    run = para.add_run(client_info.get("legal_entity", client_info["name"]))
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    run = para.add_run(client_info["address1"])
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    run = para.add_run(client_info["address2"])
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run("Re:\t" + project_info["name"])
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    if project_info.get("address"):
        para = doc.add_paragraph()
        run = para.add_run("\t" + project_info["address"])
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    run = para.add_run("\t" + project_info.get("city_state_zip", project_info.get("city", "")))
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    contact = client_info.get("contact") or "Client"
    para = doc.add_paragraph()
    run = para.add_run(f"Dear {contact}:")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    opening_text = (
        'Kimley-Horn and Associates, Inc. ("Kimley-Horn") is pleased to submit this letter agreement (the '
        '"Agreement") to '
        f'{client_info.get("legal_entity", client_info["name"])} ("the Client") for professional consulting '
        "services for the above referenced project."
    )
    run = para.add_run(opening_text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_project_understanding(doc: docx.Document, project_info: Dict[str, str], assumptions: List[str]) -> None:
    para = doc.add_paragraph()
    run = para.add_run("PROJECT UNDERSTANDING")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_scope_of_services(
    doc: docx.Document,
    selected_tasks: Dict[str, Dict[str, Any]],
    permits: List[str],
    included_additional_services: Optional[List[str]] = None,
    task_descriptions_override: Optional[Dict[str, str]] = None,
) -> None:
    if included_additional_services is None:
        included_additional_services = []
    task_descriptions_override = task_descriptions_override or {}

    para = doc.add_paragraph()
    run = para.add_run("Scope of Services")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run("Kimley-Horn will provide the services specifically set forth below.")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    sub_section_keywords = [
        "cover sheet",
        "general notes",
        "utility plan",
        "site layout",
        "site plan",
        "grading plan",
        "drainage plan",
        "paving",
        "erosion control",
        "detail",
        "existing conditions",
        "demolition",
        "stormwater pollution",
        "civil details",
        "construction specifications",
    ]

    for task_num in sorted(selected_tasks.keys(), key=int):
        task = selected_tasks[task_num]
        override_text = (task_descriptions_override.get(task_num) or "").strip()

        if override_text:
            descriptions = [line.rstrip() for line in override_text.splitlines()]
        elif task_num == "310" and "hours" in task:
            hours = task["hours"]
            descriptions = []
            for desc in TASK_DESCRIPTIONS[task_num]:
                desc = desc.replace("{shop_drawing_hours}", str(hours["shop_drawing"]))
                desc = desc.replace("{rfi_hours}", str(hours["rfi"]))
                desc = desc.replace("{oac_meetings}", str(hours["oac_meetings"]))
                desc = desc.replace("{site_visits}", str(hours["site_visits"]))
                desc = desc.replace("{record_drawing_hours}", str(hours["record_drawing"]))
                desc = desc.replace("{total_hours}", str(hours["total"]))
                descriptions.append(desc)
        elif task_num == "150" and permits:
            descriptions = [
                "Kimley-Horn will prepare and submit on the Client's behalf the civil construction documents to the following agencies:"
            ]
            descriptions.extend(permits)
            descriptions.extend(
                [
                    "Includes development of a Stormwater Ownership and Maintenance (O&M) Plan",
                    "Kimley-Horn will respond to a maximum of three (3) requests for information during the agency review process for obtaining the above permits.",
                    "**BOLD:**Permit fees and impact fees are not included. Kimley-Horn does not guarantee the issuance of permits or approvals.",
                ]
            )
        else:
            descriptions = TASK_DESCRIPTIONS.get(task_num, [])

        doc.add_paragraph()

        para = doc.add_paragraph()
        run = para.add_run(f"Task {task_num} – {task['name'].replace('Civil ', '')}")
        run.font.name = "Arial"
        run.font.size = Pt(10)
        run.font.bold = True
        run.font.underline = True
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

        permit_list_started = False

        for desc in descriptions:
            if not desc.strip():
                doc.add_paragraph()
                continue

            is_permit_bullet = task_num == "150" and desc in permits

            if task_num == "150" and "following agencies:" in desc:
                para = doc.add_paragraph()
                run = para.add_run(desc)
                run.font.name = "Arial"
                run.font.size = Pt(10)
                para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.line_spacing = 1.0
                doc.add_paragraph()
                permit_list_started = True
                continue

            if is_permit_bullet:
                para = doc.add_paragraph(style="List Bullet")
                para.paragraph_format.left_indent = Inches(0.25)
                run = para.add_run(desc)
                run.font.name = "Arial"
                run.font.size = Pt(10)
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.line_spacing = 1.0
                continue

            if desc.strip().startswith("- "):
                para = doc.add_paragraph(style="List Bullet")
                run = para.add_run(desc.strip()[2:].strip())
                run.font.name = "Arial"
                run.font.size = Pt(10)
                para.alignment = WD_ALIGN_PARAGRAPH.LEFT
                para.paragraph_format.space_after = Pt(0)
                para.paragraph_format.line_spacing = 1.0
                continue

            if permit_list_started and not is_permit_bullet:
                permit_list_started = False
                doc.add_paragraph()

            is_bold_para = desc.startswith("**BOLD:**")
            is_subsection = (
                len(desc) < 100
                and any(kw in desc.lower() for kw in sub_section_keywords)
                and not desc.endswith(".")
                and not desc.startswith("**NOTE:**")
                and not desc.startswith("**BOLD:**")
            )

            if is_subsection or desc.startswith("**NOTE:**"):
                doc.add_paragraph()

            para = doc.add_paragraph()
            is_note = desc.startswith("**NOTE:**")

            if is_note:
                run = para.add_run(desc.replace("**NOTE:**", "Note:"))
                run.font.name = "Arial"
                run.font.size = Pt(10)
                run.font.bold = True
                run.font.italic = True
            elif is_bold_para:
                run = para.add_run(desc.replace("**BOLD:**", ""))
                run.font.name = "Arial"
                run.font.size = Pt(10)
                run.font.bold = True
            else:
                run = para.add_run(desc)
                run.font.name = "Arial"
                run.font.size = Pt(10)
                if is_subsection:
                    run.font.underline = True

            para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = 1.0

            if is_note:
                doc.add_paragraph()

    if included_additional_services:
        doc.add_paragraph()

        para = doc.add_paragraph()
        run = para.add_run("Additional Services Included in This Proposal:")
        run.font.name = "Arial"
        run.font.size = Pt(10)
        run.font.bold = True
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.line_spacing = 1.0

        for service in included_additional_services:
            para = doc.add_paragraph(style="List Bullet")
            run = para.add_run(service)
            run.font.name = "Arial"
            run.font.size = Pt(10)
            para.alignment = WD_ALIGN_PARAGRAPH.LEFT
            para.paragraph_format.space_after = Pt(0)
            para.paragraph_format.line_spacing = 1.0

        doc.add_paragraph()


def add_scope_table(
    doc: docx.Document,
    selected_tasks: Dict[str, Dict[str, Any]],
    included_additional_services_with_fees: Optional[Dict[str, int]] = None,
) -> None:
    if included_additional_services_with_fees is None:
        included_additional_services_with_fees = {}

    total_fee = sum(task["fee"] for task in selected_tasks.values())
    total_fee += sum(included_additional_services_with_fees.values())

    num_additional = len(included_additional_services_with_fees)
    num_rows = len(selected_tasks) + num_additional + 2

    table = doc.add_table(rows=num_rows, cols=4)
    table.style = "Light Grid Accent 1"

    header_cells = table.rows[0].cells
    header_cells[0].text = "Task Number & Name"
    header_cells[1].text = "Task Number & Name"
    header_cells[2].text = "Fee"
    header_cells[3].text = "Type"

    for cell in header_cells:
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = "Arial"

    row_idx = 1
    for task_num, task in sorted(selected_tasks.items(), key=lambda item: int(item[0])):
        row = table.rows[row_idx]
        row.cells[0].text = task_num
        row.cells[1].text = task["name"]
        row.cells[2].text = f"$ {task['fee']:,}"
        row.cells[3].text = task["type"]

        for cell in row.cells:
            cell.paragraphs[0].runs[0].font.size = Pt(10)
            cell.paragraphs[0].runs[0].font.name = "Arial"

        row_idx += 1

    as_num = 1
    for service_name, service_fee in included_additional_services_with_fees.items():
        row = table.rows[row_idx]
        row.cells[0].text = f"AS-{as_num}"
        row.cells[1].text = service_name
        row.cells[2].text = f"$ {service_fee:,}"
        row.cells[3].text = "Hourly, Not-to-Exceed"

        for cell in row.cells:
            cell.paragraphs[0].runs[0].font.size = Pt(10)
            cell.paragraphs[0].runs[0].font.name = "Arial"

        row_idx += 1
        as_num += 1

    total_row = table.rows[-1]
    total_row.cells[0].text = "Total"
    total_row.cells[1].text = "Total"
    total_row.cells[2].text = f"$ {total_fee:,}"
    total_row.cells[3].text = f"$ {total_fee:,}"

    for cell in total_row.cells:
        cell.paragraphs[0].runs[0].font.bold = True
        cell.paragraphs[0].runs[0].font.size = Pt(10)
        cell.paragraphs[0].runs[0].font.name = "Arial"

    doc.add_paragraph()

    task_list = ", ".join(sorted(selected_tasks.keys(), key=int))
    para = doc.add_paragraph()
    run = para.add_run(
        f"Kimley-Horn will perform the services in Tasks {task_list} on a labor fee plus expense basis with the maximum labor fee shown above."
    )
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0


def add_additional_services_section(doc: docx.Document, excluded_additional_services: List[str]) -> None:
    if not excluded_additional_services:
        return

    para = doc.add_paragraph()
    run = para.add_run("ADDITIONAL SERVICES")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(162, 12, 51)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = (
        "Based on the information of which we are aware, we have prepared a proposal that we believe to be comprehensive. "
        "In the event that an unforeseen issue(s) should arise, we remain available to provide additional services, as requested by you, "
        "on the basis of our hourly rates or an agreed upon lump sum amount. Potential services not addressed in this proposal are:"
    )
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    for service in excluded_additional_services:
        para = doc.add_paragraph(style="List Bullet")
        run = para.add_run(service)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_information_provided_section(doc: docx.Document) -> None:
    para = doc.add_paragraph()
    run = para.add_run("INFORMATION PROVIDED BY THE CLIENT")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(162, 12, 51)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = "The following information, upon which the consultant may rely, will be provided to Kimley-Horn by the Client or its representative:"
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    client_provided_items = [
        "Building footprints in AutoCAD format",
        "Boundary, Topographic, and Tree survey in AutoCAD format",
        "All Application/Permit Fees",
        "Geotechnical survey",
        "Building elevations",
    ]

    for item in client_provided_items:
        para = doc.add_paragraph(style="List Bullet")
        run = para.add_run(item)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_client_responsibilities_section(doc: docx.Document) -> None:
    para = doc.add_paragraph()
    run = para.add_run("CLIENT RESPONSIBILITIES")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(162, 12, 51)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = "In addition to other responsibilities set out in this Agreement, the Client shall:"
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    client_responsibilities = [
        "Provide access to the project site(s) or other land which Kimley-Horn is conduct any field work in a timely manner.",
        "Provide prompt notice whenever it observes or otherwise becomes aware of any development that affects the scope or timing of Kimley-Horn's performance.",
        "Examine and provide comments and/or decisions with respect to any Kimley-Horn interim or final deliverables within a period mutually agreed upon.",
    ]

    for responsibility in client_responsibilities:
        para = doc.add_paragraph(style="List Bullet")
        run = para.add_run(responsibility)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_schedule_section(doc: docx.Document) -> None:
    para = doc.add_paragraph()
    run = para.add_run("SCHEDULE")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(162, 12, 51)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = (
        "Consultant shall provide the services described in the above scope as expeditiously as practical to meet a mutually agreed upon schedule. "
        "This Agreement is made in anticipation of continuous permitting conditions and orderly progress through completion of the services. "
        "The mutually agreed upon schedule shall be extended as necessary for delays or suspensions due to circumstances that the Consultant does not control."
    )
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_fee_and_billing_section(doc: docx.Document, selected_tasks: Dict[str, Dict[str, Any]]) -> None:
    para = doc.add_paragraph()
    run = para.add_run("FEE AND BILLING")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(162, 12, 51)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    lump_sum_tasks = []
    hourly_tasks = []
    hourly_nte_tasks = []

    for task_num, task in selected_tasks.items():
        fee_type = task.get("type", "Hourly, Not-to-Exceed")
        if fee_type == "Lump Sum":
            lump_sum_tasks.append(task_num)
        elif fee_type == "Hourly":
            hourly_tasks.append(task_num)
        else:
            hourly_nte_tasks.append(task_num)

    if lump_sum_tasks:
        para = doc.add_paragraph()
        task_list = ", ".join(sorted(lump_sum_tasks, key=int))
        text = f"Kimley-Horn will perform the Services in Tasks {task_list} for the total lump sum labor fee shown in the table above."
        run = para.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.line_spacing = 1.0

    if hourly_tasks:
        para = doc.add_paragraph()
        task_list = ", ".join(sorted(hourly_tasks, key=int))
        text = (
            f"Kimley-Horn will perform the Services in Tasks {task_list} on a labor fee plus expense basis. "
            "Labor fee will be billed on an hourly basis according to Kimley-Horn's then-current rates."
        )
        run = para.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.line_spacing = 1.0

    if hourly_nte_tasks:
        para = doc.add_paragraph()
        task_list = ", ".join(sorted(hourly_nte_tasks, key=int))
        text = (
            f"Kimley-Horn will perform the services in Tasks {task_list} on a labor fee plus expense basis with the maximum "
            "labor fee shown in the table above. Labor fee will be billed on an hourly basis according to Kimley-Horn's then-current rates."
        )
        run = para.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.line_spacing = 1.0

        para = doc.add_paragraph()
        text = "Kimley-Horn will not exceed the total maximum labor fee shown without authorization from the Client. However, Kimley-Horn reserves the right to reallocate amounts among tasks as necessary."
        run = para.add_run(text)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(6)
        para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = (
        "Direct reimbursable expenses such as express delivery services, air travel, and other direct expenses are not included in the above fee table "
        "and will be billed at 1.15 times cost. A percentage of labor fee will be added to each invoice to cover certain other expenses such as "
        "telecommunications, in-house reproduction, postage, supplies, project related computer time, and local mileage. Administrative time related "
        "to the project will be billed hourly. All permitting, application, and similar project fees will be paid directly by the Client. Should the "
        "Client request Kimley-Horn to advance any such project fees on the Client's behalf, an invoice for such fees, with a fifteen percent (15%) "
        "markup, will be immediately issued to and paid by the Client."
    )
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = (
        "Fees and expenses will be invoiced monthly based, as applicable, upon the percentage of services completed or actual services performed, plus "
        "expenses incurred as of the invoice date. Payment will be due within 25 days of the date of the invoice and should include the invoice number "
        "and Kimley-Horn project number."
    )
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()


def add_closure_section(doc: docx.Document, client_info: Dict[str, str], invoice_info: Dict[str, str]) -> None:
    para = doc.add_paragraph()
    run = para.add_run("CLOSURE")
    run.font.name = "Arial"
    run.font.size = Pt(11)
    run.font.bold = True
    run.font.color.rgb = RGBColor(162, 12, 51)
    para.alignment = WD_ALIGN_PARAGRAPH.CENTER
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    text = (
        "In addition to the matters set forth herein, our Agreement shall include and be subject to, and only to, the terms and conditions in the "
        "attached Standard Provisions, which are incorporated by reference. As used in the Standard Provisions, the term \"the Consultant\" shall refer "
        "to Kimley-Horn and Associates, Inc., and the term \"the Client\" shall refer to "
        f"{client_info.get('legal_entity', client_info.get('name', ''))}."
    ).strip()
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    text = (
        "Kimley-Horn, in an effort to expedite invoices and reduce paper waste, offers its clients the option to receive electronic invoices. "
        "These invoices come via email in an Adobe PDF format. Please select a billing method from the choices below:"
    )
    run = para.add_run(text)
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    invoice_email = invoice_info.get("email", "_" * 60)
    run = para.add_run(f"____ Please email all invoices to {invoice_email}")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(3)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    invoice_cc_email = invoice_info.get("cc_email", "_" * 60)
    if invoice_cc_email:
        run = para.add_run(f"____ Please copy {invoice_cc_email}")
    else:
        run = para.add_run(f"____ Please copy {'_' * 60}")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run("Accepted by:")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    run.font.bold = True
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    signer_name = invoice_info.get("signer_name", "").strip()
    if signer_name:
        run = para.add_run(f"NAME: {signer_name}")
    else:
        run = para.add_run("NAME: _______________________________")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    signer_title = invoice_info.get("signer_title", "").strip()
    if signer_title:
        run = para.add_run(f"TITLE: {signer_title}")
    else:
        run = para.add_run("TITLE:_________________________________")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    para = doc.add_paragraph()
    run = para.add_run("DATE: _______________________________")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.paragraph_format.space_after = Pt(6)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run("Attachment - Standard Provisions")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    run.font.italic = True
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0


def generate_proposal_document(
    client_info: Dict[str, str],
    project_info: Dict[str, str],
    selected_tasks: Dict[str, Dict[str, Any]],
    assumptions: List[str],
    permits: List[str],
    invoice_info: Dict[str, str],
    included_additional_services: List[str],
    included_additional_services_with_fees: Dict[str, int],
    excluded_additional_services: List[str],
    output_path: pathlib.Path,
    task_descriptions_override: Optional[Dict[str, str]] = None,
) -> pathlib.Path:
    doc = Document()

    section = doc.sections[0]
    section.top_margin = Inches(1.0)
    section.bottom_margin = Inches(1.0)
    section.left_margin = Inches(1.0)
    section.right_margin = Inches(1.0)

    create_header(section)
    create_footer(section)

    add_opening_section(doc, client_info, project_info)
    add_project_understanding(doc, project_info, assumptions)
    add_scope_of_services(doc, selected_tasks, permits, included_additional_services, task_descriptions_override)
    add_scope_table(doc, selected_tasks, included_additional_services_with_fees)
    add_information_provided_section(doc)
    add_client_responsibilities_section(doc)
    add_schedule_section(doc)
    add_fee_and_billing_section(doc, selected_tasks)
    add_additional_services_section(doc, excluded_additional_services)
    add_closure_section(doc, client_info, invoice_info)

    doc.save(output_path)
    return output_path


def _build_assumptions_for_doc() -> List[str]:
    proj = state["project"]
    intake = state["intake"]
    city_name = expand_city_name(intake.get("city", "") or "")
    county_name = intake.get("county", "") or ""
    if city_name and "unincorporated" in city_name.lower():
        jurisdiction = f"{county_name} County".strip()
    else:
        jurisdiction = city_name or f"{county_name} County".strip()
    if not jurisdiction:
        jurisdiction = "jurisdiction"

    assumptions = [
        ("assump_one_phase", "The project will be designed, permitted, and constructed in one phase."),
        ("assump_waivers_addsvc", "If waivers are required, that will be considered an additional service."),
        (
            "assump_water_sewer_cosp",
            f"Water and Sewer will be served by {jurisdiction}. It is assumed existing infrastructure is adequate. Lift station not required; can be added if required.",
        ),
        ("assump_no_offsite", "Offsite roadway improvements or utility extensions not within the site area will be considered a separate scope."),
        ("assump_no_platting", "It is assumed that platting is not required; platting assistance can be provided as a separate scope."),
        ("assump_no_traffic", "It is assumed that no traffic analysis is required; if needed it can be provided as an additional service."),
        ("assump_geotech_by_client", "A geotechnical report with pavement recommendations, borings, and groundwater information will be provided by Client."),
        ("assump_no_wetlands", "No wetlands are present on the subject site."),
        ("assump_no_flood_comp", "No floodplain compensation is anticipated to be required."),
        ("assump_no_protected_species", "No protected species are anticipated to be present on the subject site."),
    ]

    checked = proj.get("assumptions_checked", {}) or {}
    selected = [label for key, label in assumptions if checked.get(key)]
    extra = (proj.get("assumptions_other") or "").strip()
    if extra:
        selected.append(extra)
    return selected


def _build_selected_tasks_for_doc() -> Dict[str, Dict[str, Any]]:
    selected = {}
    scope = state["scope"]
    selected_tasks = scope.get("selected_tasks", {}) or {}
    for task_num, task in selected_tasks.items():
        default_def = DEFAULT_FEES.get(task_num, {})
        fee = int(parse_number(task.get("fee"), 0))
        entry = {
            "name": task.get("name") or default_def.get("name", f"Task {task_num}"),
            "fee": fee,
            "type": task.get("type") or default_def.get("type", "Hourly, Not-to-Exceed"),
        }
        if task_num == "310" and task.get("hours"):
            entry["hours"] = task["hours"]
        selected[task_num] = entry
    return selected


def _build_permit_list_for_doc() -> List[str]:
    intake = state["intake"]
    permits_state = state["permits"]
    permit_flags = permits_state.get("permit_flags", {}) or {}

    permit_config = PERMIT_MAPPING.get(intake.get("county", ""), {})
    ahj_name = permit_config.get("ahj_name", "Authority Having Jurisdiction")
    wmd_short = permit_config.get("wmd_short", "Water Management District")

    permit_list: List[str] = []
    if permit_flags.get("permit_ahj"):
        permit_list.append(ahj_name)
    if permit_flags.get("permit_sewer"):
        permit_list.append("Sewer Provider")
    if permit_flags.get("permit_water"):
        permit_list.append("Water Provider")
    if permit_flags.get("permit_site_plan_review"):
        permit_list.append("Site Plan / Development Review")
    if permit_flags.get("permit_site_eng_grading"):
        permit_list.append("Site Engineering, Grading & Drainage")
    if permit_flags.get("permit_row_utilization"):
        permit_list.append("Right-of-Way Utilization Permit")
    if permit_flags.get("permit_zoning_clearance"):
        permit_list.append("Zoning Clearance")
    if permit_flags.get("permit_wmd_erp"):
        permit_list.append(f"{wmd_short} ERP")
    if permit_flags.get("permit_fdep"):
        permit_list.append("FDEP Potable Water/Wastewater")
    if permit_flags.get("permit_fdot_drainage"):
        permit_list.append("FDOT Drainage Connection")
    if permit_flags.get("permit_floodplain"):
        permit_list.append("Floodplain / Construction in Flood Zone")
    if permit_flags.get("permit_utilities_conn"):
        permit_list.append("Utilities Connection Request")
    if permit_flags.get("permit_reclaimed_water"):
        permit_list.append("Reclaimed Water Connection + Inspection")
    if permit_flags.get("permit_fdot_driveway"):
        permit_list.append("FDOT Driveway Connection")
    if permit_flags.get("permit_fdot_utility"):
        permit_list.append("FDOT Utility Connection")
    if permit_flags.get("permit_fdot_general_use"):
        permit_list.append("FDOT General Use Permit")
    if permit_flags.get("permit_fdot_construction"):
        permit_list.append("FDOT Construction Agreement")
    if permit_flags.get("permit_fema"):
        permit_list.append("FEMA")

    return permit_list


def _build_task_description_overrides() -> Dict[str, str]:
    scope = state["scope"]
    overrides = dict(scope.get("task_text_overrides", {}) or {})

    task_120_text = (overrides.get("120") or scope.get("task_120_text") or "").strip()
    if task_120_text:
        overrides["120"] = task_120_text

    if not overrides.get("130"):
        paragraph = (scope.get("task_130_paragraph") or "").strip()
        items = [item.strip() for item in scope.get("task_130_items", []) if (item or "").strip()]
        lines: List[str] = []
        if paragraph:
            lines.append(paragraph)
        if items:
            if lines:
                lines.append("")
            lines.append("The DD plans will include the following:")
            lines.extend([f"- {item}" for item in items])
        if lines:
            overrides["130"] = "\n".join(lines).strip()

    return overrides

    if project_info.get("description"):
        para = doc.add_paragraph()
        run = para.add_run(project_info["description"])
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run("Kimley-Horn understands the following in preparing this proposal:")
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    for assumption in assumptions:
        para = doc.add_paragraph(style="List Bullet")
        run = para.add_run(assumption)
        run.font.name = "Arial"
        run.font.size = Pt(10)
        para.alignment = WD_ALIGN_PARAGRAPH.LEFT
        para.paragraph_format.space_after = Pt(0)
        para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

    para = doc.add_paragraph()
    run = para.add_run(
        "If any of these assumptions are not correct, then the scope and fee will change. "
        "Based on the above understanding, Kimley-Horn proposes the following scope of services:"
    )
    run.font.name = "Arial"
    run.font.size = Pt(10)
    para.alignment = WD_ALIGN_PARAGRAPH.JUSTIFY
    para.paragraph_format.space_after = Pt(0)
    para.paragraph_format.line_spacing = 1.0

    doc.add_paragraph()

def generate_word_doc() -> pathlib.Path:
    output_dir = BASE_DIR / "Generated"
    output_dir.mkdir(parents=True, exist_ok=True)
    timestamp = datetime.datetime.now().strftime("%Y%m%d-%H%M%S")
    project_name = (state["project"].get("project_name") or "Proposal").strip().replace(" ", "_")
    output_path = output_dir / f"{project_name}_{timestamp}.docx"

    doc = docx.Document(TEMPLATE_DOC_PATH)
    _apply_template_placeholders(doc)
    doc.save(output_path)
    return output_path


# ---------------------------------------------------------------------
# UI styling
# ---------------------------------------------------------------------
ui.add_css(
    """
    @import url("https://fonts.googleapis.com/css2?family=IBM+Plex+Sans:wght@400;500;600;700&family=IBM+Plex+Serif:wght@600;700&display=swap");
    :root {
        --navy: #0b1f3a;
        --navy-2: #122c54;
        --ink: #101820;
        --paper: #f7f8fb;
        --panel: #ffffff;
        --border: #c9d3e1;
        --field-radius: 8px;
        --font-sans: "IBM Plex Sans", "Noto Sans", sans-serif;
        --font-serif: "IBM Plex Serif", "Noto Serif", serif;
    }
    body, .q-app {
        background: var(--paper);
        color: var(--ink);
        font-family: var(--font-sans);
    }
    .q-tab-panel {
        padding: 0;
    }
    .text-h4, .text-h5, .text-h6, .section-title, .q-tab__label {
        font-family: Arial, sans-serif;
        letter-spacing: 0.2px;
    }
    .tab-card {
        background: transparent;
        border: none;
        border-radius: 0;
        padding: 0;
        box-shadow: none;
    }
    .section-card {
        background: transparent;
        border: none;
        border-radius: 0;
        padding: 0;
        box-shadow: none;
    }
    .card {
        background: var(--panel);
        border: 1px solid var(--border);
        border-radius: 12px;
        padding: 16px;
    }
    .section-title {
        font-weight: 700;
        color: var(--navy);
        margin-top: 6px;
        font-size: 1.05rem;
    }
    .field-label {
        font-weight: 600;
        color: var(--navy);
        font-size: 0.85rem;
        margin-bottom: 1px;
        line-height: 0.1;
    }
    .total-badge {
        background: #f1f5fb;
        border: 2px solid var(--navy);
        color: var(--navy);
        border-radius: 10px;
        padding: 10px 14px;
        font-weight: 700;
        text-align: right;
    }
    .muted {
        color: #55657d;
        font-size: 0.85rem;
    }
    .q-field {
        position: relative;
    }
    .q-field__control {
        border: 1px solid var(--border);
        border-radius: var(--field-radius);
        background: #ffffff;
        padding: 8px 10px;
        box-shadow: 0 2px 6px rgba(11, 31, 58, 0.06);
        align-items: center;
        overflow: visible;
    }
    .q-field:not(.q-field--textarea) .q-field__control {
        min-height: 40px;
        height: 40px;
    }
    .q-field--focused .q-field__control {
        border-color: var(--navy);
        box-shadow: 0 0 0 2px rgba(11, 31, 58, 0.12);
    }
    .q-field__label {
        color: var(--navy) !important;
        font-weight: 600 !important;
        font-size: 0.85rem !important;
        position: absolute !important;
        top: -22px !important;
        left: 8px !important;
        transform: none !important;
        text-align: left !important;
        background: var(--paper) !important;
        padding: 0 4px !important;
        z-index: 2 !important;
        line-height: 1 !important;
        pointer-events: none !important;
    }
    .q-field__native, .q-field__input {
        color: #5b667a;
        padding: 0;
        font-weight: 400;
    }
    .center-select .q-field__control,
    .center-select .q-field__control-container,
    .center-select .q-select__selection {
        align-items: center !important;
    }
    .center-select .q-select__selection,
    .center-select .q-field__native,
    .center-select .q-field__input,
    .center-select .q-select__input {
        text-align: left !important;
        justify-content: flex-start !important;
        width: 100% !important;
    }
    .center-select .q-field__append {
        margin-left: auto !important;
    }
    .lookup-summary-field {
        width: 500px !important;
        max-width: 500px !important;
    }
    .lookup-summary-field .q-field__control {
        width: 500px !important;
    }
    .lookup-summary-field textarea,
    .lookup-summary-field input {
        width: 500px !important;
    }
    .prop-address-field {
        width: 500px !important;
        max-width: 500px !important;
    }
    .prop-address-field .q-field__control {
        width: 500px !important;
    }
    .prop-address-field textarea,
    .prop-address-field input {
        width: 500px !important;
    }
    .client-entity-field {
        width: 500px !important;
        max-width: 500px !important;
    }
    .client-entity-field .q-field__control {
        width: 500px !important;
    }
    .client-entity-field textarea,
    .client-entity-field input {
        width: 500px !important;
    }
    .q-field__native::placeholder,
    .q-field__input::placeholder {
        color: #9aa5b1;
        font-family: var(--font-sans);
        font-weight: 300;
    }
    .q-field__control:before,
    .q-field__control:after {
        display: none;
    }
    .q-field--stacked .q-field__control {
        align-items: flex-start;
        padding-top: 8px;
    }
    .q-tabs {
        border-bottom: 1px solid var(--border);
    }
    .tabs-left {
        width: fit-content;
        align-self: flex-start;
    }
    .tabs-left .q-tabs__content {
        justify-content: flex-start;
    }
    .q-tab {
        background: #eef2f7;
        border: 1px solid var(--border);
        border-bottom: none;
        border-radius: 12px 12px 0 0;
        margin-right: 8px;
        padding: 8px 16px;
    }
    .q-tab--active {
        background: #f7f9fc;
    }
    .q-tab__indicator {
        height: 2px;
        background: #ff3b30;
    }
    .q-btn {
        background: #5a8fcf;
        color: #ffffff;
        border-radius: 8px;
        text-transform: uppercase;
        font-weight: 600;
        padding: 10px 16px;
        box-shadow: 0 4px 10px rgba(11, 31, 58, 0.12);
    }
    .q-btn:hover {
        background: #4f80bc;
    }
    .info-box {
        display: block;
        background: #dbeafe;
        border: 1px solid #bfdbfe;
        color: #1e3a8a;
        padding: 12px 14px;
        border-radius: 10px;
    }
    .task-row {
        gap: 18px;
    }
    .task-check {
        flex: 0 0 44px;
    }
    .task-label {
        flex: 1 1 auto;
        font-weight: 600;
    }
    .task-fee {
        flex: 0 0 260px;
        margin-left: auto;
    }
    .task-label em {
        font-weight: 400;
        color: #6b7280;
    }
    .cps-row {
        gap: 12px;
    }
    .cps-check {
        flex: 0 0 64px;
    }
    .cps-service {
        flex: 1 1 auto;
    }
    .cps-hours,
    .cps-rate,
    .cps-cost {
        flex: 0 0 120px;
    }
    .cps-grid {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        column-gap: 28px;
        row-gap: 16px;
    }
    .cps-col {
        width: 100%;
    }
    .addl-fee {
        width: 220px;
        max-width: 220px;
        align-self: center;
    }
    .addl-row {
        display: grid;
        grid-template-columns: minmax(0, 1fr) 220px;
        column-gap: 16px;
        align-items: center;
    }
    .addl-checkbox {
        display: flex;
        align-items: center;
    }
    .addl-checkbox .q-checkbox__label {
        white-space: normal;
        line-height: 1.2;
    }
    .addl-checkbox .q-checkbox__inner {
        margin-top: 0;
    }
    .addl-grid {
        display: grid;
        grid-template-columns: repeat(2, minmax(0, 1fr));
        column-gap: 24px;
        row-gap: 14px;
    }
    .invoice-stack {
        max-width: 520px;
    }
    .invoice-grid {
        display: grid;
        grid-template-columns: minmax(0, 520px) minmax(0, 520px);
        column-gap: 40px;
        row-gap: 16px;
        align-items: start;
    }
    .desc-textarea {
        width: 800px !important;
        max-width: 800px !important;
    }
    .desc-textarea .q-field__control {
        width: 800px;
        min-height: 130px !important;
        height: 130px !important;
        align-items: stretch;
    }
    .desc-textarea textarea {
        width: 800px !important;
        min-height: 120px !important;
        height: 120px !important;
        max-height: 120px !important;
    }
    .desc-textarea .q-field__native {
        min-height: 120px !important;
        height: 120px !important;
        max-height: 120px !important;
    }
    .wide-textarea {
        width: 800px !important;
        max-width: 800px !important;
    }
    .wide-textarea .q-field__control {
        width: 800px;
        min-height: 130px !important;
        height: 130px !important;
        align-items: stretch;
    }
    .wide-textarea textarea {
        width: 800px !important;
        min-height: 120px !important;
        height: 120px !important;
        max-height: 120px !important;
    }
    .scope-textarea {
        width: 800px !important;
        max-width: 800px !important;
    }
    .scope-textarea .q-field__control {
        width: 800px;
        min-height: 300px !important;
        height: 300px !important;
        align-items: stretch;
    }
    .scope-textarea textarea,
    .scope-textarea .q-field__native {
        width: 800px !important;
        min-height: 290px !important;
        height: 290px !important;
        max-height: 290px !important;
    }
    .sd-textarea {
        width: 800px !important;
        max-width: 800px !important;
    }
    .sd-textarea .q-field__control {
        width: 800px;
        min-height: 100px !important;
        height: 100px !important;
        align-items: stretch;
    }
    .sd-textarea textarea,
    .sd-textarea .q-field__native {
        width: 800px !important;
        min-height: 90px !important;
        height: 90px !important;
        max-height: 90px !important;
    }
    .dd-items-grid {
        display: grid;
        grid-template-columns: repeat(2, 600px);
        column-gap: 24px;
        row-gap: 12px;
        align-items: start;
    }
    .dd-item {
        width: 600px;
        max-width: 600px;
    }
    """
)


def render_tab1() -> None:
    intake = state["intake"]
    project = state["project"]
    client = state["client"]

    ui.label("Project Info — Intake (Lookup)").classes("text-h4 q-mb-md")
    with ui.row().classes("w-full items-start no-wrap gap-8"):
        with ui.column().classes("col-6"):
            with ui.card().classes("section-card w-full"):
                ui.label("Property Lookup").classes("section-title")
                with ui.row().classes("w-full items-start no-wrap gap-4"):
                    parcel_input = labeled_input(
                        "Parcel ID",
                        value=intake.get("parcel_id", ""),
                        placeholder="e.g. 19-31-17-73166-001-0010",
                        classes="col-8",
                    )
                    county_input = labeled_select(
                        "County",
                        ["Pinellas", "Hillsborough", "Pasco"],
                        value=intake.get("county", "Pinellas"),
                        classes="col-4 center-select",
                    )
                    ui_refs["parcel_id_input"] = parcel_input
                    ui_refs["county_input"] = county_input
                    parcel_input.on('input', lambda e: intake.__setitem__("parcel_id", e.value))
                    parcel_input.on('change', lambda e: intake.__setitem__("parcel_id", e.value))
                    parcel_input.on('update:model-value', lambda e: intake.__setitem__("parcel_id", e.value))
                    county_input.on('change', lambda e: intake.__setitem__("county", e.value))
                    county_input.on('update:model-value', lambda e: intake.__setitem__("county", e.value))

                def do_lookup() -> None:
                    parcel_id = (parcel_input.value or intake.get("parcel_id") or "").strip()
                    county = (county_input.value or intake.get("county", "Pinellas"))
                    set_intake_field("parcel_id", parcel_id)
                    set_intake_field("county", county)
                    parcel_input.value = parcel_id
                    county_input.value = county
                    parcel_input.update()
                    county_input.update()
                    if not parcel_id:
                        ui.notify("Please enter a parcel ID.", type="warning")
                        return
                    is_valid, error_msg = validate_parcel_id(parcel_id)
                    if not is_valid:
                        ui.notify(error_msg, type="negative")
                        return
                    if county != "Pinellas":
                        ui.notify("Property lookup is only implemented for Pinellas County right now.", type="warning")
                        return

                    ui.notify("Fetching property data...", type="info")
                    result = scrape_pinellas_property(parcel_id)
                    if not result.get("success"):
                        ui.notify(result.get("error", "Lookup failed"), type="negative")
                        return

                    intake["address"] = result.get("address", "") or ""
                    intake["city"] = expand_city_name(result.get("city", "") or "")
                    intake["zip"] = result.get("zip", "") or ""
                    intake["owner"] = result.get("owner", "") or ""
                    intake["land_use"] = result.get("land_use", "") or ""
                    intake["site_area_sqft"] = result.get("site_area_sqft", "") or ""
                    intake["site_area_acres"] = result.get("site_area_acres", "") or ""
                    intake["municipality"] = intake["city"]
                    intake["jurisdiction_display"] = intake["city"]

                    if "parcel_id_input" in ui_refs:
                        ui_refs["parcel_id_input"].value = parcel_id
                    if "county_input" in ui_refs:
                        ui_refs["county_input"].value = county

                    for key in ("city", "address", "owner", "land_use", "site_area_sqft", "site_area_acres"):
                        if key in ui_refs:
                            ui_refs[key].value = intake.get(key, "")

                    sync_project_address_from_intake()
                    refresh_project_understanding_if_auto()
                    refresh_tab2_stub()
                    refresh_zoning_controls()

                    ui.notify("Property data retrieved.", type="positive")

                ui.button("LOOKUP PROPERTY DATA", on_click=do_lookup, color="primary").classes("q-mt-md w-full")

                ui.label("Zoning Map Lookup").classes("section-title q-mt-md")

                def open_zoning_map() -> None:
                    city = expand_city_name(intake.get("city", "") or "")
                    address = intake.get("address", "") or ""
                    zip_code = intake.get("zip", "") or ""
                    map_url = _build_map_url_with_address(_get_city_map_url(city), address, city, zip_code)
                    if not map_url:
                        return
                    ui.navigate.to(map_url, new_tab=True)

                zoning_button = ui.button("OPEN ZONING AND LAND USE MAP", on_click=open_zoning_map).classes("q-mt-md w-full")
                ui_refs["zoning_button"] = zoning_button
                zoning_hint = ui.label("").classes("muted")
                zoning_hint.visible = False
                ui_refs["zoning_hint"] = zoning_hint
                zoning_status = ui.label("").classes("info-box q-mt-md")
                zoning_status.visible = False
                ui_refs["zoning_status"] = zoning_status
                refresh_zoning_controls()

            with ui.card().classes("section-card q-mt-md w-full"):
                ui.label("Lookup Summary (Auto-fills tokens)").classes("section-title")
                ui_refs["county"] = labeled_input("County", value=intake.get("county", ""), classes="lookup-summary-field")
                ui_refs["city"] = labeled_input("City", value=intake.get("city", ""), classes="lookup-summary-field")
                ui_refs["address"] = labeled_input("Address", value=intake.get("address", ""), classes="lookup-summary-field")
                ui_refs["owner"] = labeled_input("Owner", value=intake.get("owner", ""), classes="lookup-summary-field")
                ui_refs["land_use"] = labeled_input("Land Use", value=intake.get("land_use", ""), classes="lookup-summary-field")
                ui_refs["zoning"] = labeled_input("Zoning (full)", value=intake.get("zoning", ""), classes="lookup-summary-field")
                ui_refs["future_land_use"] = labeled_input("Future Land Use (full)", value=intake.get("future_land_use", ""), classes="lookup-summary-field")
                ui_refs["site_area_acres"] = labeled_input("Site Area (acres)", value=intake.get("site_area_acres", ""), classes="lookup-summary-field")
                ui_refs["site_area_sqft"] = labeled_input("Site Area (sf)", value=intake.get("site_area_sqft", ""), classes="lookup-summary-field")

                for key in ("county", "city", "address", "owner", "land_use", "zoning", "future_land_use", "site_area_acres", "site_area_sqft"):
                    ui_refs[key].on('change', lambda e, k=key: set_intake_field(k, e.value))

        with ui.column().classes("col-6"):
            with ui.card().classes("section-card w-full"):
                ui.label("Project (Tokens)").classes("section-title")
                labeled_input("Project Name", value=project.get("project_name", ""), classes="prop-address-field").on('change', lambda e: project.__setitem__("project_name", e.value))

                ui.label("Property Address").classes("section-title q-mt-sm")
                labeled_input("Name", value=project.get("property_name", ""), classes="prop-address-field").on('change', lambda e: project.__setitem__("property_name", e.value))
                ui_refs["property_address_line1"] = labeled_input("Address", value=project.get("property_address_line1", ""), classes="prop-address-field")
                ui_refs["property_address_line1"].on('change', lambda e: project.__setitem__("property_address_line1", e.value))
                labeled_input("Apt / Unit / Suite", value=project.get("property_address_line2", ""), classes="prop-address-field").on('change', lambda e: project.__setitem__("property_address_line2", e.value))
                ui_refs["property_address_city_state_zip"] = labeled_input("City, State, ZIP", value=project.get("property_address_city_state_zip", ""), classes="prop-address-field")
                ui_refs["property_address_city_state_zip"].on('change', lambda e: project.__setitem__("property_address_city_state_zip", e.value))
                if not project.get("proposal_date"):
                    project["proposal_date"] = datetime.date.today().strftime("%B %d, %Y")
                labeled_input("Proposal Date (optional)", value=project.get("proposal_date", ""), classes="prop-address-field").on('change', lambda e: project.__setitem__("proposal_date", e.value))

            with ui.card().classes("section-card q-mt-md w-full"):
                ui.label("Client / Entity Address").classes("section-title")
                labeled_input("Client Name", value=client.get("client_name", ""), classes="client-entity-field").on('change', lambda e: client.__setitem__("client_name", e.value))
                labeled_input("Client Contact Name", value=client.get("client_contact_name", ""), classes="client-entity-field").on('change', lambda e: client.__setitem__("client_contact_name", e.value))
                labeled_input("Client Legal Entity (Sunbiz)", value=client.get("entity_name", ""), classes="client-entity-field").on('change', lambda e: client.__setitem__("entity_name", e.value))
                labeled_input("Address", value=client.get("entity_address_line1", ""), classes="client-entity-field").on('change', lambda e: client.__setitem__("entity_address_line1", e.value))
                labeled_input("Apt / Unit / Suite", value=client.get("entity_address_line2", ""), classes="client-entity-field").on('change', lambda e: client.__setitem__("entity_address_line2", e.value))
                labeled_input("City, State, ZIP", value=client.get("entity_address_city_state_zip", ""), classes="client-entity-field").on('change', lambda e: client.__setitem__("entity_address_city_state_zip", e.value))


def render_tab2() -> None:
    proj = state["project"]
    intake = state["intake"]

    ui.label("Project Understanding").classes("text-h5 q-mb-md")
    with ui.card().classes("section-card w-full"):
        desc_input = labeled_textarea(
            "Short project description",
            value=proj.get("project_description_short", ""),
            placeholder="Example: Client plans to develop ...",
            textarea_props="rows=6",
            textarea_classes="w-full desc-textarea",
        )
        def update_short_description(value: str) -> None:
            proj["project_description_short"] = value
            refresh_project_understanding_if_auto()
            refresh_tab2_stub()

        desc_input.on('change', lambda e: update_short_description(e.value))
        desc_input.on('update:model-value', lambda e: update_short_description(e.value))

    ui.label("Project Assumptions (check all that apply)").classes("section-title q-mt-lg")
    city_name = expand_city_name(intake.get("city", "") or "")
    county_name = intake.get("county", "") or ""
    if city_name and "unincorporated" in city_name.lower():
        jurisdiction = f"{county_name} County".strip()
    else:
        jurisdiction = city_name or f"{county_name} County".strip()
    if not jurisdiction:
        jurisdiction = "jurisdiction"

    assumptions = [
        ("assump_one_phase", "The project will be designed, permitted, and constructed in one phase."),
        ("assump_waivers_addsvc", "If waivers are required, that will be considered an additional service."),
        ("assump_water_sewer_cosp", f"Water and Sewer will be served by {jurisdiction}. It is assumed existing infrastructure is adequate. Lift station not required; can be added if required."),
        ("assump_no_offsite", "Offsite roadway improvements or utility extensions not within the site area will be considered a separate scope."),
        ("assump_no_platting", "It is assumed that platting is not required; platting assistance can be provided as a separate scope."),
        ("assump_no_traffic", "It is assumed that no traffic analysis is required; if needed it can be provided as an additional service."),
        ("assump_geotech_by_client", "A geotechnical report with pavement recommendations, borings, and groundwater information will be provided by Client."),
        ("assump_no_wetlands", "No wetlands are present on the subject site."),
        ("assump_no_flood_comp", "No floodplain compensation is anticipated to be required."),
        ("assump_no_protected_species", "No protected species are anticipated to be present on the subject site."),
    ]
    checked = proj.setdefault("assumptions_checked", {})
    for aid, label in assumptions:
        ui.checkbox(label, value=bool(checked.get(aid, False))).on('change', lambda e, k=aid: checked.__setitem__(k, e.value))

    ui.label("Additional Project Assumptions (optional)").classes("section-title q-mt-lg")
    labeled_textarea(
        "Additional assumptions / clarifications",
        value=proj.get("assumptions_other", ""),
        placeholder="Enter any additional assumptions, exclusions, phasing notes, etc.",
        textarea_props="rows=3",
        textarea_classes="w-full wide-textarea",
    ).on('change', lambda e: proj.__setitem__("assumptions_other", e.value))

    ui.label("Project Understanding (auto-generated)").classes("section-title q-mt-lg")
    understanding_input = labeled_textarea(
        "Project Understanding",
        value=proj.get("project_understanding", ""),
        placeholder="Auto-generated text will appear here.",
        textarea_props="rows=4",
        textarea_classes="w-full wide-textarea",
    )
    ui_refs["project_understanding_input"] = understanding_input
    understanding_input.on('change', lambda e: proj.__setitem__("project_understanding", e.value))

    ui.separator().classes("q-my-md")
    ui.label("Preview (Project Understanding paragraph stub)").classes("section-title")
    preview_label = ui.label(build_tab2_preview_stub()).classes("text-body2")
    ui_refs["tab2_stub"] = preview_label

    refresh_project_understanding_if_auto()
    refresh_tab2_stub()


def render_tab3() -> None:
    ui.label("Scope of Services").classes("text-h5 q-mb-md")
    ui.label("Select the tasks to include and enter the fee for each task.").classes("muted q-mb-md")

    scope = state["scope"]
    selected_tasks = scope["selected_tasks"]
    task_310_cache = scope.setdefault("task_310_cache", {"services": {}, "total_hours": 180})
    task_text_overrides = scope.setdefault("task_text_overrides", {})
    task_120_text = scope.setdefault("task_120_text", DEFAULT_TASK_120_TEXT)
    task_130_paragraph = scope.setdefault("task_130_paragraph", DEFAULT_TASK_130_PARAGRAPH)
    task_130_items = scope.setdefault("task_130_items", list(DEFAULT_TASK_130_ITEMS))

    def default_task_text(task_num: str) -> str:
        return "\n".join(TASK_DESCRIPTIONS.get(task_num, [])).strip()

    def ensure_task_text(task_num: str) -> None:
        if task_num not in task_text_overrides:
            task_text_overrides[task_num] = default_task_text(task_num)

    def update_task_120_override(text_value: str) -> None:
        task_text_overrides["120"] = text_value
        refresh_summary_outputs()

    def update_task_130_override() -> None:
        items = [i for i in task_130_items if (i or "").strip()]
        lines = [task_130_paragraph.strip(), "", "The DD plans will include the following:"]
        lines.extend([f"- {item.strip()}" for item in items])
        task_text_overrides["130"] = "\n".join(lines).strip()
        refresh_summary_outputs()

    def sync_task_310_selected_from_cache() -> None:
        services = task_310_cache.get("services", {})
        selected_tasks["310"]["services"] = services
        selected_tasks["310"]["total_hours"] = task_310_cache.get("total_hours", 180)
        selected_tasks["310"]["services_total_cost"] = sum(int(s.get("cost", 0) or 0) for s in services.values())
        selected_tasks["310"]["hours"] = {
            "shop_drawing": services.get("shop_drawings", {}).get("hours", 0),
            "rfi": services.get("rfi", {}).get("hours", 0),
            "oac_meetings": services.get("oac", {}).get("hours", 0),
            "site_visits": services.get("site_visits", {}).get("hours", 0),
            "record_drawing": services.get("record_drawings", {}).get("hours", 0),
            "total": task_310_cache.get("total_hours", 0),
        }

    services_container: Optional[ui.column] = None
    task_120_section: Optional[ui.column] = None
    task_130_section: Optional[ui.column] = None

    def set_services_visible(flag: bool) -> None:
        if services_container is not None:
            services_container.visible = flag

    def ensure_task_selected(task_num: str, task_name: str, fee_value: int) -> None:
        selected_tasks[task_num] = {"name": task_name, "fee": fee_value}
        if task_num == "310":
            sync_task_310_selected_from_cache()
        refresh_all_outputs()

    def remove_task(task_num: str) -> None:
        selected_tasks.pop(task_num, None)
        refresh_all_outputs()

    with ui.card().classes("section-card"):
        with ui.column().classes("w-full"):
            for task_num in sorted(DEFAULT_FEES.keys(), key=int):
                task = DEFAULT_FEES[task_num]
                existing = selected_tasks.get(task_num)
                default_selected = task_num == "310"
                if default_selected and not existing:
                    ensure_task_selected(task_num, task["name"], int(task["amount"]))
                    existing = selected_tasks.get(task_num)

                with ui.row().classes("w-full items-center no-wrap task-row"):
                    check = ui.checkbox("", value=bool(existing) or default_selected).classes("task-check")
                    label_text = f"Task {task_num}: {task['name']}"
                    if task_num == "310":
                        ui.html(f"<div class='task-label'>{label_text} <em>(uncheck if not needed)</em></div>").classes("task-label")
                    else:
                        ui.label(label_text).classes("task-label")
                    existing_fee = existing.get("fee") if isinstance(existing, dict) else None
                    if isinstance(existing, dict):
                        parsed_existing = parse_number(existing_fee, None) if existing_fee not in (None, "") else None
                        if parsed_existing is None or parsed_existing == 0:
                            parsed_existing = int(task["amount"])
                        existing_fee = int(parsed_existing)
                        existing["fee"] = existing_fee
                    fee_input = ui.input(
                        "",
                        value=format_currency(existing_fee) if isinstance(existing_fee, (int, float)) and existing_fee is not None else "",
                        placeholder=format_currency(task["amount"]),
                    ).classes("task-fee")

                def on_check_change(e, tnum=task_num, tname=task["name"], finput=fee_input, box=check, default_amount=task["amount"]) -> None:
                    checked = e.value if hasattr(e, "value") else bool(getattr(box, "value", False))
                    if checked:
                        parsed_current = parse_number(finput.value, None)
                        final_fee = int(parsed_current) if parsed_current not in (None, 0) else int(default_amount)
                        ensure_task_selected(tnum, tname, final_fee)
                        finput.value = format_currency(final_fee)
                        finput.update()
                        finput.enable()
                        if tnum == "310":
                            set_services_visible(True)
                        if tnum == "120" and task_120_section is not None:
                            if "task_120_text" in ui_refs:
                                ui_refs["task_120_text"].value = task_120_text
                                ui_refs["task_120_text"].update()
                            update_task_120_override(task_120_text)
                            task_120_section.visible = True
                        if tnum == "130" and task_130_section is not None:
                            if "task_130_paragraph" in ui_refs:
                                ui_refs["task_130_paragraph"].value = task_130_paragraph
                                ui_refs["task_130_paragraph"].update()
                            if "task_130_items" in ui_refs:
                                for idx, field in enumerate(ui_refs["task_130_items"]):
                                    if idx < len(task_130_items):
                                        field.value = task_130_items[idx]
                                        field.update()
                            update_task_130_override()
                            task_130_section.visible = True
                    else:
                        remove_task(tnum)
                        if tnum == "310":
                            set_services_visible(False)
                        if tnum == "120" and task_120_section is not None:
                            task_120_section.visible = False
                        if tnum == "130" and task_130_section is not None:
                            task_130_section.visible = False

                def on_fee_change(e, tnum=task_num, tname=task["name"], finput=fee_input, default_amount=task["amount"]) -> None:
                    if tnum in selected_tasks:
                        cleaned = re.sub(r"[^\d.]", "", str(finput.value or "")).strip()
                        final_fee = int(float(cleaned)) if cleaned else int(default_amount)
                        selected_tasks[tnum]["fee"] = final_fee
                        finput.value = format_currency(final_fee)
                        finput.update()
                        refresh_all_outputs()

                check.on('change', on_check_change)
                check.on('update:model-value', on_check_change)
                fee_input.on('change', on_fee_change)

                if task_num == "310":
                    set_services_visible(bool(existing) or default_selected)

                if task_num == "120":
                    task_120_section = ui.column().classes("w-full q-mt-sm")
                    task_120_section.visible = bool(existing)
                    with task_120_section:
                        task_120_field = labeled_textarea(
                            "Schematic Design (SD) Text",
                            value=task_120_text,
                            placeholder="Enter the Schematic Design scope text.",
                            textarea_props="rows=8",
                            textarea_classes="w-full sd-textarea",
                        )
                        ui_refs["task_120_text"] = task_120_field
                        task_120_field.on('change', lambda e: (scope.__setitem__("task_120_text", e.value), update_task_120_override(e.value)))
                if task_num == "130":
                    task_130_section = ui.column().classes("w-full q-mt-sm")
                    task_130_section.visible = bool(existing)
                    with task_130_section:
                        ui.label("DD Plans Items (editable)").classes("section-title")
                        dd_item_fields: List[ui.input] = []
                        with ui.element("div").classes("dd-items-grid"):
                            for idx, item_text in enumerate(task_130_items):
                                item_field = ui.input("", value=item_text).classes("dd-item")
                                dd_item_fields.append(item_field)

                                def on_dd_item_change(e, i=idx) -> None:
                                    task_130_items[i] = e.value
                                    scope["task_130_items"] = task_130_items
                                    update_task_130_override()

                                item_field.on('change', on_dd_item_change)
                        ui_refs["task_130_items"] = dd_item_fields

    services_container = ui.column().classes("w-full")
    services_container.visible = False
    ui_refs["services_container"] = services_container
    set_services_visible(bool(selected_tasks.get("310")))

    with services_container:
        ui.separator().classes("q-my-md")
        with ui.card().classes("section-card q-mt-md"):
            ui.label("Construction Phase Services:").classes("section-title")
            ui.label("Select services, enter hours/count, rate, and cost").classes("muted")

            default_included = {"shop_drawings", "rfi", "oac", "site_visits", "asbuilt", "fdep", "compliance", "wmd"}

            service_data = task_310_cache.setdefault("services", {})

            def update_task_310_hours() -> None:
                hours = {
                    "shop_drawing": service_data.get("shop_drawings", {}).get("hours", 0),
                    "rfi": service_data.get("rfi", {}).get("hours", 0),
                    "oac_meetings": service_data.get("oac", {}).get("hours", 0),
                    "site_visits": service_data.get("site_visits", {}).get("hours", 0),
                    "record_drawing": service_data.get("record_drawings", {}).get("hours", 0),
                    "total": task_310_cache.get("total_hours", 0),
                }
                if "310" in selected_tasks:
                    selected_tasks["310"]["hours"] = hours

            def update_task_310_totals() -> None:
                if "310" in selected_tasks:
                    sync_task_310_selected_from_cache()
                update_task_310_hours()
                refresh_all_outputs()

            cps_rows: List[Dict[str, Any]] = []

            def render_cps_header() -> None:
                with ui.row().classes("w-full items-center no-wrap cps-row"):
                    ui.label("Select").classes("text-weight-bold cps-check")
                    ui.label("Service").classes("text-weight-bold cps-service")
                    ui.label("Hrs/Count").classes("text-weight-bold cps-hours")
                    ui.label("$/hr").classes("text-weight-bold cps-rate")
                    ui.label("Cost").classes("text-weight-bold cps-cost")

            def build_cps_row(svc_key: str, svc_name: str, default_hours: int, default_rate: int) -> None:
                existing = service_data.get(svc_key, {})
                included = existing.get("included")
                if included is None:
                    included = svc_key in default_included
                hours_val = existing.get("hours")
                if hours_val is None:
                    hours_val = default_hours if default_hours else 0
                rate_val = existing.get("rate")
                if rate_val is None:
                    rate_val = default_rate if default_rate else 0

                cost_val = (hours_val or 0) * (rate_val or 0) if included else 0
                service_data[svc_key] = {
                    "included": bool(included),
                    "name": svc_name,
                    "hours": hours_val,
                    "rate": rate_val,
                    "cost": int(cost_val) if cost_val else 0,
                }

                with ui.row().classes("w-full items-center no-wrap cps-row"):
                    include_box = ui.checkbox("", value=bool(included)).classes("cps-check")
                    name_input = ui.input("", value=svc_name).classes("cps-service")
                    hours_input = ui.number("", value=int(hours_val) if hours_val is not None else 0, min=0, step=1).classes("cps-hours")
                    rate_input = ui.input(
                        "",
                        value=format_currency(rate_val if rate_val is not None else 0.0),
                        placeholder=format_currency(rate_val if rate_val is not None else 0.0),
                    ).classes("cps-rate")
                    cost_input = ui.input("", value=f"{format_currency(cost_val)}").props("disable").classes("cps-cost")

                def recalc_service(skey=svc_key, cost_field=cost_input) -> None:
                    svc = service_data.get(skey, {})
                    included_now = bool(svc.get("included"))
                    hours_now = parse_number(svc.get("hours", 0) or 0)
                    rate_now = parse_number(svc.get("rate", 0) or 0)
                    cost_now = hours_now * rate_now if included_now else 0
                    svc["cost"] = int(cost_now) if cost_now else 0
                    cost_field.value = format_currency(cost_now)
                    cost_field.update()
                    update_task_310_totals()

                def on_cps_include_change(e, skey=svc_key, box=include_box) -> None:
                    checked = e.value if hasattr(e, "value") else bool(getattr(box, "value", False))
                    service_data[skey].__setitem__("included", checked)
                    recalc_service(skey)

                include_box.on('change', on_cps_include_change)
                include_box.on('update:model-value', on_cps_include_change)
                name_input.on('change', lambda e, skey=svc_key: service_data[skey].__setitem__("name", e.value))

                def on_hours_change(e, skey=svc_key) -> None:
                    service_data[skey]["hours"] = parse_number(e.value)
                    recalc_service(skey)

                def on_rate_change(e, skey=svc_key, rate_field=rate_input) -> None:
                    service_data[skey]["rate"] = parse_number(e.value)
                    rate_field.value = format_currency(service_data[skey]["rate"])
                    rate_field.update()
                    recalc_service(skey)

                hours_input.on('input', on_hours_change)
                hours_input.on('change', on_hours_change)
                hours_input.on('update:model-value', on_hours_change)
                rate_input.on('input', on_rate_change)
                rate_input.on('change', on_rate_change)
                rate_input.on('update:model-value', on_rate_change)

                cps_rows.append(
                    {
                        "key": svc_key,
                        "include": include_box,
                        "hours": hours_input,
                        "rate": rate_input,
                        "cost": cost_input,
                    }
                )

            left_keys = {"shop_drawings", "rfi", "oac", "site_visits", "asbuilt"}
            left_services = [svc for svc in TASK_310_SERVICES if svc[0] in left_keys]
            right_services = [svc for svc in TASK_310_SERVICES if svc[0] not in left_keys]

            with ui.element("div").classes("cps-grid"):
                with ui.column().classes("cps-col"):
                    render_cps_header()
                    for svc_key, svc_name, default_hours, default_rate, _ in left_services:
                        build_cps_row(svc_key, svc_name, default_hours, default_rate)
                with ui.column().classes("cps-col"):
                    render_cps_header()
                    for svc_key, svc_name, default_hours, default_rate, _ in right_services:
                        build_cps_row(svc_key, svc_name, default_hours, default_rate)

            ui.separator().classes("q-my-md")
            with ui.row().classes("w-full items-end gap-6"):
                total_hours_input = labeled_input(
                    "Total Task 310 Hours",
                    value=str(task_310_cache.get("total_hours", 180)),
                    placeholder="180",
                    classes="w-40",
                )
                ui_refs["task_310_subtotal"] = labeled_input(
                    "Task 310 Subtotal",
                    value=format_currency(selected_tasks.get("310", {}).get("services_total_cost", 0)),
                    classes="w-40",
                    input_props="disable",
                )

            def on_total_hours_change(e) -> None:
                cleaned = re.sub(r"[^\d.]", "", str(e.value or "")).strip()
                total_hrs = int(float(cleaned)) if cleaned else 0
                task_310_cache["total_hours"] = total_hrs
                if "310" in selected_tasks:
                    selected_tasks["310"]["total_hours"] = total_hrs
                update_task_310_totals()

            total_hours_input.on('change', on_total_hours_change)
            update_task_310_totals()

            def recalc_all_cps() -> None:
                changed = False
                subtotal = 0
                for row in cps_rows:
                    skey = row["key"]
                    included_now = bool(row["include"].value)
                    hours_now = parse_number(row["hours"].value)
                    rate_now = parse_number(row["rate"].value)
                    svc = service_data.get(skey, {})
                    if svc.get("included") != included_now:
                        svc["included"] = included_now
                        changed = True
                    if parse_number(svc.get("hours", 0)) != hours_now:
                        svc["hours"] = hours_now
                        changed = True
                    if parse_number(svc.get("rate", 0)) != rate_now:
                        svc["rate"] = rate_now
                        changed = True
                    cost_now = hours_now * rate_now if included_now else 0
                    cost_val = int(cost_now) if cost_now else 0
                    if int(svc.get("cost", 0) or 0) != cost_val:
                        svc["cost"] = cost_val
                        row["cost"].value = format_currency(cost_now)
                        row["cost"].update()
                        changed = True
                    subtotal += int(cost_val or 0) if included_now else 0
                if changed:
                    update_task_310_totals()
                if "task_310_subtotal" in ui_refs:
                    ui_refs["task_310_subtotal"].value = format_currency(subtotal)
                    ui_refs["task_310_subtotal"].update()

            ui.timer(0.25, recalc_all_cps)


def render_tab4() -> None:
    intake = state["intake"]
    permits = state["permits"]

    ui.label("Permitting Requirements").classes("text-h5 q-mb-md")
    ui.label("Select the permits/approvals required for this project (applies to Task 150 - Civil Permitting):").classes("muted q-mb-md")

    permit_config = PERMIT_MAPPING.get(intake.get("county", ""), {})
    default_permits = set(permit_config.get("default_permits", []))
    ahj_name = permit_config.get("ahj_name", "Authority Having Jurisdiction")
    wmd_name = permit_config.get("wmd_short", "Water Management District")

    permit_flags = permits.setdefault("permit_flags", {})

    def permit_checkbox(label: str, key: str, default_on: bool) -> None:
        current = permit_flags.get(key, default_on)
        box = ui.checkbox(label, value=current)
        box.on('change', lambda e, k=key: (permit_flags.__setitem__(k, e.value), refresh_all_outputs()))

    with ui.card().classes("section-card"):
        with ui.row().classes("w-full items-start no-wrap gap-6"):
            with ui.column().classes("col-4"):
                ui.label("Local / Utilities").classes("section-title")
                permit_checkbox(ahj_name, "permit_ahj", "ahj" in default_permits)
                permit_checkbox("Sewer Provider", "permit_sewer", "sewer" in default_permits)
                permit_checkbox("Water Provider", "permit_water", "water" in default_permits)
                permit_checkbox("Site Plan / Development Review", "permit_site_plan_review", False)
                permit_checkbox("Site Engineering, Grading & Drainage", "permit_site_eng_grading", False)
                permit_checkbox("Right-of-Way Utilization Permit", "permit_row_utilization", False)
                permit_checkbox("Zoning Clearance", "permit_zoning_clearance", False)

            with ui.column().classes("col-4"):
                ui.label("State / Regional").classes("section-title")
                permit_checkbox(f"{wmd_name} ERP", "permit_wmd_erp", "wmd_erp" in default_permits)
                permit_checkbox("FDEP Potable Water/Wastewater", "permit_fdep", False)
                permit_checkbox("Floodplain / Construction in Flood Zone", "permit_floodplain", False)
                permit_checkbox("Utilities Connection Request", "permit_utilities_conn", False)
                permit_checkbox("Reclaimed Water Connection + Inspection", "permit_reclaimed_water", False)

            with ui.column().classes("col-4"):
                ui.label("FDOT").classes("section-title")
                permit_checkbox("FDOT Driveway Connection", "permit_fdot_driveway", False)
                permit_checkbox("FDOT Utility Connection", "permit_fdot_utility", False)
                permit_checkbox("FDOT Drainage Connection", "permit_fdot_drainage", False)
                permit_checkbox("FDOT General Use Permit", "permit_fdot_general_use", False)
                permit_checkbox("FDOT Construction Agreement", "permit_fdot_construction", False)
                permit_checkbox("FEMA", "permit_fema", False)

    ui.separator().classes("q-my-md")
    ui.label("Additional Services").classes("text-h6 q-mb-sm")
    ui.label("Check the services you ARE providing in this proposal and enter the fee. Unchecked services will be listed as 'Additional Services' (not included).").classes("muted")
    ui.label("Tip: Check services you ARE including and enter fees. Unchecked items appear in 'Additional Services (Not Included)' section.").classes("muted")

    addl_state = permits.setdefault("addl_state", {})

    def rebuild_additional_services() -> None:
        included = []
        excluded = []
        included_with_fees: Dict[str, int] = {}
        for _, label, default_checked, default_fee in ADDITIONAL_SERVICES_LIST:
            svc_state = addl_state.get(label, {"included": default_checked, "fee": default_fee})
            if svc_state.get("included"):
                included.append(label)
                included_with_fees[label] = int(svc_state.get("fee", default_fee) or default_fee)
            else:
                excluded.append(label)

        permits["included_additional_services"] = included
        permits["included_additional_services_with_fees"] = included_with_fees
        permits["excluded_additional_services"] = excluded

        addl_total = sum(included_with_fees.values()) if included_with_fees else 0
        if "addl_total" in ui_refs:
            ui_refs["addl_total"].value = format_currency(addl_total)
        refresh_all_outputs()

    with ui.card().classes("section-card"):
        with ui.element("div").classes("addl-grid"):
            for item in ADDITIONAL_SERVICES_LIST:
                key, label, default_checked, default_fee = item
                svc_state = addl_state.setdefault(label, {"included": default_checked, "fee": default_fee})
                if svc_state.get("included") and not svc_state.get("fee"):
                    svc_state["fee"] = default_fee
                with ui.element("div").classes("addl-row"):
                    include_box = ui.checkbox(label, value=bool(svc_state.get("included", False))).classes("addl-checkbox")
                    fee_input = ui.input(
                        "",
                        value=format_currency(svc_state.get("fee", default_fee)) if svc_state.get("included") else "",
                        placeholder=format_currency(default_fee),
                    ).classes("addl-fee")

                    def on_include_change(e, s=svc_state, default_fee=default_fee, fee_field=fee_input, box=include_box) -> None:
                        checked = e.value if hasattr(e, "value") else bool(getattr(box, "value", False))
                        s["included"] = checked
                        if s["included"]:
                            parsed_current = parse_number(fee_field.value, None)
                            s["fee"] = int(parsed_current) if parsed_current not in (None, 0) else int(default_fee)
                            fee_field.value = format_currency(s["fee"])
                        else:
                            fee_field.value = ""
                        fee_field.update()
                        rebuild_additional_services()

                    def on_fee_change(e, s=svc_state, default_fee=default_fee, fee_field=fee_input) -> None:
                        cleaned = re.sub(r"[^\d.]", "", str(e.value or "")).strip()
                        s["fee"] = int(float(cleaned)) if cleaned else default_fee
                        fee_field.value = format_currency(s["fee"])
                        fee_field.update()
                        rebuild_additional_services()

                    include_box.on('change', on_include_change)
                    include_box.on('update:model-value', on_include_change)
                    fee_input.on('change', on_fee_change)

    ui.separator().classes("q-my-md")
    with ui.card().classes("section-card"):
        addl_total_value = sum(permits.get("included_additional_services_with_fees", {}).values()) if permits.get("included_additional_services_with_fees") else 0
        ui_refs["addl_total"] = labeled_input(
            "Additional Services Total",
            value=format_currency(addl_total_value),
            classes="w-40",
            input_props="disable",
        )

    ui.separator().classes("q-my-md")
    with ui.card().classes("section-card"):
        ui.label("Selected Tasks Summary").classes("section-title")
        summary_box = ui.markdown(build_tab4_summary_markdown()).classes("q-mt-sm")
        ui_refs["tab4_summary"] = summary_box
    rebuild_additional_services()


def render_tab5() -> None:
    invoice = state["invoice"]

    ui.label("Invoice & Billing Information").classes("text-h5 q-mb-md")
    with ui.card().classes("section-card"):
        with ui.element("div").classes("w-full invoice-grid"):
            labeled_input(
                "Invoice Email Address",
                value=invoice.get("invoice_email", ""),
                placeholder="e.g., accounting@company.com",
            ).on('change', lambda e: (invoice.__setitem__("invoice_email", e.value), refresh_summary_outputs()))
            labeled_input(
                "Kimley-Horn Signer Name",
                value=invoice.get("kh_signer_name", ""),
                placeholder="e.g., John Smith, PE",
            ).on('change', lambda e: (invoice.__setitem__("kh_signer_name", e.value), refresh_summary_outputs()))
            labeled_input(
                "CC Email (optional)",
                value=invoice.get("invoice_cc_email", ""),
                placeholder="e.g., manager@company.com",
            ).on('change', lambda e: (invoice.__setitem__("invoice_cc_email", e.value), refresh_summary_outputs()))
            labeled_input(
                "Kimley-Horn Signer Title",
                value=invoice.get("kh_signer_title", ""),
                placeholder="e.g., Senior Project Manager",
            ).on('change', lambda e: (invoice.__setitem__("kh_signer_title", e.value), refresh_summary_outputs()))
            ui.checkbox("Require Retainer", value=bool(invoice.get("use_retainer", False))).on(
                'change', lambda e: (invoice.__setitem__("use_retainer", e.value), refresh_all_outputs())
            )
            labeled_input(
                "Retainer Amount ($)",
                value=format_currency(invoice.get("retainer_amount")) if invoice.get("retainer_amount") is not None else "",
                placeholder=format_currency(0),
            ).on('change', lambda e, field=None: (
                invoice.__setitem__("retainer_amount", int(float(re.sub(r"[^\\d.]", "", str(e.value or "")) or 0))),
                setattr(e.sender, "value", format_currency(invoice.get("retainer_amount", 0))),
                e.sender.update(),
                refresh_all_outputs()
            ))

    ui.separator().classes("q-my-md")
    with ui.card().classes("section-card"):
        ui.label("Preview Output (test)").classes("section-title")
        preview_box = ui.markdown(build_tab5_preview_markdown()).classes("q-mt-sm")
        ui_refs["tab5_preview"] = preview_box

    with ui.row().classes("q-mt-md"):
        ui.button(
            "Generate Word Doc",
            on_click=lambda: ui.download(generate_word_doc()),
            color="primary",
        )


# ---------------------------------------------------------------------
# Main layout
# ---------------------------------------------------------------------
ui.label("Development Services Proposal Generator").classes("text-h4 q-mb-sm")
with ui.row().classes("w-full items-end justify-between q-mb-md"):
    with ui.column().classes("col"):
        with ui.tabs().classes("tabs-left") as tabs:
            tab1 = ui.tab("Project Info")
            tab2 = ui.tab("Project Understanding")
            tab3 = ui.tab("Scope of Services")
            tab4 = ui.tab("Permitting & Summary")
            tab5 = ui.tab("Invoice & Billing")
    ui_refs["total_badge"] = ui.label(f"Total Proposal Cost: {format_currency(compute_total_proposal_cost())}").classes("total-badge")

with ui.tab_panels(tabs, value=tab1).classes("w-full"):
    with ui.tab_panel(tab1):
        with ui.card().classes("w-full tab-card"):
            render_tab1()
    with ui.tab_panel(tab2):
        with ui.card().classes("w-full tab-card"):
            render_tab2()
    with ui.tab_panel(tab3):
        with ui.card().classes("w-full tab-card"):
            render_tab3()
    with ui.tab_panel(tab4):
        with ui.card().classes("w-full tab-card"):
            render_tab4()
    with ui.tab_panel(tab5):
        with ui.card().classes("w-full tab-card"):
            render_tab5()


ui.run(
    title="Proposal App",
    host="0.0.0.0",
    port=int(os.environ.get("PORT", "8080")),
    reload=False,
    show=False,
)
