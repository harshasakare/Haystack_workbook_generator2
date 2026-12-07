"""
config.py — Application-wide constants and configuration defaults.

All colours, column name aliases, sheet names, and tunable limits live here
so that processors and the UI stay free of magic strings and numbers.
"""
from pathlib import Path
from typing import List


# ─── Application directories ─────────────────────────────────────────────────
APP_DATA_DIR: Path = Path.home() / ".haystack_validator"
LOG_DIR: Path = APP_DATA_DIR / "logs"

# ─── Output ──────────────────────────────────────────────────────────────────
OUTPUT_SUFFIX: str = "_CORRECTED.xlsx"


# ─── Excel colour fills (6-char ARGB hex, no leading '#') ─────────────────────
class Colors:
    """Centralised colour palette for Excel highlighting."""
    DUPLICATE_ROW:     str = "FFFF00"   # Yellow   – duplicate points
    CORRECTED_CELL:    str = "90EE90"   # Lt-green – fullTagSet corrected
    RESCUED_ROW:       str = "00CC44"   # Green    – rescued point / equip
    NOT_RESCUED_ROW:   str = "FF6B6B"   # Red      – could not rescue
    HEADER_BG:         str = "4472C4"   # Blue     – header background
    HEADER_FG:         str = "FFFFFF"   # White    – header font colour
    BRACKET_HIGHLIGHT: str = "FFD700"   # Gold     – bracket terms in equip tags
    SUMMARY_HEADER:    str = "2F5496"   # Dark-blue – summary sheet header
    ROW_ALT_LIGHT:     str = "EBF0FA"   # Very-light-blue – alternate summary rows
    DELETABLE_ROW:     str = "FFA500"   # Orange   – rescuedPoints candidate for deletion


# ─── Haystack workbook sheet names ───────────────────────────────────────────
class SheetNames:
    POINT_LIST:          str = "PointList"
    UNMAPPED_POINT_LIST: str = "unmappedPointList"
    EQUIP_LIST:          str = "EquipList"
    RESCUED_POINTS:      str = "rescuedPoints"
    RESCUED_EQUIP:       str = "rescuedEquip"
    DISCOVERY_POINTS:    str = "discoveryPoints"
    PROCESSING_SUMMARY:  str = "ProcessingSummary"


# ─── flat_Name_Convention.xlsx ────────────────────────────────────────────────
class FlatNameConvention:
    SHEET_NAME:    str       = "flat_Name_Convention"
    EQUIP_SHEET:   str       = "Equipment Master"
    SEARCH_COLS:   List[str] = ["bbPointName", "primaryKey"]
    # 0-based column indices H–O  (columns 8-15 in 1-based Excel notation)
    TAG_COPY_COLS: List[int] = [7, 8, 9, 10, 11, 12, 13, 14]
    EQUIP_TAGS_COL: str      = "Haystack Essential Equipment Level Tags"
    # Holds mutually-exclusive tag CHOICE groups, e.g.
    # "[singleDuct, dualDuct],[hotWaterReheat, elecReheat, steamHeat, coolOnly, standardMixing]"
    EQUIP_INFORMATIVE_TAGS_COL: str = "Haystack Informative Equipment Level Tags"
    # Column holding the canonical short equipment-type code (e.g. 'AHU', 'VAV')
    # in the Equipment Master sheet — tried in order.
    EQUIP_TYPE_ALTS: List[str] = [
        "BB Equip Abbreviation", "BB_Equip_Abbreviation", "BBEquipAbbreviation",
        "equipType", "type", "Type", "Equipment Type", "equip_type",
    ]


# ─── Chilled Water and Condenser Water Plant Equipment Relationships and
#     Haystack Tags.xlsx — OPTIONAL reference, only consulted when a Chiller
#     Plant Manager is detected among the project's equipment ─────────────────
class ChillerPlantReference:
    SHEET_NAME:   str = "Sheet1"
    GENERAL_NAME_COL: str = "General Equipment Name"   # e.g. 'Chiller', 'Cooling Tower'
    BB_SYSTEM_COL:    str = "BB System Name"            # e.g. 'CHILLER_X' ('_X' = sequence placeholder)
    EQUIP_TYPE_COL:   str = "Equipment Type"            # e.g. 'Waterside Equipment'
    RELATIONSHIPS_COL:        str = "Relationships"              # e.g. "1) Child of Chilled Water Plant"
    RELATIONSHIP_TAGS_COL:    str = "Relationship Haystack Tags"  # e.g. "1) chilledWaterPlantRef"
    GENERAL_TAGS_COL:         str = "General Haystack Equipment Level Tags"
    INFORMATIVE_TAGS_COL:    str = "Additional Haystack Informative Equipment Level Tags"
    # Substrings that, if found in any equipment name/type in the project,
    # indicate this reference file should be consulted at all.
    PLANT_MANAGER_SIGNALS: List[str] = ["chiller plant manager", "plant manager"]


# ─── master_dictionary_trane_v2.xlsx ─────────────────────────────────────────
class MasterDictionary:
    MAPPED_NAME_COL: str = "mapped_name"
    TIS_NAME_COL:    str = "tisDisplayName"
    # fallback column names tried in order
    TIS_ALTS:    List[str] = ["tisDisplayName", "TIS Name", "tis_name", "tisName"]
    MAPPED_ALTS: List[str] = ["mapped_name", "mappedName", "mapped name", "MappedName"]


# ─── PointList column name aliases ───────────────────────────────────────────
class PointListCols:
    DIS:          str       = "dis"
    FULL_TAG_SET: str       = "fullTagSet"
    EQUIP_NAME:   str       = "equipName"
    POINT_DIS:    str       = "pointDisName"
    OBJECT_TYPE:  str       = "objectType"
    UNIT:         str       = "unit"
    PREFIX:       str       = "prefix"
    VALIDATION_NOTES: str   = "ValidationNotes"
    CUR_VAL:      str       = "curVal"
    OVERRIDDEN:   str       = "overridden"
    ALREADY_MAPPED: str     = "already_mapped"

    DIS_ALTS:   List[str] = ["dis", "Dis", "DIS", "displayName", "name", "pointName"]
    EQUIP_ALTS: List[str] = ["equipName", "EquipName", "equip", "equipment",
                              "Equip Name", "equip_name"]
    POINT_DIS_ALTS: List[str] = ["pointDisName", "pointName", "point_name",
                                  "PointName", "dis", "name"]
    # Case variants for fullTagSet — handles different workbook capitalisation styles
    FULL_TAG_SET_ALTS: List[str] = [
        "fullTagSet", "fullTagset", "FullTagSet", "FullTagset",
        "fulltagset", "full_tag_set", "FullTagSET",
    ]
    ADDRESS_TYPE_ALTS: List[str] = [
        "addressType", "AddressType", "address_type", "Address Type",
    ]
    KIND_ALTS: List[str] = ["kind", "Kind"]
    CUR_VAL_ALTS: List[str] = ["curVal", "curval", "CurVal", "CURVAL", "cur_val", "cur_Val"]
    OVERRIDDEN_ALTS: List[str] = ["overridden", "overriden", "Overridden", "OVERRIDDEN"]
    ALREADY_MAPPED_ALTS: List[str] = ["already_mapped", "alreadyMapped", "AlreadyMapped", "ALREADY_MAPPED", "alreadymapped"]


# ─── unmappedPointList column name aliases ────────────────────────────────────
class UnmappedCols:
    POINT_ID:    str       = "point_identifiers"   # actual column in sheet
    TIS_DISPLAY: str       = "tisDisplayName"
    OBJECT_TYPE: str       = "objectType"
    UNIT:        str       = "unit"
    EQUIP_NAME:  str       = "equipName"
    # All plausible column names for the TIS / display name.
    # 'point_identifiers' is listed here because in the unmappedPointsList the
    # value stored in that column IS the tisDisplayName (e.g. 'Config: Unit Type Trane').
    TIS_ALTS:    List[str] = [
        "point_identifiers", "point_identifier",
        "tisDisplayName", "TIS Name", "tis_display", "displayName",
        "dis", "name", "Name", "pointName", "PointName", "Point Name",
        "point_name", "description", "Description", "label", "Label",
        "tis_name", "TISDisplayName", "tis display name",
    ]
    # All plausible column names for the point identifier.
    ID_ALTS:     List[str] = [
        "point_identifiers", "point_identifier", "pointIdentifier",
        "id", "pointId", "ID", "Point ID", "point_id", "PointID",
        "identifier", "Identifier", "ref", "Ref", "pointRef",
    ]
    # All columns in unmappedPointsList that can hold a search value for
    # Discovery CSV lookup.  Tried in this order per row — first match wins.
    MULTI_TIS_ALTS: List[str] = [
        "tisDisplayName", "tisDisplayName_1", "tisDisplayName_2", "tisDisplayName_3",
        "targetKey", "primary_key", "primaryKey",
        "point_identifiers", "point_identifier",
        "sourceDisplayName", "bbaiPointName", "sourceKey",
        "dis", "name", "pointName", "point_name", "displayName",
    ]
    # When present and non-blank, the row's equipment is ALREADY a known
    # EquipList entry (matched by EquipList's own 'id' column) — even if
    # none of that equipment's points made it into PointList — so it must
    # never be re-added to rescuedEquip as "missing".
    MAPPED_EQUIP_ID_ALTS: List[str] = [
        "mapped_equipment_id", "mappedEquipmentId", "mapped_equip_id",
        "MappedEquipmentId", "Mapped Equipment Id",
    ]
    # Equipment identifier columns in unmappedPointsList
    EQUIP_IDENTIFIERS_ALTS: List[str] = [
        "equipment_identifiers", "equipmentIdentifiers", "equipment_identifier",
        "equipmentIdentifier", "equipment_id", "equipmentId", "controllerId",
        "controller_id", "ControllerId",
    ]
    EQUIP_NAME_ALTS: List[str] = [
        "equipment_name", "equipmentName", "equip_name", "equipName",
        "equipment", "equip", "EquipmentName", "Equipment Name",
    ]


# ─── EquipList column name aliases ───────────────────────────────────────────
class EquipListCols:
    EQUIP_NAME: str       = "equipName"
    DIS:        str       = "dis"
    REVIEW_NOTES: str     = "ReviewNotes"
    EQUIP_ALTS: List[str] = ["equipName", "EquipName", "equip", "equipment",
                              "name", "Equip Name", "dis", "Dis", "DIS"]


# ─── Discovery CSV column name aliases ───────────────────────────────────────
class DiscoveryCols:
    # Verified against 1785313658.csv
    EQUIP_NAME:  str = "equipmentName"      # actual col in Discovery CSV
    EQUIP_TYPE:  str = "equipmentType"      # e.g. VAV-BOX
    POINT_NAME:  str = "tisDisplayName"     # point display name
    OBJECT_TYPE: str = "targetDataGroup"    # Analog / Multistate
    UNIT:        str = "targetMeasureUnit"  # fahrenheit / percent / etc.
    PREFIX:      str = "prefix"             # not present; kept for compat
    TIS_DISPLAY: str = "tisDisplayName"
    SOURCE_KEY:  str = "sourceKey"          # e.g. SpaceTempSetpointActive
    TARGET_KEY:  str = "targetKey"          # e.g. SpaceTemperatureSetpointActive
    MIN_VALUE:   str = "minValue"
    MAX_VALUE:   str = "maxValue"
    PROPERTY_TYPE: str = "propertyType"
    BBAI_NAME:   str = "bbaiPointName"      # BBAI point name
    SOURCE_URI:  str = "sourceUri"          # /equipment/scc/vav/17
    EQUIP_ID:    str = "equipmentId"
    POSSIBLE_STATE: str = "possibleState"   # JSON-ish enum/bool value list

    # Alternatives tried in order when resolving column names at runtime
    EQUIP_ALTS: List[str] = [
        "equipmentName", "equipName", "EquipName", "Equipment Name",
        "equipment", "equip", "Equip", "EQUIP", "EquipmentName",
        "equip_name", "Equip Name", "equipment_name", "Asset Name", "assetName",
    ]
    POINT_ALTS: List[str] = [
        "tisDisplayName", "metadata_tisDisplayName", "sourceDisplayName",
        "bbaiPointName", "pointName", "PointName", "Point Name",
        "dis", "name", "sourceKey",
    ]
    TIS_ALTS: List[str] = [
        "tisDisplayName", "metadata_tisDisplayName", "sourceDisplayName",
        "TIS Name", "tis_name", "pointName", "dis",
    ]


# ─── Unit abbreviation reference (mirrors the vendor mapping service's
# UNIT_TO_ABBR table) — used to convert Discovery CSV's full-word
# targetMeasureUnit (e.g. 'fahrenheit') into PointList's abbreviated 'unit'
# column format (e.g. 'F') for rescued points. ─────────────────────────────
class UnitAbbreviations:
    MAP: dict = {
        "fahrenheit": "F",
        "deltadegreesfahrenheit": "F",
        "britishthermalunit": "BTU",
        "btusperpound": "BTULB",
        "cubicfeetperminute": "CFM",
        "poundsforcepersquareinch": "PSI",
        "partspermillion": "PPM",
        "degreescelsius": "C",
        "percent": "P",
        "percentrelativehumidity": "PRH",
        "voltage": "V",
        "inchesofwater": "INH2O",
        "nan": "N",
        "nounit": "N",
        "literspersecond": "LPS",
        "pascal": "PA",
        "kilopascal": "KPA",
        "ampere": "A",
        "unknown": "N",
        "kilowatts": "KW",
        "kilowatt": "KW",
        "kilowatthour": "KWH",
        "revolutionsperminute": "RPM",
        "hertz": "HZ",
        "kilobtusperhour": "KBTUPH",
        "tonrefrigeration": "TR",
        "volt": "V",
        "kilovoltamperereactive": "KVAR",
        "degreeangle": "DEG",
        "gallonsperminute": "GPM",
        "tonhour": "TREFH",
    }


# ─── fullTagset tag-name rules (applied to every fullTagset cell before save) ─
# The Haystack QA tool looks every tag name up in its tag dictionary
# case-sensitively and aborts with "Tag named 'X' not found!" on the first
# unknown name. These rules repair the name errors seen in real workbooks.
# Keys are matched case-insensitively.
class HaystackTagRules:
    # Misspelled tag name -> correct tag name.
    MISSPELLINGS: dict = {
        "setpooint": "setpoint",
    }
    # Tag names whose exact camelCase must be restored if a source wrote them
    # in another case (e.g. 'SiteRef', 'minval'). Haystack tag names always
    # start with a lowercase letter, so a leading capital is lowered even for
    # names not listed here.
    CANONICAL_NAMES: List[str] = [
        "siteRef", "equipRef", "spaceRef", "ahuRef", "hotCoilRef", "coolCoilRef",
        "chilledCoilRef", "hotLoopRef", "chilledLoopRef", "hotWaterPlantRef",
        "chilledWaterPlantRef", "condenserWaterPlantRef", "steamPlantRef",
        "plantPrimaryLoopRef", "elecMeterRef", "waterMeterRef", "submeterOf",
        "minVal", "maxVal", "hisMode", "enumConversion", "pointTag", "systemTag",
        "zoneType", "aiType", "feedbackRead", "feedbackControl", "readOnly",
        "controlBBAI", "dxCool", "directZone", "vavZone", "singleDuct", "dualDuct",
        "variableVolume", "constantVolume", "noHumidifier", "hotWaterHeat",
        "hotWaterReheat", "elecHeat", "elecReheat", "gasHeat", "steamHeat",
        "coolOnly", "noCool", "noHeat", "unknownCooling", "unknownHeating",
        "unknownBalancingMethod", "standardMixing", "hotWaterPlant",
        "chilledWaterPlant", "condenserWaterPlant", "plantPrimaryLoop",
    ]
    # Ref tags carried in their own column on every sheet; a copy inside
    # fullTagset is redundant and, without a value, not valid Haystack.
    COLUMN_BACKED_REFS: List[str] = ["siteRef"]
    # Note column names tried (in order) for documenting a tag-name fix.
    NOTE_COLS: List[str] = ["ValidationNotes", "ReviewNotes"]


# ─── Column width limits ─────────────────────────────────────────────────────
class Limits:
    AUTO_COL_MIN:   int = 8
    AUTO_COL_MAX:   int = 55
    MAX_PREVIEW:    int = 500
