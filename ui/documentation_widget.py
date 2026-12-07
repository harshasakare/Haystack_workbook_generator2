"""
documentation_widget.py — Comprehensive, interactive in-app documentation
and user guide for the Haystack Workbook Validator.
"""
from __future__ import annotations

from typing import Optional

from PySide6.QtCore import Qt
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QPushButton,
    QScrollArea,
    QSplitter,
    QTextBrowser,
    QTreeWidget,
    QTreeWidgetItem,
    QVBoxLayout,
    QWidget,
)


DOC_SECTIONS = {
    "overview": {
        "title": "🚀 Overview & Purpose",
        "html": """
        <h2>Haystack Workbook Validator</h2>
        <p>
            The <b>Haystack Workbook Validator</b> is an automated validation, tag-enrichment,
            and discrepancy-resolution utility designed to standardize HVAC automation workbooks
            in accordance with <b>Project Haystack 3 / 4</b> conventions.
        </p>
        <p>
            Building Management Systems (BMS) and Discovery exports frequently contain missing tags,
            non-standard point naming, untracked equipment, and unmapped point lists. This tool bridges
            the gap between raw Discovery CSV exports and standard Project Haystack workbooks.
        </p>

        <h3>Core Objectives</h3>
        <ul>
            <li><b>Detect Duplicates:</b> Identify duplicate points by <code>dis</code> or point identifier.</li>
            <li><b>Enrich Point Tags:</b> Populate and correct <code>fullTagSet</code> using reference dictionary definitions.</li>
            <li><b>Rescue Unmapped Points:</b> Recover orphaned points from <code>unmappedPointsList</code> and assign canonical Haystack naming.</li>
            <li><b>Rescue Missing Equipment:</b> Identify equipment present in Discovery CSV but missing from <code>equipList</code>, establishing GUID controller joins.</li>
            <li><b>Equipment Tagging:</b> Auto-populate equipment-level tags with gold bracket notation for system references.</li>
            <li><b>Non-destructive Output:</b> Generate a clean, color-coded copy of the workbook without touching original source files.</li>
        </ul>

        <h3>Quick Start (3 Steps)</h3>
        <ol>
            <li><b>Load Input Files:</b> Select all 4 required files on the left panel (or use <i>Auto-Detect in Folder</i>).</li>
            <li><b>Set Output Folder:</b> Choose where the corrected Excel workbook will be saved.</li>
            <li><b>Click ▶ Start Processing:</b> Monitor progress in the Live Log panel. Once complete, click <i>📂 Open Output</i>.</li>
        </ol>
        """,
    },
    "pipeline": {
        "title": "🔄 6-Stage Processing Pipeline",
        "html": """
        <h2>6-Stage Processing Pipeline</h2>
        <p>The processing engine executes six coordinated stages in a background thread:</p>

        <table border="1" cellpadding="8" cellspacing="0" style="border-collapse:collapse; width:100%; margin-top:8px;">
            <tr style="background-color:#2a2b3d; color:#89b4fa;">
                <th width="10%">Stage</th>
                <th width="25%">Component</th>
                <th width="65%">Operations Performed</th>
            </tr>
            <tr>
                <td><b>Stage 1</b></td>
                <td><b>Initialization & Lookups</b></td>
                <td>
                    Validates input files, builds memory-efficient multi-key index tables:
                    <ul>
                        <li><code>tisDisplayName_1/_2/_3</code> → <code>mapped_name</code> & point type index</li>
                        <li>Discovery CSV multi-identifier lookup (<code>equipmentId</code>, <code>tisDisplayName</code>, <code>targetKey</code>)</li>
                        <li>Equipment Master abbreviation expansions and sequence number seeders</li>
                    </ul>
                </td>
            </tr>
            <tr>
                <td><b>Stage 2</b></td>
                <td><b>PointList Processor</b></td>
                <td>
                    Validates and enriches the primary <code>pointList</code> sheet:
                    <ul>
                        <li>Flags duplicate rows in red (matching <code>dis</code> or ID)</li>
                        <li>Searches <code>flat_Name_Convention</code> to populate empty <code>fullTagSet</code></li>
                        <li>Applies battery of tag corrections: <code>minVal</code>/<code>maxVal:tobeFilledByAlgo</code>, <code>enumConversion</code> from Discovery <code>possibleState</code>, <code>readOnly</code> / <code>feedbackControl</code> / <code>feedbackRead</code> tag enforcement</li>
                        <li>Cleans extraneous whitespace and removes duplicate tags</li>
                    </ul>
                </td>
            </tr>
            <tr>
                <td><b>Stage 3</b></td>
                <td><b>Unmapped Points Processor</b></td>
                <td>
                    Builds the <code>rescuedPoints</code> sheet from <code>unmappedPointsList</code>:
                    <ul>
                        <li>Resolves point display names via <code>master_dictionary_trane_v2</code> or Discovery CSV</li>
                        <li>Applies standard naming: <code>&lt;device_no&gt;-&lt;equip&gt;-&lt;PKEY&gt;-&lt;objectType&gt;-&lt;unit&gt;</code></li>
                        <li>Derives Haystack <code>kind</code>, BACnet <code>objectType</code>, abbreviated <code>unit</code>, and <code>writable</code> flag</li>
                        <li>Preserves <code>controllerId</code> (Discovery GUID) and joins <code>equipId</code></li>
                        <li>Records user-override <code>mapped_equipment_id</code> associations</li>
                    </ul>
                </td>
            </tr>
            <tr>
                <td><b>Stage 4</b></td>
                <td><b>EquipList Processor</b></td>
                <td>
                    Detects missing equipment and builds <code>rescuedEquip</code>:
                    <ul>
                        <li>Injects <code>controllerId</code> into main <code>equipList</code> via PointList join</li>
                        <li>Identifies equipment present in Discovery CSV not yet covered in EquipList</li>
                        <li>Generates canonical names via <code>BB Equip Abbreviation</code> (e.g. <code>VAV_03</code>, <code>AHU_02</code>)</li>
                        <li>Assigns unique sequential IDs starting after existing EquipList max</li>
                        <li>Backfills newly-assigned <code>equipId</code> values into <code>rescuedPoints</code></li>
                    </ul>
                </td>
            </tr>
            <tr>
                <td><b>Stage 5</b></td>
                <td><b>Equipment Tag Enrichment</b></td>
                <td>
                    Enriches <code>equipList</code> and <code>rescuedEquip</code> with <code>fullTagSet</code> tags from Equipment Master.
                    Terms inside <code>[...]</code> brackets are formatted with rich text in gold.
                </td>
            </tr>
            <tr>
                <td><b>Stage 6</b></td>
                <td><b>Summary & Workbook Output</b></td>
                <td>
                    Applies standardized Excel cell widths, header styles, and creates a comprehensive <code>Summary</code> sheet with run metrics.
                </td>
            </tr>
        </table>
        """,
    },
    "input_files": {
        "title": "📁 Input Files Reference",
        "html": """
        <h2>Input Files Reference</h2>
        <p>Four input files are required to perform validation and rescue operations:</p>

        <h3>1. Discovery CSV (<code>*.csv</code>)</h3>
        <p>Raw point discovery export from the controller / BACnet scan.</p>
        <ul>
            <li><b>Key Columns:</b> <code>equipmentId</code> (GUID), <code>equipmentName</code>, <code>equipmentType</code>, <code>tisDisplayName</code>, <code>targetKey</code>, <code>targetDataType</code>, <code>targetDataGroup</code>, <code>targetMeasureUnit</code>, <code>offerings</code>, <code>possibleState</code>, <code>propertyId</code></li>
            <li><b>Purpose:</b> Authoritative source for point properties, BACnet groups, unit words, enum states, and equipment GUIDs.</li>
        </ul>

        <h3>2. Haystack Workbook (<code>*.xlsx</code>)</h3>
        <p>The target Excel workbook being verified and corrected.</p>
        <ul>
            <li><b>Required Sheets:</b> <code>pointList</code>, <code>equipList</code>, <code>spaceList</code>, <code>unmappedPointsList</code> (or <code>unmappedPointList</code>)</li>
            <li><b>Purpose:</b> Contains the baseline point definitions, existing equipment records, site references, and unmapped points needing rescue.</li>
        </ul>

        <h3>3. flat_Name_Convention.xlsx</h3>
        <p>Central reference repository of Haystack tags and equipment abbreviations.</p>
        <ul>
            <li><b>Sheet <code>flat_Name_Convention</code>:</b> Point-level tag definitions. Key columns: <code>bbPointName</code>, <code>primaryKey</code>, columns H–O (tags).</li>
            <li><b>Sheet <code>Equipment Master</code>:</b> Equipment-level abbreviations (<code>BB Equip Abbreviation</code>) and default equipment tags.</li>
            <li><b>Sheet <code>UNITS</code>:</b> Symbol and unit mapping definitions.</li>
        </ul>

        <h3>4. master_dictionary_trane_v2.xlsx</h3>
        <p>Cross-reference dictionary linking vendor TIS display names to standardized mapped names.</p>
        <ul>
            <li><b>Sheet <code>master_dictionary_trane_v2</code>:</b> <code>tisDisplayName_1</code>, <code>tisDisplayName_2</code>, <code>tisDisplayName_3</code>, <code>mapped_name</code>, <code>point_type</code> (input/output/value), <code>Primary Key</code></li>
            <li><b>Sheet <code>Tags</code>:</b> Default Haystack tags for mapped primary keys.</li>
        </ul>
        """,
    },
    "naming_rules": {
        "title": "🏷️ Naming & Derivation Rules",
        "html": """
        <h2>Naming & Tagging Derivation Rules</h2>

        <h3>1. Standard Point Display Name (<code>dis</code>)</h3>
        <p>Rescued points follow PointList's strict 5-part hyphen-separated naming convention:</p>
        <pre style="background-color:#11111b; color:#a6e3a1; padding:10px; border-radius:5px; font-size:11pt;">&lt;device_no&gt;-&lt;canonicalEquip&gt;-&lt;PKEY&gt;-&lt;objectType&gt;-&lt;unit&gt;</pre>
        <ul>
            <li><b>device_no:</b> Site device prefix extracted from PointList (e.g. <code>100</code>).</li>
            <li><b>canonicalEquip:</b> Standardized equipment name (e.g. <code>AHU_01</code>, <code>VAV_02_18</code>).</li>
            <li><b>PKEY:</b> Standardized point identifier from <code>primaryKey</code> / <code>mapped_name</code>. Falls back to raw point key with manual review flag if unmatched.</li>
            <li><b>objectType:</b> 2-letter BACnet object type code (e.g. <code>AV</code>, <code>BI</code>, <code>MO</code>, <code>BV</code>, <code>MV</code>, <code>AI</code>, <code>AO</code>).</li>
            <li><b>unit:</b> Abbreviated unit code (e.g. <code>F</code>, <code>P</code>, <code>PRH</code>, <code>CFM</code>, <code>N</code>).</li>
        </ul>

        <h3>2. BACnet Object Type Codes</h3>
        <p>Derived by combining Discovery's <code>targetDataGroup</code> with master dictionary's <code>point_type</code>:</p>
        <table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse; width:80%;">
            <tr style="background-color:#2a2b3d; color:#89b4fa;">
                <th>targetDataGroup</th>
                <th>point_type</th>
                <th>Resulting Code</th>
                <th>Description</th>
            </tr>
            <tr><td>Analog</td><td>value</td><td><b>AV</b></td><td>Analog Value (e.g. Setpoints, Offsets)</td></tr>
            <tr><td>Analog</td><td>input</td><td><b>AI</b></td><td>Analog Input (e.g. Sensors, Temperatures)</td></tr>
            <tr><td>Analog</td><td>output</td><td><b>AO</b></td><td>Analog Output (e.g. Valve / Damper command)</td></tr>
            <tr><td>Binary</td><td>input</td><td><b>BI</b></td><td>Binary Input (e.g. Status, Proving)</td></tr>
            <tr><td>Binary</td><td>value</td><td><b>BV</b></td><td>Binary Value (e.g. Enable flags)</td></tr>
            <tr><td>Binary</td><td>output</td><td><b>BO</b></td><td>Binary Output (e.g. Start/Stop command)</td></tr>
            <tr><td>Multistate</td><td>value</td><td><b>MV</b></td><td>Multistate Value (e.g. Modes, Selectors)</td></tr>
            <tr><td>Multistate</td><td>input</td><td><b>MI</b></td><td>Multistate Input (e.g. Enum status)</td></tr>
            <tr><td>Multistate</td><td>output</td><td><b>MO</b></td><td>Multistate Output (e.g. Stage command)</td></tr>
        </table>

        <h3>3. Unit Abbreviation Mapping</h3>
        <table border="1" cellpadding="6" cellspacing="0" style="border-collapse:collapse; width:80%;">
            <tr style="background-color:#2a2b3d; color:#89b4fa;">
                <th>Discovery Unit Word</th>
                <th>PointList Code</th>
                <th>Discovery Unit Word</th>
                <th>PointList Code</th>
            </tr>
            <tr><td>fahrenheit / deltaDegreesFahrenheit</td><td><b>F</b></td><td>degreescelsius</td><td><b>C</b></td></tr>
            <tr><td>percent</td><td><b>P</b></td><td>percent (humidity context)</td><td><b>PRH</b></td></tr>
            <tr><td>cubicFeetPerMinute</td><td><b>CFM</b></td><td>poundsForcePerSquareInch</td><td><b>PSI</b></td></tr>
            <tr><td>partsPerMillion</td><td><b>PPM</b></td><td>voltage / volt</td><td><b>V</b></td></tr>
            <tr><td>kiloWatt / kilowattHours</td><td><b>KW / KWH</b></td><td>inchesOfWater</td><td><b>INH2O</b></td></tr>
            <tr><td>noUnit / None / blank</td><td><b>N</b></td><td>amperes</td><td><b>A</b></td></tr>
        </table>

        <h3>4. Read-Only & Feedback Tag Rules</h3>
        <ul>
            <li><b>readOnly:</b> Added when <code>dis</code> contains <code>_READ</code> (and is NOT a feedback point).</li>
            <li><b>feedbackControl:</b> Added when <code>dis</code> contains <code>_FDBACK_CTRL</code> or <code>addressType</code> contains <code>(TIS)</code>.</li>
            <li><b>feedbackRead:</b> Added when <code>dis</code> contains <code>_FDBACK_READ</code> or <code>addressType</code> contains <code>(Feedback)</code>. (Points with <code>_FDBACK_READ</code> receive <code>feedbackRead</code> only, never <code>readOnly</code>).</li>
        </ul>
        """,
    },
    "subtools": {
        "title": "🛠️ Sub-Tools & AI Assist",
        "html": """
        <h2>Sub-Tools & Refinement Options</h2>

        <h3>1. 🛠 Process rescuedPoints Dialog</h3>
        <p>
            An interactive post-processing sub-tool that refines the <code>rescuedPoints</code> sheet
            of an existing output workbook. It allows you to selectively apply:
        </p>
        <ul>
            <li><b>1. Fill empty cells from flat_Name_Convention:</b> Fills metadata from dictionary.</li>
            <li><b>2. Add fullTagSet tags:</b> Look up tag strings for rescued points.</li>
            <li><b>3a. Remove extra spaces:</b> Trims whitespace inside comma-separated tag lists.</li>
            <li><b>3b. Force minVal/maxVal placeholders:</b> Ensures <code>minVal:tobeFilledByAlgo</code> and <code>maxVal:tobeFilledByAlgo</code> are present on every row.</li>
            <li><b>3c. enumConversion corrections:</b> Generates JSON-formatted enum maps from Discovery <code>possibleState</code>.</li>
            <li><b>3d. sensor|sp conflict resolution:</b> Removes conflicting sensor tags from setpoint points.</li>
            <li><b>3e. readOnly / feedback tags:</b> Applies feedback and read-only tags.</li>
            <li><b>4. Highlight deletable points:</b> Highlights unneeded diagnostic points in soft grey for review.</li>
        </ul>

        <h3>2. 🤖 AI-Assist Equipment Matching</h3>
        <p>
            For newly-discovered equipment where deterministic abbreviation matching could not find a confident
            match (flagged with a note in <code>ReviewNotes</code>), this sub-tool uses <b>Azure OpenAI</b>
            to suggest the best candidate from the closed list of <code>BB Equip Abbreviation</code> codes.
        </p>
        <ul>
            <li><b>Safety First:</b> Suggestions are strictly appended to the <code>ReviewNotes</code> column as notes (e.g. <i>"AI suggestion: VAV (review before applying)"</i>). Equipment is <b>never</b> automatically renamed.</li>
            <li><b>Configuration:</b> Set your Azure OpenAI Endpoint, Deployment Name, and API Key via <b>AI → AI Settings</b>.</li>
        </ul>

        <h3>3. 🔍 Interactive Equipment & Points Reviewer</h3>
        <p>
            A dedicated interactive workspace built into the application window for full review, inline editing, and bulk operations:
        </p>
        <ul>
            <li><b>Equipment & Points Review:</b> Review flagged items (Needs Review, Duplicates, Unrescued, Rescued).</li>
            <li><b>Inline Editing & Automatic Recalculation:</b> Edit point names, primary keys, object types, or equipment names directly in the table — the standard <code>dis</code> string formula is recalculated live.</li>
            <li><b>Global Renaming & Propagation:</b> Changing an equipment name propagates automatically to all points referencing that equipment and across all sheets.</li>
            <li><b>⚡ Global Find & Replace:</b> Search and replace terms across multiple points and equipment with pattern matching and live updates.</li>
            <li><b>🛠️ Batch Editor:</b> Bulk-assign object types, units, prefixes/suffixes, or action states (Active, Skipped, Deleted) across multiple points.</li>
            <li><b>Safe Save:</b> Creates an automatic <code>.bak</code> backup and writes updates to Excel with cell formatting, integer number formats, and highlights preserved.</li>
        </ul>

        <h3>4. 🔗 Sync Equipment Names & Refs</h3>
        <p>
            For use <b>after</b> you've downloaded the output workbook, manually renamed/identified
            equipment directly in <code>EquipList</code>/<code>rescuedEquip</code>'s <code>dis</code>
            column (e.g. in Excel, to match the real BMS equipment numbering), and re-uploaded that
            edited file. Unlike the live Interactive Reviewer above, this works on a file edited
            externally and matches equipment by the stable <code>controllerId</code>/<code>equipId</code>
            reference — never by name — so it's safe even if two pieces of equipment briefly share a name.
        </p>
        <ul>
            <li><b>Update point 'dis':</b> Rewrites just the equip-name segment of every point's <code>dis</code> in <code>PointList</code>/<code>rescuedPoints</code>/<code>discoveryPoints</code> to match the current EquipList/rescuedEquip name, preserving the point-name/objectType/unit segments.</li>
            <li><b>Backfill references:</b> Fixes any missing/stale <code>equipId</code> or <code>controllerId</code> columns on point rows.</li>
            <li><b>Equipment fullTagSet refill:</b> Re-looks-up each equipment's tags from Equipment Master using its CURRENT <code>dis</code>, merging in anything newly resolvable — existing tags are never removed or overwritten.</li>
            <li><b>spaceList review flag:</b> <code>spaceList</code> names are free-text room/zone descriptions (e.g. <i>"VAV 1-18 Windmill Room"</i>), not a fixed format, so they can't be safely auto-rewritten. Instead, if an equipment's own sequence number no longer appears in its linked space's <code>dis</code> (via the <code>spaceRef:&lt;id&gt;</code> tag), that space row is flagged in a <code>ValidationNotes</code> column for manual review — never rewritten automatically.</li>
            <li><b>Informative tag-choice resolution:</b> Equipment Master's mutually-exclusive choice groups (e.g. <code>[singleDuct, dualDuct]</code>, <code>[hotWaterReheat, elecReheat, steamHeat, coolOnly, standardMixing]</code>) are resolved per equipment using its own Discovery CSV point values (e.g. a <i>"Config: Reheat Type"</i> point reading <i>"Electric"</i> resolves to <code>elecReheat</code>) — the chosen tag is added with an "inferred ... — verify" note. When no Discovery value settles it, the full bracket text is inserted verbatim so a human can pick, instead of guessing.</li>
            <li><b>Chiller Plant reference (optional):</b> When the OPTIONAL "Chilled Water and Condenser Water Plant Equipment Relationships and Haystack Tags.xlsx" is attached AND a Chiller Plant Manager is detected among the project's equipment, chiller-plant equipment (Chiller, Cooling Tower, loops, pumps, Heat Exchanger, etc.) is named per that reference's BB System Name convention and tagged with its General/Informative Haystack tags. Relationship Ref tags (e.g. <code>chilledWaterPlantRef</code>) are only resolved to a specific equipment id when exactly one unambiguous candidate exists in the project (e.g. a single Chilled Water Plant) — otherwise added as a bare tag flagged for manual review, never guessed.</li>
            <li><b>Airside water-coil refs (Waterside Mapping Guidelines):</b> AHU/FCU/MAU/RTU/VAV equipment with a Discovery CSV hot/chilled water valve or coil point gets a <code>hotCoilRef</code>/<code>chilledCoilRef</code> tag (BBAI standard, e.g. <code>chilledCoilRef:&lt;CHILLED_W id&gt;</code>), resolved to the water Loop when exactly one unambiguous candidate exists — otherwise left bare and flagged for manual review.</li>
            <li><b>Heat Exchanger tags (Waterside Mapping Guidelines):</b> Equipment identified as a Heat Exchanger (HX) gets general <code>hvac,heatExchanger</code> tags plus its Hot/Chilled water side when determinable from its own name or Discovery CSV point text — left unresolved with a review note when the side can't be determined automatically.</li>
            <li><b>Dummy waterside systems (Waterside Mapping Guidelines):</b> During main processing (option "Add dummy waterside Plant/Loop systems"), for each water side the project has (boilers / chillers / cooling towers / their pumps and loops) any missing point-less Plant row (<code>HOT_WATER_PLANT</code>, <code>CHILLED_WATER_PLANT</code>, <code>COOL_WATER_PLANT</code>) and Primary loop (<code>HOT_W_01</code>, <code>CHILLED_W_01</code>, <code>COOL_W_01</code>) is appended to EquipList — plus <code>…_SEC_01</code>/<code>…_TER_01</code> loops when secondary/tertiary pumps exist. Rows use asset_type <code>dummy</code> and equipment_type HHWS/CHWS/CDWS (flat_Name_Convention assetType; loops get it as both asset_type and equipment_type), have no controllerId and no points (other equipment only references them via Ref tags), are highlighted green and carry a ReviewNotes note. A Discovery plant controller that owns points (e.g. <i>"HW Boiler Plant"</i>) is mapped as the primary loop (<code>HOT_W_01</code>) together with its points, never as the dummy plant. Equipment then references them: boilers/chillers/towers → <code>…WaterPlantRef</code> (the dedicated Plant row is preferred over the equipment itself), pumps → their plant plus the loop of the same level (<code>HOT_W_SEC_P_01</code> → <code>hotLoopRef:&lt;HOT_W_SEC_01&gt;</code>), secondary/tertiary loops → their parent loop. Existing plants/loops are never duplicated.</li>
            <li><b>Orphan points from Discovery point-group objects:</b> Objects typed <code>Points</code>/<code>BinaryPoints</code>/<code>MultiStatePoints</code>/… are never rescued as equipment. Their rescued points keep a blank <code>equipId</code> and are colour-coded in rescuedPoints with a site-specific <code>ValidationNotes</code> suggestion: <span style="background:#BDD7EE;color:#000">&nbsp;light blue&nbsp;</span> WATERSIDE (lists this site's matching loop/pumps), <span style="background:#F8CBAD;color:#000">&nbsp;peach&nbsp;</span> AIRSIDE (lists name-matched AHU/RTU first), <span style="background:#D9C3E9;color:#000">&nbsp;lavender&nbsp;</span> BBAI_CONTROL (BBAI equip), <span style="background:#D9D9D9;color:#000">&nbsp;grey&nbsp;</span> NON_HVAC (lighting/security — delete candidate), <span style="background:#FFA500;color:#000">&nbsp;orange&nbsp;</span> UNKNOWN. Points named from a generic "Present Value" match are also flagged for renaming. Nothing is re-assigned automatically.</li>
            <li><b>Loop / coil Ref enforcement (BBAI standard):</b> After tagging, every pump (<code>HOT_W_P</code>, <code>CHILLED_W_P</code>, <code>COOL_W_P</code>, incl. <code>_SEC</code>/<code>_TER</code>) gets its plant ref and its loop ref (<code>chilledLoopRef:&lt;CHILLED_W id&gt;</code>, <code>hotLoopRef:&lt;HOT_W id&gt;</code>, same loop level), loops and tanks get their plant ref only, and airside units tagged <code>chilledWaterCool</code>/<code>hotWaterHeat</code>/<code>hotWaterReheat</code> get <code>chilledCoilRef</code>/<code>hotCoilRef</code> → loop plus the plant ref. Refs are added when missing, filled when bare and corrected when they point at the wrong water side; ambiguous cases stay bare and are noted. A Discovery object that resolves to a loop already in EquipList (e.g. a 'CWS' copy of <code>CHILLED_W</code>) is not rescued again — its points go to the existing loop.</li>
            <li><b>Generic pumps &amp; pump banks (Waterside Mapping Guidelines):</b> Discovery equipment typed <code>Pump</code>/<code>PumpBank</code> whose name doesn't state its water (e.g. <i>"CRK-1 Pump-1"</i>, <i>"CRK-1 Pump Bank 1-2"</i>) is grouped with the bank that stages it (via <code>equipmentParentId</code>, else name range 1-2 / 3-4). The water side is inferred from the group's Discovery point names (HW/CHW/…), its parent equipment, or — failing both — the project's only water side; if still ambiguous nothing is renamed and ReviewNotes explains why. Pumps become <code>HOT_W_P_NN</code> / <code>CHILLED_W_P_NN</code> (own number kept; <code>…_SEC_P_</code> for secondary). Pump banks become <code>TANK_HOT_W_NN</code> (hot water) or <code>TANK_COOL_W_NN</code> (chilled water) with asset type <code>Tank</code> and tags <code>equip,hvac,hot,water,plantPrimaryLoop,hotWaterPlantRef:&lt;id&gt;,tank</code> (chilled: <code>equip,hvac,chilled,water,plantPrimaryLoop,chilledWaterPlantRef:&lt;id&gt;,tank</code>) — also when the bank's own name states the side (e.g. <i>"HWS Pump Bank"</i>). Pumps and tanks reference the water loop (an existing one, or the dummy <code>HOT_W_01</code>).</li>
        </ul>
        """,
    },
    "color_legend": {
        "title": "🎨 Color Legend & Sheet Conventions",
        "html": """
        <h2>Color Legend & Formatting Conventions</h2>
        <p>The output Excel workbook uses standardized color formatting to highlight validation status:</p>

        <table border="1" cellpadding="8" cellspacing="0" style="border-collapse:collapse; width:90%;">
            <tr style="background-color:#2a2b3d; color:#89b4fa;">
                <th width="20%">Color & Style</th>
                <th width="30%">Applies To</th>
                <th width="50%">Meaning & Action</th>
            </tr>
            <tr>
                <td style="background-color:#FFFF00; color:#000; font-weight:bold; text-align:center;">Yellow</td>
                <td>Rows</td>
                <td><b>Duplicate point:</b> flagged <i>"Duplicate Point"</i> in ValidationNotes.</td>
            </tr>
            <tr>
                <td style="background-color:#90EE90; color:#000; font-weight:bold; text-align:center;">Light Green</td>
                <td>Individual cells (<code>dis</code>, <code>unit</code>, <code>addressType</code>, <code>fullTagSet</code>, …)</td>
                <td><b>Changed by the tool:</b> the value was corrected or filled automatically. The note says what changed.</td>
            </tr>
            <tr>
                <td style="background-color:#00CC44; color:#000; font-weight:bold; text-align:center;">Green</td>
                <td>Rows</td>
                <td><b>Added / rescued:</b> row added by the tool (rescued point or equipment, dummy system, space).</td>
            </tr>
            <tr>
                <td style="background-color:#FF99CC; color:#000; font-weight:bold; text-align:center;">Pink</td>
                <td>Individual cells</td>
                <td><b>Verify:</b> not changed, or a tag was inferred. Check it against the note.</td>
            </tr>
            <tr>
                <td style="background-color:#FFA500; color:#000; font-weight:bold; text-align:center;">Orange</td>
                <td>Rows or cells</td>
                <td><b>Action needed:</b> fix the cell, move the point to the right equipment, or delete the row (candidate for deletion).</td>
            </tr>
            <tr>
                <td style="background-color:#FF6B6B; color:#000; font-weight:bold; text-align:center;">Red</td>
                <td>Rows or cells</td>
                <td><b>Failed / conflict:</b> could not rescue or resolve, a tag contradicts the evidence, or a required value is missing.</td>
            </tr>
            <tr>
                <td style="background-color:#2a2b3d; color:#ffd700; font-weight:bold; text-align:center;">Gold Text <code>[bracket]</code></td>
                <td><code>fullTagset</code> cells in equipment sheets</td>
                <td><b>System References:</b> Terms inside <code>[...]</code> brackets (e.g. <code>[cooling]</code>, <code>[hotWaterPlantRef]</code>) formatted with openpyxl rich-text.</td>
            </tr>
            <tr>
                <td style="background-color:#e2e3e5; color:#383d41; font-weight:bold; text-align:center;">Light Grey Fill</td>
                <td><code>rescuedPoints</code> rows</td>
                <td><b>Deletion candidate:</b> Flagged by sub-tool feature 4 as candidates for manual cleanup.</td>
            </tr>
        </table>
        """,
    },
}


class DocumentationWidget(QWidget):
    """Interactive documentation and architecture guide browser."""

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._build_ui()

    def _build_ui(self) -> None:
        layout = QHBoxLayout(self)
        layout.setContentsMargins(6, 6, 6, 6)
        layout.setSpacing(8)

        splitter = QSplitter(Qt.Orientation.Horizontal)
        splitter.setChildrenCollapsible(False)
        splitter.setHandleWidth(6)

        # ── Left sidebar: topic navigation ──────────────────────────────────
        left_widget = QWidget()
        left_widget.setMinimumWidth(200)
        left_layout = QVBoxLayout(left_widget)
        left_layout.setContentsMargins(0, 0, 0, 0)
        left_layout.setSpacing(6)

        search_box = QLineEdit()
        search_box.setPlaceholderText("🔍 Search documentation…")
        search_box.textChanged.connect(self._on_filter_topics)

        self._tree = QTreeWidget()
        self._tree.setHeaderHidden(True)
        self._tree.setFixedWidth(240)
        self._tree.setCursor(Qt.CursorShape.PointingHandCursor)

        self._items = {}
        for key, info in DOC_SECTIONS.items():
            item = QTreeWidgetItem([info["title"]])
            item.setData(0, Qt.ItemDataRole.UserRole, key)
            self._tree.addTopLevelItem(item)
            self._items[key] = item

        self._tree.itemClicked.connect(self._on_item_clicked)
        self._tree.setCurrentItem(self._items["overview"])

        left_layout.addWidget(search_box)
        left_layout.addWidget(self._tree)

        # ── Right browser: rich text content ────────────────────────────────
        self._browser = QTextBrowser()
        self._browser.setOpenExternalLinks(True)
        self._browser.setMinimumWidth(350)

        splitter.addWidget(left_widget)
        splitter.addWidget(self._browser)
        splitter.setSizes([240, 680])
        splitter.setStretchFactor(0, 0)
        splitter.setStretchFactor(1, 1)

        layout.addWidget(splitter)

        # Display initial section
        self.show_section("overview")

    def show_section(self, section_key: str) -> None:
        """Display a specific documentation section by key."""
        sec = DOC_SECTIONS.get(section_key, DOC_SECTIONS["overview"])
        item = self._items.get(section_key)
        if item:
            self._tree.setCurrentItem(item)

        css = """
        <style>
            body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; line-height: 1.55; color: #cdd6f4; }
            h2 { color: #89b4fa; border-bottom: 1px solid #45475a; padding-bottom: 6px; margin-top: 4px; }
            h3 { color: #a6e3a1; margin-top: 18px; margin-bottom: 6px; }
            code { background-color: #313244; color: #fab387; padding: 2px 5px; border-radius: 4px; font-family: Consolas, monospace; font-size: 10pt; }
            pre { background-color: #11111b; color: #a6e3a1; padding: 10px; border-radius: 6px; font-family: Consolas, monospace; }
            table { border: 1px solid #45475a; border-collapse: collapse; width: 100%; margin: 12px 0; }
            th { background-color: #313244; color: #89b4fa; padding: 8px; font-weight: bold; }
            td { border: 1px solid #45475a; padding: 8px; }
            li { margin-bottom: 5px; }
            ul, ol { padding-left: 22px; }
        </style>
        """
        self._browser.setHtml(css + sec["html"])

    def _on_item_clicked(self, item: QTreeWidgetItem, column: int) -> None:
        key = item.data(0, Qt.ItemDataRole.UserRole)
        if key:
            self.show_section(key)

    def _on_filter_topics(self, text: str) -> None:
        query = text.strip().lower()
        for key, item in self._items.items():
            info = DOC_SECTIONS[key]
            match = (
                not query
                or query in info["title"].lower()
                or query in info["html"].lower()
            )
            item.setHidden(not match)
