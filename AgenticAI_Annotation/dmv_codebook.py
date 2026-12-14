"""
DMV Lab — codebook version 1 for AI coding (design v2.1, section 9; build plan step 4).

Drafted from "Instructions for entering DMV data (AI version)", the code-sheet template (FIELD_SPEC in the code-sheet
notebook) and the human Bangladesh code sheets, plus the lab's decisions of 2026-12-11:
  * 0 versus -9: "--" (-9) when there is no evidence after reading the event's documents; "No (0)" only when a source
    says the activity did NOT happen (or, for response failure, shows the government actively responding).
  * Response failure (32): evidence of intentional neglect: reports that the government is doing nothing and/or is
    actively ignoring relief efforts.
  * Actors: Red Cross / Red Crescent bodies are NGOs; UN agencies and international development banks are IOs; state
    aid agencies and state development banks are listed as their state (other states, 28).
  * High/Medium/Low scales: no fixed anchors yet; common-sense guidance below, to be refined in later versions.

The text is written for the model; {COUNTRY} is replaced at run time. Keys are the code-sheet keys used by the
code-sheet JSONs (e.g. 36_temporary_evacuations); "column" is the Excel column of Part B.
"""
from __future__ import annotations

from typing import Dict, List

CODEBOOK_VERSION = "v1 2026-12-11"

S_GI, S_DI = "General Information", "Disaster Information"
S_ACT, S_REG = "Disaster Response: Actors", "Disaster Response: Regulation"
S_COO, S_REL = "Disaster Response: Coordination", "Disaster Response: Relocation"
S_RES, S_REC = "Disaster Response: Restrictions", "Disaster Response: Reconstruction"

# (section, short_name, value_type, Word-template wording) — identical to FIELD_SPEC in the code-sheet notebook
FIELD_SPEC = [
    (S_GI, "country_name", "text", "Country Name"),
    (S_GI, "cow_country_code", "integer", "COW Country Code"),
    (S_GI, "emdat_disno", "text", "EM-DAT Disaster # (e.g., 1931-0010-HND)"),
    (S_GI, "non_emdat_source", "text", "Source if disaster identified from non-EM-DAT source"),
    (S_GI, "brief_description", "text", "Brief description of disaster"),
    (S_DI, "disaster_dates", "text", "Disaster Dates (Start Month/Day/Year & End Month/Day/Year)"),
    (S_DI, "disaster_group", "text", "Disaster Group"),
    (S_DI, "disaster_origin", "text", "Disaster Origin"),
    (S_DI, "disaster_subgroup", "text", "Disaster Subgroup"),
    (S_DI, "disaster_type", "text", "Disaster Type"),
    (S_DI, "disaster_subtype", "text", "Disaster Subtype"),
    (S_DI, "event_name", "text", "Event Name"),
    (S_DI, "lat_long", "text", "Disaster Latitude and Longitude"),
    (S_DI, "disaster_location", "text", "Disaster Location"),
    (S_DI, "total_deaths", "number", "Total Disaster Deaths"),
    (S_DI, "total_affected", "number", "Total Number of People Affected"),
    (S_DI, "aid_contribution_total_kusd", "number", "Aid Contribution Total"),
    (S_DI, "ofda_response", "text", "OFDA Response"),
    (S_DI, "appeal_intl_assistance", "text", "Appeal for International Assistance (Dates)"),
    (S_DI, "declaration_of_disaster", "text", "Declaration of Disaster (Dates)"),
    (S_DI, "river_basin", "text", "River Basin Name (if relevant)"),
    (S_DI, "reconstruction_costs_kusd", "number", "Reconstruction Costs"),
    (S_DI, "insured_damage_kusd", "number", "Insured Damage"),
    (S_DI, "total_damage_kusd", "number", "Total Damage"),
    (S_DI, "gov_info_level", "coded", "Level of government information about the disaster and damages (H/M/L/None)"),
    (S_DI, "shelters_provided", "coded", "Provision of shelters/approximate number of people sheltered (Y/N)"),
    (S_DI, "tourist_area", "coded", "Did the disaster occur in an area frequently visited by tourists? (Y/N)"),
    (S_DI, "relief_goods_level", "coded", "Other types of relief goods provided post-disaster (H/M/L/None)"),
    (S_ACT, "gov_actors", "list", "Government actors that responded to this disaster (e.g., city, regional, "
                                  "national government, ministries, military, leaders, central disaster admin)"),
    (S_ACT, "officials_visited", "list", "Leaders or other high-ranking officials that visited the area (list names)"),
    (S_ACT, "ngo_actors", "list", "NGO actors that responded to this disaster (domestic & international)"),
    (S_ACT, "io_actors", "list", "IO actors that responded to this disaster (regional & global)"),
    (S_ACT, "other_states", "list", "Other states that responded to this disaster"),
    (S_ACT, "aid_by_actor", "list", "Aid totals from each disaster actor"),
    (S_REG, "gov_requested_outside_aid", "coded", "Government requests for outside aid/assistance (Y/N)"),
    (S_REG, "gov_regulated_outside_aid", "coded", "Government regulation of outside aid or restrictions placed on outside funding (Y/N)"),
    (S_REG, "gov_response_failure", "coded", "Failure of government to respond to disaster (at any government level) (Y/N)"),
    (S_COO, "gov_outside_coordination_level", "coded", "Level of coordination between government and outside aid actors (H/M/L/None)"),
    (S_COO, "gov_coordination_of_aid_actors", "coded", "Government coordination of aid actors (H/M/L/None)"),
    (S_COO, "gov_led_meetings", "coded", "Government led meetings with aid actors (Y/N)"),
    (S_REL, "temporary_evacuations", "coded", "Temporary government evacuations of people in affected areas (Y/N)"),
    (S_REL, "permanent_relocation", "coded", "Permanent government relocation of people in affected areas (Y/N)"),
    (S_RES, "movement_restrictions", "coded", "Government restrictions on movements of people near disaster affected area (Y/N)"),
    (S_RES, "return_home_restrictions", "coded", "Government restrictions on return home for affected populations (Y/N)"),
    (S_REC, "reconstruction_resources_level", "coded", "Government resources committed to reconstruction of disaster area (H/M/L/None)"),
    (S_REC, "reconstruction_funding_level", "text", "Level of government funding for reconstruction money (e.g., national, regional, local)"),
]


def build_fields(spec=FIELD_SPEC) -> List[dict]:
    """General Information 01-05, then questions 01-41, as in the code-sheet notebook."""
    fields, gi, main = [], 0, 0
    for section, short, vtype, label in spec:
        if section == S_GI:
            gi += 1
            n = gi
        else:
            main += 1
            n = main
        fields.append({"section": section, "key": f"{n:02d}_{short}", "short": short, "value_type": vtype,
                       "label": label, "number": n})
    return fields


FIELDS = build_fields()
FIELD = {f["key"]: f for f in FIELDS}
KEY_OF = {f["short"]: f["key"] for f in FIELDS}

YESNO = "Yes (1) | No (0) | --"
LEVEL = "High (3) | Medium (2) | Low (1) | None (0) | --"

# How each item is treated (design Appendix A). kind: prefilled | emdat_revision | description | yesno | level | list | text
# treatment: extraction | yes/no event | judgment | prefilled
VARIABLES: Dict[str, dict] = {
    # ── prefilled: copied from EM-DAT / the country, as RAs do ──
    "01_country_name": {"kind": "prefilled"}, "02_cow_country_code": {"kind": "prefilled"},
    "03_emdat_disno": {"kind": "prefilled"}, "04_non_emdat_source": {"kind": "prefilled"},
    "02_disaster_group": {"kind": "prefilled"}, "03_disaster_origin": {"kind": "prefilled"},
    "04_disaster_subgroup": {"kind": "prefilled"}, "05_disaster_type": {"kind": "prefilled"},
    "06_disaster_subtype": {"kind": "prefilled"}, "07_event_name": {"kind": "prefilled"},
    "08_lat_long": {"kind": "prefilled"}, "09_disaster_location": {"kind": "prefilled"},
    "12_aid_contribution_total_kusd": {"kind": "prefilled"}, "13_ofda_response": {"kind": "prefilled"},
    "16_river_basin": {"kind": "prefilled"}, "17_reconstruction_costs_kusd": {"kind": "prefilled"},
    "18_insured_damage_kusd": {"kind": "prefilled"}, "19_total_damage_kusd": {"kind": "prefilled"},

    # ── General information ──
    "05_brief_description": {
        "kind": "description", "column": "description", "treatment": "description",
        "answer_format": "2-4 plain sentences",
        "definition": "A short description of the disaster in {COUNTRY}: what happened, when and where, its human impact "
                      "(deaths, affected, displaced), and the main features of the response.",
        "rules": ["Use only facts found in the evidence; cite the quotes you use.",
                  "Write like an RA: neutral, past tense, no opinions."],
        "look_for": ["killed", "affected", "districts", "struck", "flooding", "cyclone", "damage"],
    },
    # ── EM-DAT fields the coder may revise (only with evidence; always reviewed) ──
    "01_disaster_dates": {
        "kind": "emdat_revision", "column": "start/end dates", "treatment": "extraction",
        "answer_format": "MM/DD/YYYY – MM/DD/YYYY (or MM/YYYY – MM/YYYY when the day is unknown)",
        "definition": "Start and end dates of the disaster in {COUNTRY}.",
        "rules": ["Keep the EM-DAT value unless the sources clearly date the onset or end differently; then give the "
                  "revised dates and cite the reports (with their dates).",
                  "The end is when the hazard ended (water receded, storm passed), not the end of relief."],
        "look_for": ["began", "struck", "started", "receded", "since", "onset"],
    },
    "10_total_deaths": {
        "kind": "emdat_revision", "column": "Total Deaths", "treatment": "extraction",
        "answer_format": "a plain number (e.g. 2379) or --",
        "definition": "Total deaths in {COUNTRY} caused by this disaster.",
        "rules": ["Keep the EM-DAT value unless a later, authoritative toll (government, UN, Red Cross) differs; "
                  "prefer the latest official toll and cite it with its date.",
                  "Do not add tolls from other countries or other events."],
        "look_for": ["death toll", "killed", "dead", "died", "bodies", "drowned"],
    },
    "11_total_affected": {
        "kind": "emdat_revision", "column": "Total Affected", "treatment": "extraction",
        "answer_format": "a plain number (e.g. 45000000) or --",
        "definition": "Total number of people affected in {COUNTRY} (affected, injured, homeless, marooned).",
        "rules": ["Keep the EM-DAT value unless a later authoritative figure differs; cite it with its date."],
        "look_for": ["affected", "marooned", "homeless", "displaced", "million people"],
    },
    "14_appeal_intl_assistance": {
        "kind": "yesno_date", "column": "Appeal", "treatment": "extraction",
        "answer_format": "Yes , MM/DD/YYYY | No | --",
        "definition": "Did the government of {COUNTRY} appeal for international assistance for this disaster, and when?",
        "rules": ["Yes with the date of the (first) appeal when a source reports the government appealing or asking "
                  "for international aid. Start from the EM-DAT value given; add the date if the sources give it."],
        "look_for": ["appeal", "appealed", "international assistance", "sought aid", "asked for help"],
    },
    "15_declaration_of_disaster": {
        "kind": "emdat_revision", "column": "Declaration", "treatment": "extraction",
        "answer_format": "Yes , MM/DD/YYYY | No | --",
        "definition": "Did the government of {COUNTRY} formally declare a disaster, disaster area, national calamity or "
                      "state of emergency for this event?",
        "rules": ["EM-DAT often misses declarations: answer Yes (with the date) when a source reports a formal "
                  "declaration; otherwise keep the EM-DAT value."],
        "look_for": ["declared", "disaster area", "state of emergency", "national calamity", "declaration"],
    },
    # ── Disaster information: coded items ──
    "20_gov_info_level": {
        "kind": "level", "column": "govinfo", "treatment": "judgment", "answer_format": LEVEL,
        "definition": "How much information the government of {COUNTRY} provided about the disaster and its damage "
                      "(official tolls, damage figures, situation reports, statements, warnings).",
        "rules": ["High (3): officials repeatedly released detailed figures or reports (deaths, affected, damage by "
                  "district, regular updates).", "Medium (2): some official figures or statements.",
                  "Low (1): little or occasional official information.",
                  "None (0): a source says the government gave no information or withheld/denied it.",
                  "--: nothing in the sources about information from the government."],
        "look_for": ["officials said", "government figures", "ministry said", "official toll", "according to the government"],
    },
    "21_shelters_provided": {
        "kind": "yesno", "column": "shelters", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Were shelters provided to affected people (by any actor) — relief camps, flood/cyclone shelters, "
                      "schools used as shelters? Give the approximate number sheltered in the reason if reported.",
        "rules": ["Yes (1): a source reports shelters or relief camps housing affected people.",
                  "No (0): a source says no shelters were provided.", "--: no information."],
        "look_for": ["shelter", "relief camp", "cyclone shelter", "took refuge", "camps"],
    },
    "22_tourist_area": {
        "kind": "yesno", "column": "tourists", "treatment": "yes/no (place)", "answer_format": YESNO,
        "definition": "Did the disaster occur in an area frequently visited by tourists?",
        "rules": ["This is a fact about the place: you may use your general knowledge of {COUNTRY}'s geography "
                  "(e.g. major beach, heritage, nature or resort areas), and say so in the reason.",
                  "Yes (1) if the affected area includes a major tourist destination; No (0) otherwise."],
        "look_for": ["tourist", "tourism", "resort", "beach", "visitors"],
    },
    "23_relief_goods_level": {
        "kind": "level", "column": "reliefgoods", "treatment": "judgment", "answer_format": LEVEL,
        "definition": "Level of other relief goods provided after the disaster (food, water, medicine, clothing, cash, "
                      "tarpaulins, etc.; shelter is item 21), by any actor.",
        "rules": ["High (3): large-scale distribution of several kinds of goods across the affected areas.",
                  "Medium (2): several kinds or a moderate scale.", "Low (1): little or limited relief.",
                  "None (0): a source says no relief goods were provided.", "--: no information."],
        "look_for": ["relief", "rice", "food", "drinking water", "medicine", "distributed", "tonnes"],
    },
    # ── Actors ──
    "24_gov_actors": {
        "kind": "list", "column": "govtactors (+ military, police, civildef)", "treatment": "list",
        "answer_format": "a list, one entry per government actor",
        "definition": "Actors of {COUNTRY}'s own government (any level) that responded: national government, president/"
                      "prime minister's office, ministries and departments, district and municipal administrations, "
                      "the armed forces, police and paramilitary forces, civil defence and the national "
                      "disaster-management body, state-owned agencies.",
        "rules": ["One entry per actor, with a standard name (e.g. 'Bangladesh Army', 'Ministry of Disaster Management "
                  "and Relief'); add the person after a dash if named ('Ministry of Relief and Rehabilitation – "
                  "Minister Kazi Feroz Rashid').",
                  "List each military branch separately (Army, Navy, Air Force) and name police/paramilitary forces "
                  "(the table counts military, police and civil defence from these names).",
                  "Foreign governments go to item 28, not here."],
        "look_for": ["army", "navy", "air force", "ministry", "district administration", "police", "government"],
    },
    "25_officials_visited": {
        "kind": "list", "column": "leaders", "treatment": "list",
        "answer_format": "a list, one entry per person: title and name",
        "definition": "Leaders or other high-ranking officials who visited the affected area (heads of state or "
                      "government, ministers, senior officials; foreign leaders and heads of international agencies "
                      "who visited are included, as RAs have done).",
        "rules": ["Only people reported as visiting or touring the affected area, not people who only made statements."],
        "look_for": ["visited", "toured", "inspected", "aerial survey", "flew over"],
    },
    "26_ngo_actors": {
        "kind": "list", "column": "ngos", "treatment": "list",
        "answer_format": "a list, one entry per NGO",
        "definition": "Non-governmental organisations (domestic and international) that responded, including Red Cross "
                      "and Red Crescent bodies (IFRC, ICRC, national societies such as the {COUNTRY} Red Crescent), "
                      "charities, religious and community organisations.",
        "rules": ["UN agencies and development banks are IOs (27); government aid agencies are states (28)."],
        "look_for": ["Red Crescent", "Red Cross", "Oxfam", "CARE", "BRAC", "Save the Children", "charity", "NGO"],
    },
    "27_io_actors": {
        "kind": "list", "column": "igos", "treatment": "list",
        "answer_format": "a list, one entry per international organisation",
        "definition": "International organisations (regional and global) that responded: UN agencies and offices "
                      "(WFP, UNICEF, WHO, UNDP, UNHCR, IOM, OCHA/DHA/UNDRO), international development banks (World "
                      "Bank, Asian Development Bank, Islamic Development Bank), regional bodies (European Union/"
                      "Commission/ECHO, SAARC, ASEAN), OPEC Fund.",
        "rules": ["List the specific agency when named ('World Food Programme', not just 'United Nations')."],
        "look_for": ["United Nations", "UNICEF", "World Food Programme", "World Bank", "Asian Development Bank", "European Union"],
    },
    "28_other_states": {
        "kind": "list", "column": "states (+ COW codes)", "treatment": "list",
        "answer_format": "a list, one entry per state",
        "definition": "Other states (foreign governments) that responded with aid, personnel or equipment. A state's aid "
                      "agency or state-owned development bank counts as that state: write the state with the agency "
                      "in brackets ('United States (USAID)', 'Japan (JICA)', 'United Kingdom (DFID)').",
        "rules": ["One entry per state; do not list the same state twice.", "Never list {COUNTRY} itself."],
        "look_for": ["government of", "embassy", "USAID", "pledged", "donated", "sent", "aid from"],
    },
    "29_aid_by_actor": {
        "kind": "list", "column": "(Codesheet_Fields only)", "treatment": "list",
        "answer_format": "a list: 'Actor – what they gave or did (amounts, units, dates)'",
        "definition": "What each responding actor contributed: money, goods, personnel, equipment, services.",
        "rules": ["One entry per actor and contribution as RAs write them, e.g. 'Japan – $13 million for medicines, "
                  "tents and water purification'.", "Copy amounts and units as reported."],
        "look_for": ["million", "tons", "tonnes", "helicopters", "pledged", "donated", "grant", "loan"],
    },
    # ── Regulation ──
    "30_gov_requested_outside_aid": {
        "kind": "yesno", "column": "requestaid", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government of {COUNTRY} request outside (international) aid or assistance?",
        "rules": ["Yes (1): a source reports a request or appeal by the government.",
                  "No (0): a source says the government did not request or declined outside aid.", "--: no information."],
        "look_for": ["appealed", "requested assistance", "sought international", "did not seek", "declined aid"],
    },
    "31_gov_regulated_outside_aid": {
        "kind": "yesno", "column": "restrictaid", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government regulate outside aid or restrict outside funding (rules on who may deliver aid, "
                      "refusals, channelling all aid through the government, restrictions on foreign workers)?",
        "rules": ["Yes (1): a source reports such regulation or restriction.",
                  "No (0): a source says aid was not restricted or was freely allowed.", "--: no information."],
        "look_for": ["restricted", "refused aid", "channelled through", "permission", "barred", "rejected offer"],
    },
    "32_gov_response_failure": {
        "kind": "yesno", "column": "responsefailure", "treatment": "judgment", "answer_format": YESNO,
        "definition": "Failure of the government (at any level) to respond to the disaster: evidence of intentional "
                      "neglect — reports that the government is doing nothing and/or is actively ignoring or "
                      "obstructing relief efforts.",
        "rules": ["Yes (1): sources (news, OCHA reports, others) report that the government did nothing, neglected "
                  "victims or ignored relief efforts. Criticism by the political opposition alone is not enough: "
                  "it needs reporting of actual neglect.",
                  "No (0): the sources show the government responding (relief, rescue, evacuation) and none report "
                  "intentional neglect.",
                  "--: nothing in the sources about the government's response."],
        "look_for": ["failed to", "no relief has reached", "neglect", "abandoned", "criticised the government", "slow response"],
    },
    # ── Coordination ──
    "33_gov_outside_coordination_level": {
        "kind": "level", "column": "coordinationlevel", "treatment": "judgment", "answer_format": LEVEL,
        "definition": "Level of coordination between the government and outside aid actors (NGOs, IOs, other states).",
        "rules": ["High (3): joint planning or operations, government-led coordination bodies working with donors "
                  "and agencies, regular joint meetings.", "Medium (2): some cooperation or joint activity.",
                  "Low (1): minimal or ad hoc contact.", "None (0): a source says there was no coordination or that "
                  "the government refused to work with outside actors.", "--: no information."],
        "look_for": ["coordination", "in cooperation with", "jointly", "together with the government", "worked with"],
    },
    "34_gov_coordination_of_aid_actors": {
        "kind": "level", "column": "govtcoordination", "treatment": "judgment", "answer_format": LEVEL,
        "definition": "How far the government directed and coordinated the aid actors (assigning areas, channelling "
                      "and allocating aid, chairing coordination committees).",
        "rules": ["High (3): the government clearly led and organised the relief actors.",
                  "Medium (2): some government direction.", "Low (1): little government direction.",
                  "None (0): a source says the government did not coordinate.", "--: no information."],
        "look_for": ["coordination committee", "directed", "assigned", "relief coordination", "control room"],
    },
    "35_gov_led_meetings": {
        "kind": "yesno", "column": "govtngomeetings", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government lead meetings with aid actors (donors, NGOs, UN agencies)?",
        "rules": ["Yes (1): a source reports such a meeting chaired or called by government officials.",
                  "No (0): a source says no such meetings were held.", "--: no information."],
        "look_for": ["met with donors", "meeting", "briefed diplomats", "chaired", "donor conference"],
    },
    # ── Relocation ──
    "36_temporary_evacuations": {
        "kind": "yesno", "column": "tempevac", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government temporarily evacuate people from affected (or threatened) areas?",
        "rules": ["Yes (1): a source reports government (incl. army, local officials, CPP volunteers acting on "
                  "government orders) evacuating or moving people to safety.",
                  "No (0): a source says no evacuation was ordered or carried out.", "--: no information."],
        "look_for": ["evacuated", "evacuation", "moved to safety", "rescued", "shifted to shelters"],
    },
    "37_permanent_relocation": {
        "kind": "yesno", "column": "permevac", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government permanently relocate people from the affected areas (resettlement)?",
        "rules": ["Yes (1): a source reports permanent resettlement or relocation by the government.",
                  "No (0): a source says people were not relocated / returned home.", "--: no information."],
        "look_for": ["resettle", "relocate", "rehabilitation villages", "new homes", "permanently"],
    },
    # ── Restrictions ──
    "38_movement_restrictions": {
        "kind": "yesno", "column": "moverestrict", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government restrict people's movement near the disaster-affected area (curfews, "
                      "cordons, closed roads or areas, bans on boats or travel)?",
        "rules": ["Yes (1): a source reports such restrictions.", "No (0): a source says there were none.",
                  "--: no information."],
        "look_for": ["curfew", "cordoned", "banned", "closed to", "restricted movement", "prohibited"],
    },
    "39_return_home_restrictions": {
        "kind": "yesno", "column": "returnrestrict", "treatment": "yes/no event", "answer_format": YESNO,
        "definition": "Did the government restrict affected people from returning home?",
        "rules": ["Yes (1): a source reports people being prevented or told not to return.",
                  "No (0): a source says people were allowed or encouraged to return.", "--: no information."],
        "look_for": ["not allowed to return", "return home", "barred from returning", "went back home"],
    },
    # ── Reconstruction ──
    "40_reconstruction_resources_level": {
        "kind": "level", "column": "reconstresources", "treatment": "judgment", "answer_format": LEVEL,
        "definition": "Government resources committed to reconstruction of the disaster area (rebuilding houses, "
                      "roads, embankments; rehabilitation programmes; reconstruction budgets).",
        "rules": ["High (3): major national reconstruction programmes or large budgets.",
                  "Medium (2): some reconstruction funding or programmes.", "Low (1): little.",
                  "None (0): a source says the government committed nothing.", "--: no information."],
        "look_for": ["reconstruction", "rehabilitation", "rebuild", "repair", "allocated", "budget"],
    },
    "41_reconstruction_funding_level": {
        "kind": "text", "column": "reconstlevel", "treatment": "extraction",
        "answer_format": "national | regional | local (or a combination, e.g. 'national, local') | --",
        "definition": "Which level of government funded reconstruction.",
        "rules": ["From the sources about reconstruction money; '--' if none."],
        "look_for": ["reconstruction fund", "allocated", "local government", "district", "national budget"],
    },
}

# grouped coding calls (one call per group)
CODING_GROUPS = [
    ("EM-DAT checks and description", ["01_disaster_dates", "10_total_deaths", "11_total_affected",
                                       "14_appeal_intl_assistance", "15_declaration_of_disaster", "05_brief_description"]),
    ("Information, shelters, tourism, relief goods", ["20_gov_info_level", "21_shelters_provided", "22_tourist_area",
                                                      "23_relief_goods_level"]),
    ("Actors", ["24_gov_actors", "25_officials_visited", "26_ngo_actors", "27_io_actors", "28_other_states",
                "29_aid_by_actor"]),
    ("Regulation", ["30_gov_requested_outside_aid", "31_gov_regulated_outside_aid", "32_gov_response_failure"]),
    ("Coordination", ["33_gov_outside_coordination_level", "34_gov_coordination_of_aid_actors", "35_gov_led_meetings"]),
    ("Relocation and restrictions", ["36_temporary_evacuations", "37_permanent_relocation",
                                     "38_movement_restrictions", "39_return_home_restrictions"]),
    ("Reconstruction", ["40_reconstruction_resources_level", "41_reconstruction_funding_level"]),
]
CODED_KEYS = [k for _, ks in CODING_GROUPS for k in ks]

GENERAL_RULES = """\
Scope. Code the response to THIS disaster in {COUNTRY} only: by the government of {COUNTRY} (any level) and by outside
actors, from the onset through reconstruction. Ignore other disasters (earlier or later events, floods in neighbouring
countries' states, unrelated news) and, for disasters that hit several countries, the other countries.

Evidence. Every answer rests on quotes from the sources, cited by their source_id. A quote is copied exactly as it
appears on its page. Weigh independent sources: several reports of the same wire story are one source.

Missing versus No. "--" (missing, -9) means there is no evidence about the item after reading the event's documents.
"No (0)" requires a piece of evidence saying the activity did NOT happen (for response failure: evidence that the
government was responding and no report of intentional neglect). Never answer "No (0)" only because nothing was found.

Answers are written the way RAs write them: "Yes (1)", "No (0)", "High (3)", "Medium (2)", "Low (1)", "None (0)", "--";
lists hold one entry per actor. Counting and numeric coding are done later by the lab's table builder.

Actor categories. {COUNTRY}'s own government bodies (all levels, incl. military and police) are government actors (24).
NGOs (26) include Red Cross and Red Crescent bodies. IOs (27) are UN agencies and international development banks and
regional organisations. Foreign governments, their aid agencies and state development banks are other states (28).
Use standard names and acronyms you know for {COUNTRY}'s institutions."""

# country-specific hints (names and acronyms); other countries rely on the model's own knowledge
COUNTRY_HINTS = {
    "Bangladesh": (
        "Government bodies of Bangladesh, with former names: Ministry of Disaster Management and Relief (MoDMR; "
        "earlier Ministry of Relief and Rehabilitation, Ministry of Food and Disaster Management), Department of "
        "Disaster Management (DDM, from 2012; earlier Disaster Management Bureau, DMB), Directorate of Relief and "
        "Rehabilitation, Bangladesh Water Development Board (BWDB), Flood Forecasting and Warning Centre, "
        "Bangladesh Meteorological Department, Fire Service and Civil Defence (FSCD), Cyclone Preparedness "
        "Programme (CPP, run jointly with the Bangladesh Red Crescent Society), Bangladesh Army, Navy and Air "
        "Force, Armed Forces Division, Bangladesh Rifles (BDR, now Border Guard Bangladesh, BGB), Bangladesh "
        "Police, Rapid Action Battalion (RAB), Ansar and VDP, deputy commissioners and district administrations, "
        "upazila (thana) administrations, city corporations and municipalities (pourashava). "
        "NGOs often active: Bangladesh Red Crescent Society (BDRCS), BRAC, Grameen, Proshika, Caritas Bangladesh, "
        "CARE, Oxfam, Save the Children, World Vision, Islamic Relief, Muslim Aid."),
}


def _fmt(s: str, country: str) -> str:
    return s.replace("{COUNTRY}", country)


def variable_block(key: str, country: str, full: bool = True) -> str:
    """Codebook text for one item."""
    f, v = FIELD[key], VARIABLES[key]
    head = f"[{key}] {f['label']}  (answer: {v.get('answer_format', '')})"
    if not full:
        return head + "\n  " + _fmt(v.get("definition", ""), country)
    lines = [head, "  Definition: " + _fmt(v.get("definition", ""), country)]
    lines += ["  - " + _fmt(r, country) for r in v.get("rules", [])]
    return "\n".join(lines)


def codebook_text(country: str, keys=None, full: bool = True) -> str:
    keys = keys or CODED_KEYS
    parts = [_fmt(GENERAL_RULES, country)]
    if COUNTRY_HINTS.get(country):
        parts.append(COUNTRY_HINTS[country])
    parts.append("Items:\n" + "\n".join(variable_block(k, country, full) for k in keys))
    return "\n\n".join(parts)


def codebook_markdown(country: str) -> str:
    """A readable copy of codebook v1 for the lab to review."""
    out = [f"# DMV codebook {CODEBOOK_VERSION} (AI coding) — {country}", "", _fmt(GENERAL_RULES, country), ""]
    if COUNTRY_HINTS.get(country):
        out += ["**Country hints.** " + COUNTRY_HINTS[country], ""]
    for group, keys in CODING_GROUPS:
        out += [f"## {group}", ""]
        for k in keys:
            f, v = FIELD[k], VARIABLES[k]
            out += [f"### {k} — {f['label']}", f"*Excel column:* {v.get('column')} · *treatment:* {v.get('treatment')} · "
                    f"*answer:* {v.get('answer_format')}", "", _fmt(v.get("definition", ""), country), ""]
            out += [f"- {_fmt(r, country)}" for r in v.get("rules", [])] + [""]
    return "\n".join(out)


COW_CODES = {"Bangladesh": 771, "Peru": 135, "Philippines": 840, "India": 750, "Nepal": 790, "Pakistan": 770}
