#!/usr/bin/env python3
"""Fill 'Synonym_through_countries' in the 'Final Table' of AFP_Countries_Variables.xlsx.

What it does
------------
* 'Final Table' (column A) is the master list of AFP variables (the AFRO MDB variables).
* 'Variable Working sheet' lists every variable name found in the countries' MDB files
  (French, English, Portuguese, Spanish, typos, legacy names) with a 1 per country that uses it.
* A name that is in the working sheet but NOT in the master list is a country-specific
  name.  When it means the same thing as a master variable it is a synonym.
* The pairs below (SYNONYMS) were decided by reading the names, the working-sheet
  description/comment columns and the option lists.  Confidence:
    High    - same meaning, only the language, spelling, typo or suffix differs
    Medium  - same concept but a different shape (e.g. one site-specific yes/no per body part,
              a type-of-notifier instead of the notifier, a regional committee classification)
    Cand.   - a possible match that is NOT written to the Final Table (listed in the review sheet)
* High and Medium synonyms are written to 'Final Table' column B (header
  'Synonym_through_countries'), separated by '; ', and column C ('Countries_reporting_synonym')
  gives, for each of those synonyms, the countries whose MDB uses that name, e.g.
  'Typedecas (CHA); ...'.  Anything already typed in column B
  by the owner (for example 'Airesante' on NearestHealthfacility) is kept.
* A sheet 'data_dictionary' is built for the master list: label, options, data type and category
  taken from the working sheet (comment or category as typed there), the countries that report the master name itself, the synonyms
  of column B, and a status ('Documented' or 'To describe' when the working sheet has no
  description).
* A new sheet 'Synonym review' lists every country-specific name with its countries, its
  matched master variable, the confidence and a note, plus the names with no match.

The original workbook is never modified: the result is saved under a new name.

Usage
-----
    python build_synonyms.py [input.xlsx] [output.xlsx]
"""
import sys
from collections import defaultdict
from pathlib import Path

import openpyxl
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

HERE = Path(__file__).resolve().parent
SRC = Path(sys.argv[1]) if len(sys.argv) > 1 else HERE / "AFP_Countries_Variables.xlsx"
DST = Path(sys.argv[2]) if len(sys.argv) > 2 else HERE / "AFP_Countries_Variables_with_synonyms_v3.xlsx"

HEADER = "Synonym_through_countries"
HEADER_C = "Countries_reporting_synonym"
H, M, C = "High", "Medium", "Candidate"

# (country variable, master variable, confidence, note)
SYNONYMS = [
    # --- clinical / classification -----------------------------------------------------
    ("Typedecas", "Casecontact", H, "FR 'type de cas' (case or contact)"),
    ("ParaSensDouleur", "Sensitivetopain", H, "FR paralysed limb sensitive to pain"),
    ("Membressensiblesdou", "Sensitivetopain", H, "FR 'membres sensibles à la douleur'"),
    ("ParalzedLimbssensitivetopain", "Sensitivetopain", H, "EN, typo in 'Paralyzed'"),
    ("Injection_IM", "InjectionbeforeOnset", H, "FR/EN intramuscular injection before onset"),
    ("NotiondinjectionIM", "InjectionbeforeOnset", H, "FR 'notion d'injection IM'"),
    ("wasthereanyinjectionjustbeforeonset", "InjectionbeforeOnset", H, "EN question text"),
    ("Site_Droit", "InjectionRsite", H, "FR right injection site"),
    ("Site_Gauche", "InjectionLsite", H, "FR left injection site"),
    ("Rightthigh", "InjectionRsite", M, "site-specific yes/no, right side"),
    ("Rightleg", "InjectionRsite", M, "site-specific yes/no, right side"),
    ("RightButtocks", "InjectionRsite", M, "site-specific yes/no, right side"),
    ("Rightarm", "InjectionRsite", M, "site-specific yes/no, right side"),
    ("Rightforarm", "InjectionRsite", M, "site-specific yes/no, right side"),
    ("Leftthigh", "InjectionLsite", M, "site-specific yes/no, left side"),
    ("Leftleg", "InjectionLsite", M, "site-specific yes/no, left side"),
    ("Leftbuttocks", "InjectionLsite", M, "site-specific yes/no, left side"),
    ("Leftarm", "InjectionLsite", M, "site-specific yes/no, left side"),
    ("Leftforearm", "InjectionLsite", M, "site-specific yes/no, left side"),
    ("BD", "InjectionRsite", M, "FR 'bras droit', site-specific, right side"),
    ("AVANTBD", "InjectionRsite", M, "FR 'avant-bras droit', site-specific, right side"),
    ("FESSE_D", "InjectionRsite", M, "FR 'fesse droite', site-specific, right side"),
    ("CUISSE_D", "InjectionRsite", M, "FR 'cuisse droite', site-specific, right side"),
    ("JAMBE_D", "InjectionRsite", M, "FR 'jambe droite', site-specific, right side"),
    ("BG", "InjectionLsite", M, "FR 'bras gauche', site-specific, left side"),
    ("AVANTBG", "InjectionLsite", M, "FR 'avant-bras gauche', site-specific, left side"),
    ("FESSE_G", "InjectionLsite", M, "FR 'fesse gauche', site-specific, left side"),
    ("CUISSE_G", "InjectionLsite", M, "FR 'cuisse gauche', site-specific, left side"),
    ("JAMBE_G", "InjectionLsite", M, "FR 'jambe gauche', site-specific, left side"),
    ("Disganostiqueprobable", "Provisionaldiagnosis", H, "FR 'diagnostic probable' (working-sheet comment: Provisional Diagnosis)"),
    ("Diagnostic_Probable", "Provisionaldiagnosis", H, "FR 'diagnostic probable'"),
    ("DiagProbable", "Provisionaldiagnosis", H, "FR 'diagnostic probable'"),
    ("DIAGNOSTICPROB", "Provisionaldiagnosis", H, "FR 'diagnostic probable'"),
    ("TentativeDiagnosis", "Provisionaldiagnosis", H, "EN tentative = provisional"),
    ("Provisionaldiagnosis1", "Provisionaldiagnosis", H, "EN, numbered duplicate"),
    ("Diagnosticcliniqueducas", "Provisionaldiagnosis", M, "FR clinical diagnosis of the case"),
    ("Diagnostic", "Provisionaldiagnosis", M, "FR 'diagnostic' (no qualifier)"),
    ("Diagnosis", "Provisionaldiagnosis", M, "EN 'diagnosis' (no qualifier)"),
    ("OLDDIAGNOSTIC", "Provisionaldiagnosis", M, "legacy FR diagnostic"),
    ("DiagnosticCNEP", "FinalClassification", M, "FR national expert committee (CNEP) diagnosis; working-sheet comment: check the final diagnosis"),
    ("PECCLASSIFICATION", "FinalClassification", M, "EN polio expert committee (PEC) classification"),
    ("AfterInvestigationTrueAFP1", "AfterInvestigationTrueAFP", H, "numbered duplicate"),
    ("CaseVerifiedasAFP", "AfterInvestigationTrueAFP", M, "EN case verified as AFP"),
    ("PFAValidé", "AfterInvestigationTrueAFP", M, "FR 'PFA validée' (AFP validated)"),
    ("PFAValide", "AfterInvestigationTrueAFP", M, "FR 'PFA validée' (AFP validated), no accent"),
    # --- person / location -------------------------------------------------------------
    ("Airesanté", "NearestHealthfacility", H, "FR health area; already typed by the owner in the Final Table"),
    ("Distict1", "District", H, "typo of District"),
    ("Districtderésidence", "District", M, "FR district of residence"),
    ("Region", "Province", M, "first administrative level in Uganda"),
    ("DistrictID", "Districtcode", M, "district identifier"),
    ("DistrictCaseID", "CaseNumber", M, "case identifier within the district"),
    ("ANNEE", "Yronset", M, "FR year (of onset)"),
    ("year", "Yronset", M, "EN year (of onset)"),
    ("Typenotifier", "NotifiedBy", M, "type of notifier"),
    ("ReportedBYType", "NotifiedBy", M, "type of reporter"),
    # --- travel history ----------------------------------------------------------------
    ("Place_1", "Place1", H, "separator added"),
    ("Place_2", "Place2", H, "separator added"),
    ("ENDROIT1", "Place1", H, "FR 'endroit' = place"),
    ("ENDROIT2", "Place2", H, "FR 'endroit' = place"),
    ("Dure_MoisPlace1", "Durationinmonths", H, "FR duration in months, place 1"),
    ("Dure_JourPlace1", "Durationindays", H, "FR duration in days, place 1"),
    ("Dure_MoisPlace2", "Durationinmonths2", H, "FR duration in months, place 2"),
    ("Dure_JourPlace2", "Durationindays2", H, "FR duration in days, place 2"),
    ("Duree_Endrt_1_enmois", "Durationinmonths", H, "FR duration in months, place 1"),
    ("Durée_Endrt1_enjours", "Durationindays", H, "FR duration in days, place 1"),
    ("Duree_Endrt2_enmois", "Durationinmonths2", H, "FR duration in months, place 2"),
    ("Duree_Endt2_enjours", "Durationindays2", H, "FR duration in days, place 2"),
    # --- contact investigation ---------------------------------------------------------
    ("RaisonForContactStoolCollected", "ReasonForConactStool", H, "spelling (master has a typo)"),
    ("Datedinvestigation", "DateCaseinvestigated", H, "FR date of investigation"),
    # --- vaccination history -----------------------------------------------------------
    ("Sourcedinformationsurlavaccinat", "SourceofRIVaccInfo", H, "FR source of vaccination information (truncated name)"),
    ("Sourcedinformationsurlavaccination", "SourceofRIVaccInfo", H, "FR source of vaccination information"),
    ("SourceofVaccinationinformation", "SourceofRIVaccInfo", H, "EN"),
    ("SourceofRIvacInfo", "SourceofRIVaccInfo", H, "spelling"),
    ("SOURCE_RI", "SourceofRIVaccInfo", H, "FR/EN source of RI information"),
    ("SourceofRIvaccinationinformatio", "SourceofRIVaccInfo", H, "EN (truncated name)"),
    ("DateLastIPVdosesRISIA", "DatelastIPVdoseRISIA", H, "spelling"),
    ("DatelastIPVdoserecivedthroughSI", "DatelastIPVdoseSIA", H, "EN received through SIA (truncated name)"),
    ("DatelastIPVdosereceivedthroughS", "DatelastIPVdoseSIA", H, "EN received through SIA (truncated name)"),
    ("DatalastIPVdosesSIA", "DatelastIPVdoseSIA", H, "typo 'Data'"),
    ("DateoflastOPVdoserecievedthroug", "DatelastOPVdoseSIA", H, "EN received through SIA (truncated name)"),
    ("DateoflastOPVdosereceivedthroug", "DatelastOPVdoseSIA", H, "EN received through SIA (truncated name)"),
    ("DateoflastOPVdoseSIA", "DatelastOPVdoseSIA", H, "word order"),
    ("DateoflastOPVdosSIA", "DatelastOPVdoseSIA", H, "typo"),
    ("DatedernièredoseVPOlorsdesAVS", "DatelastOPVdoseSIA", H, "FR VPO = OPV, AVS = SIA"),
    ("TotalIPVdosesreceivedthroughRI", "TotalIPVdosesRI", H, "EN"),
    ("TotalIPVdosesreceivedthroughSIA", "TotalIPVdosesSIA", H, "EN"),
    ("TotalIPVdosesIA", "TotalIPVdosesSIA", H, "typo (SIA)"),
    ("TotalOPVdosesreceivedthroughRI", "TotalOPVdosesRI", H, "EN"),
    ("TotalOPVdosesreceivedthroughSIA", "TotalOPVdosesSIA", H, "EN"),
    ("TotaldosesdeVPOreçuesenRI", "TotalOPVdosesRI", H, "FR VPO = OPV, RI = routine"),
    ("TotaldosesVPOreçueslorsdesAVS", "TotalOPVdosesSIA", H, "FR VPO = OPV, AVS = SIA"),
    ("DosesVPO_Routine", "TotalOPVdosesRI", M, "FR OPV doses, routine"),
    ("DosesVPO_AVS", "TotalOPVdosesSIA", M, "FR OPV doses, SIA (AVS)"),
    ("VPIRoutine", "TotalIPVdosesRI", M, "FR VPI = IPV, routine"),
    ("DateVPI", "DatelastIPVdoseRISIA", M, "FR date of IPV dose"),
    ("TotalbOPVmOVPdosesSIA", "TotalbOPVmOPVdosesSIA", H, "typo OVP"),
    ("TotalbOPVmOPVnOPVSIA", "TotalbOPVmOPVdosesSIA", M, "includes nOPV"),
    ("TotalbOPVmOPVnOPVRI", "TotalbOPVmOPVdosesRI", M, "includes nOPV"),
    ("TotalPolio", "TotalPoliodoses", H, "short name"),
    # --- laboratory --------------------------------------------------------------------
    ("Npent", "Rnpent", H, "result of non-polio enterovirus, 'R' prefix dropped"),
    ("DateStoolSentToNatLevel", "DateSpeciSenttoNatLevel", H, "stool = specimen"),
    ("DateStoolRecbyNatLevel", "DateSpecReceviedNatLevel", H, "stool = specimen"),
    ("DateItdResultSentbyReglabtoNatEPI", "DateItdResultsentbyreglab", H, "same event, recipient added"),
    ("DateSentStoolPREBLabo", "DateStoolSentolab", M, "FR date stool sent to the lab (PREB)"),
    ("DatedexpedselleslaboInter_Pays", "DateStoolSentolab", M, "FR date of dispatch of stools to the inter-country lab"),
    ("SL1", "V1", M, "Sabin-like type 1"),
    ("SL2", "V2", M, "Sabin-like type 2"),
    ("SL3", "V3", M, "Sabin-like type 3"),
    ("SL_3", "V3", M, "Sabin-like type 3"),
    ("V31", "V3", M, "duplicate of V3 (suffix 1)"),
    # --- system ------------------------------------------------------------------------
    ("UniqueKey1", "UniqueKey", H, "numbered duplicate"),
    # --- candidates: possible, not written to the Final Table ---------------------------
    ("DateReceivedRegional", "DateSpecReceviedNatLevel", C, "date received at regional level; specimen or notification not clear"),
    ("Nameofreportingfacility", "NearestHealthfacility", C, "reporting facility is not always the nearest facility"),
    ("Specimenonice", "StoolCondition", C, "specimen kept on ice, a part of the stool condition"),
    ("NMCNumber", "EpidNumber", C, "case number of unknown origin; to confirm with SOA"),
    ("PersDetect", "NotifiedBy", C, "person who detected the case"),
    ("Personnedetectant", "NotifiedBy", C, "person who detected the case"),
    ("Excludedoseatbirth", "DateDoseatBirth", C, "related to the birth dose, not the date"),
    ("Datedernieredosereçueenroutine", "If4DateOflast", C, "date of last routine dose; master asks it only when 4+ doses"),
    ("TentativeDiagnosisSpecify", "Provisionaldiagnosis", C, "free text that specifies the diagnosis"),
    ("Temperature", "FeverAtOnset", C, "measured value, master variable is yes/no"),
    ("Casvalidé", "AfterInvestigationTrueAFP", C, "case validated by a committee, not the true AFP flag"),
    ("Casvalide", "AfterInvestigationTrueAFP", C, "case validated by a committee, not the true AFP flag"),
    ("Verified", "AfterInvestigationTrueAFP", C, "case verified, not the true AFP flag"),
]


def main():
    wb = openpyxl.load_workbook(SRC)
    work = wb["Variable Working sheet"]
    final = wb["Final Table"]

    # ---- read the working sheet ----------------------------------------------------
    hdr = [c.value for c in work[1]]
    ctry_cols = [(i, h) for i, h in enumerate(hdr) if h and 1 <= i <= hdr.index("AFRO") - 1]
    comment_col = hdr.index("Comments")
    desc_col = hdr.index("Description")
    info = {}
    for row in work.iter_rows(min_row=2, values_only=True):
        name = row[0]
        if not name or name == "Grand Total":
            continue
        info[name] = {
            "countries": [h for i, h in ctry_cols if row[i] == 1],
            "comment": row[comment_col],
            "desc": row[desc_col],
            "options": row[hdr.index("Options")],
            "dtype": row[hdr.index("Datatype")],
        }

    master = [r[0].value for r in final.iter_rows(min_row=2, max_col=1) if r[0].value]
    master_set = set(master)
    country_only = [n for n in info if n not in master_set]

    # ---- validate the pairs ----------------------------------------------------------
    seen = set()
    for var, mv, conf, _ in SYNONYMS:
        if var not in info:
            sys.exit(f"ERROR: '{var}' is not in the Variable Working sheet")
        if var in master_set:
            sys.exit(f"ERROR: '{var}' is already a master variable")
        if mv not in master_set:
            sys.exit(f"ERROR: master variable '{mv}' is not in the Final Table")
        if (var, mv) in seen:
            sys.exit(f"ERROR: duplicate pair {var} -> {mv}")
        seen.add((var, mv))

    # ---- Final Table column B -----------------------------------------------------------
    by_master = defaultdict(lambda: {H: [], M: []})
    for var, mv, conf, _ in SYNONYMS:
        if conf in (H, M):
            by_master[mv][conf].append(var)

    old_b = {}
    for r in range(2, final.max_row + 1):
        v = final.cell(r, 2).value
        if v:
            old_b[final.cell(r, 1).value] = [x.strip() for x in str(v).replace(",", ";").split(";") if x.strip()]

    final.cell(1, 2).value = HEADER
    head = final.cell(1, 1)
    final.cell(1, 2)._style = head._style          # same look as the 'AFRO' header
    final.column_dimensions["B"].width = 70
    final.cell(1, 3).value = HEADER_C
    final.cell(1, 3)._style = head._style
    final.column_dimensions["C"].width = 90
    n_filled = 0
    for r in range(2, final.max_row + 1):
        mv = final.cell(r, 1).value
        names = sorted(by_master[mv][H], key=str.lower) + sorted(by_master[mv][M], key=str.lower)
        for extra in old_b.get(mv, []):          # keep what the owner typed
            if extra not in names:
                names.insert(0, extra)
        cell = final.cell(r, 2)
        cell.value = "; ".join(names) if names else None
        cell.alignment = Alignment(wrap_text=True, vertical="top")
        n_filled += bool(names)
        # column C: for every synonym, the countries whose MDB uses that name
        parts = []
        for nm in names:
            cs = info.get(nm, {}).get("countries") or []
            parts.append(f"{nm} ({', '.join(cs)})" if cs else f"{nm} (no country flag in the working sheet)")
        ccell = final.cell(r, 3)
        ccell.value = "; ".join(parts) if parts else None
        ccell.alignment = Alignment(wrap_text=True, vertical="top")


    # ---- data dictionary of the master list ---------------------------------------------------
    if "data_dictionary" in wb.sheetnames:
        del wb["data_dictionary"]
    dd = wb.create_sheet("data_dictionary", index=wb.sheetnames.index("Final Table") + 1)
    dd.append(["Master_variable", "Description", "Options", "Data_type", "Comment_or_category",
               "Countries_using_master_name (n)", "Countries_using_master_name",
               "Synonym_through_countries", "Status"])
    final_b = {final.cell(r, 1).value: final.cell(r, 2).value for r in range(2, final.max_row + 1)}
    for mv in master:
        i = info[mv]
        desc, opts, comment = i["desc"], i["options"], i["comment"]
        category = comment if comment and str(comment).strip().lower() != "ignore" else None
        if desc:
            status = "Documented"
        elif comment and str(comment).strip().lower() == "ignore":
            status = "Marked Ignore in the working sheet"
        else:
            status = "To describe"
        dd.append([mv, desc, opts, i["dtype"], category, len(i["countries"]),
                   ", ".join(i["countries"]), final_b.get(mv), status])
    for c in dd[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFFF00")
        c.alignment = Alignment(wrap_text=True, vertical="top")
    for col, w in zip("ABCDEFGHI", (30, 42, 32, 12, 22, 14, 60, 60, 30)):
        dd.column_dimensions[col].width = w
    for row in dd.iter_rows(min_row=2):
        for c in row:
            c.alignment = Alignment(wrap_text=True, vertical="top")
    dd.freeze_panes = "B2"
    dd.auto_filter.ref = dd.dimensions

    # ---- review sheet -----------------------------------------------------------------
    if "Synonym review" in wb.sheetnames:
        del wb["Synonym review"]
    rev = wb.create_sheet("Synonym review")
    rev.append(["Country variable", "Countries using it", "Working-sheet comment",
                "Master variable (Final Table)", "Confidence", "Status", "Note"])
    pair = {v: (mv, c, n) for v, mv, c, n in SYNONYMS}
    rows = []
    for name in country_only:
        i = info[name]
        mv, conf, note = pair.get(name, ("", "", ""))
        if conf in (H, M):
            status = "Written to Final Table"
        elif conf == C:
            status = "Candidate, not written"
        else:
            status = "No master match"
        rows.append((status, mv or "~", name, [name, ", ".join(i["countries"]), i["comment"] or "", mv, conf, status, note]))
    order = {"Written to Final Table": 0, "Candidate, not written": 1, "No master match": 2}
    for _, _, _, r in sorted(rows, key=lambda x: (order[x[0]], x[1].lower(), x[2].lower())):
        rev.append(r)
    for c in rev[1]:
        c.font = Font(bold=True)
        c.fill = PatternFill("solid", fgColor="FFFF00")
    for col, w in zip("ABCDEFG", (36, 28, 34, 30, 12, 24, 70)):
        rev.column_dimensions[col].width = w
    rev.freeze_panes = "A2"
    rev.auto_filter.ref = rev.dimensions

    wb.save(DST)
    n_h = sum(1 for s in SYNONYMS if s[2] == H)
    n_m = sum(1 for s in SYNONYMS if s[2] == M)
    n_c = sum(1 for s in SYNONYMS if s[2] == C)
    print(f"master variables: {len(master)}, with synonyms: {n_filled}")
    print(f"country-specific names: {len(country_only)} -> High {n_h}, Medium {n_m}, "
          f"Candidate {n_c}, no match {len(country_only) - n_h - n_m - n_c}")
    print(f"saved: {DST}")


if __name__ == "__main__":
    main()
