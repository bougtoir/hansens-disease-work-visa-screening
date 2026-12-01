"""Regression test: final outputs must derive from the frozen legal audit input PLUS the versioned rectifications.
Fails if any analysis script reads the pre-rectification input, or if any output matches the unrectified codes
where a rectification changes them. Expected values are recomputed here independently; none are hard-coded."""
import json, re, sys
from pathlib import Path
import pandas as pd
RB = Path(__file__).resolve().parents[1]; ROOT = RB.parent; RES = RB / "05_analysis/results"
F = ["unfit", "visa_permit_refusal_inadmissibility", "entry_denial", "removal_deportation", "work_authorisation_denial_revocation", "appeal", "waiver", "retest"]
CONS = {"unfit": "unfit_certificate_possible", "visa_permit_refusal_inadmissibility": "visa_refusal_inadmissibility", "entry_denial": "entry_denial",
        "removal_deportation": "removal_deportation", "work_authorisation_denial_revocation": "work_authorisation_denial_or_revocation"}
fails = []
def check(ok, msg): (None if ok else fails.append(msg)); print(("PASS " if ok else "FAIL ") + msg)

# 1. Static: only scripts that apply (gate4d) or explicitly compare (gate10, gate11) rectifications may read the raw input.
allowed = {"gate4d_legal_audit.py", "gate10_legal_resolution.py", "gate11_final_numeric_audit.py", "test_legal_rectification_pipeline.py"}  # apply or compare rectifications explicitly
for p in sorted((RB / "scripts").glob("*.py")) + sorted((RB / "08_submission").glob("*.py")) + sorted((ROOT / "r2/manuscript").glob("*.py")):
    if p.name in allowed: continue
    txt = p.read_text(errors="ignore")
    reads = [l for l in txt.splitlines() if "LEGAL_CONSEQUENCE_AUDIT_INPUT" in l and re.search(r"read_csv|open\(|DictReader|Path\(", l)]
    check(not reads, f"{p.name} does not read the pre-rectification legal input")

# 2. Independent re-application of rectifications.
raw = pd.read_csv(RB / "05_analysis/LEGAL_CONSEQUENCE_AUDIT_INPUT.csv", dtype=str).fillna("").set_index("jurisdiction_id")
rx = pd.read_csv(RB / "05_analysis/LEGAL_RECTIFICATIONS_20261119.csv", dtype=str).fillna("")
exp = raw.copy()
for x in rx.itertuples():
    check(raw.at[x.jurisdiction_id, x.field] == x.old_value, f"{x.rectification_id}: old value matches frozen input")
    exp.at[x.jurisdiction_id, x.field] = x.new_value
rect = pd.read_csv(RES / "LEGAL_CONSEQUENCE_AUDIT_RECTIFIED.csv", dtype=str).fillna("").set_index("jurisdiction_id")
check(set(rect.index) == set(raw.index), "rectified matrix covers the same jurisdictions as the frozen input")
check(all((rect.loc[exp.index, c] == exp[c]).all() for c in F + ["evidence_status", "current_validity"]), "rectified matrix equals independent re-application")

dl = lambda df, k: set(df.index[df[k].isin(["D", "L"])])
flips = [k for k in F if dl(raw, k) != dl(exp, k)]
check(len(flips) > 0, f"rectifications change documented membership for: {flips}")

# 3. Counts, jurisdiction-level data, numbers JSON.
cnt = pd.read_csv(RES / "LEGAL_CONSEQUENCE_COUNTS.csv").set_index("consequence")
N = json.load(open(RES / "rebuild_numbers.json"))
ex = pd.read_csv(RES / "EXCLUSION_CONSEQUENCES.csv").set_index("jurisdiction_id")
for k in F:
    check(int(cnt.at[k, "documented"]) == len(dl(exp, k)), f"LEGAL_CONSEQUENCE_COUNTS {k} = rectified ({len(dl(exp, k))})")
    check(N["legal_counts"][k]["documented"] == len(dl(exp, k)), f"rebuild_numbers {k} = rectified")
    if k in flips: check(int(cnt.at[k, "documented"]) != len(dl(raw, k)) or dl(raw, k) != dl(exp, k), f"{k}: output not equal to unrectified membership")
    if k in CONS: check(set(ex.index[ex[CONS[k]].astype(str) == "True"]) == dl(exp, k), f"EXCLUSION_CONSEQUENCES {CONS[k]} membership = rectified")
name = pd.read_csv(RB / "04_validated_master/JURISDICTION_MASTER.csv", dtype=str).set_index("jurisdiction_id")["name"]
for k in CONS:
    got = set(N["legal_lists"][k]["D"] + N["legal_lists"][k]["L"]); check(got == {name[j] for j in dl(exp, k)}, f"legal_lists {k} names = rectified")
for k, c in [("appeal", "appeal_review"), ("waiver", "waiver"), ("retest", "retest")]:
    check(set(N["safeguards_A"][c]) == {name[j] for j in dl(exp, k)}, f"safeguards_A {c} = rectified {k}")

# 4. Table 1 / Figure 4 rows (same generator), manuscript, response, cover letter (when built).
sys.path.insert(0, str(RB / "08_submission")); sys.path.insert(0, str(ROOT / "r2/manuscript"))
try:
    import spec_rebuild as SPR
    rows = SPR.table1_rows(); body = {r[0]: r for r in rows[1:]}
    LAB = {"unfit": "unfit certificate", "visa_permit_refusal_inadmissibility": "visa refusal", "entry_denial": "entry denial", "removal_deportation": "removal", "work_authorisation_denial_revocation": "work authorisation"}
    for j in sorted(raw.index):
        if j in ("J-ARE", "J-BHR", "J-KWT", "J-OMN", "J-QAT"): continue
        r = body["GCC states (n = 6)" if j == "J-SAU" else name[j]]
        for k, lab in LAB.items():
            if j == "J-SAU":
                g = [x for x in ("J-ARE", "J-BHR", "J-KWT", "J-OMN", "J-QAT", "J-SAU") if x in dl(exp, k)]
                cell = [p for p in r[3].split("; ") if p.startswith(lab)]
                check(bool(cell) == bool(g) and (not g or len(g) == 6 or all(name[x] in cell[0] for x in g)), f"Table 1 GCC {k} = rectified")
            else:
                check(any(p.startswith(lab) for p in r[3].split("; ")) == (j in dl(exp, k)), f"Table 1 {name[j]} {k} = rectified")
except Exception as e:
    check(False, f"Table 1 generator check raised {e!r}")

# 5. Evidence-row criterion types must partition the evidence rows using the schema vocabulary only.
sys.path.insert(0, str(RB / "data")); import schema as SCH
def partition_errors(types, ids, enum):
    """Return reconciliation errors for a criterion-type column; empty list when the counts partition the rows."""
    vc = pd.Series(list(types)).value_counts().to_dict(); e = []
    if set(vc) - set(enum): e.append(f"values outside enum: {sorted(set(vc) - set(enum))}")
    if sum(vc.get(k, 0) for k in enum) != len(types): e.append(f"enum counts sum to {sum(vc.get(k, 0) for k in enum)}, rows = {len(types)}")
    if len(set(ids)) != len(ids): e.append("duplicate evidence IDs")
    return e
EN = SCH.ENUMS["criterion_type"]
check(partition_errors(["diagnostic", "behavioral", "administrative_test"], ["a", "b", "c"], EN) == [], "synthetic: valid criterion types reconcile")
check(len(partition_errors(["diagnostic", "administrative-test", "administrative_test"], ["a", "b", "c"], EN)) == 2, "synthetic: hyphen variant is detected (outside enum; sum != total)")
check(len(partition_errors(["diagnostic", ""], ["a", "a"], EN)) == 3, "synthetic: blank type and duplicate ID are detected")
evr = pd.read_csv(RB / "04_validated_master/EVIDENCE_ROWS_ADJUDICATED.csv", dtype=str, keep_default_na=False)
check(partition_errors(evr.criterion_type, evr.evidence_id, EN) == [], f"adjudicated evidence rows: criterion types partition all {len(evr)} rows")
check(N["search"]["evidence_rows"] == len(evr) and N["search"]["criterion"] == evr.criterion_type.value_counts().to_dict() and sum(N["search"]["criterion"].values()) == len(evr),
      "rebuild_numbers criterion counts = evidence rows and sum to the total")
check(N["search"]["evidence_rows_excluded"] == int((evr.applicable_to_pathway == "no").sum()), "rebuild_numbers excluded-row count = adjudicated exclusions")
out = RB / "08_submission/out"
if (out / "PGPH_R2_cleaned.docx").exists():
    from docx import Document
    T = lambda f: "\n".join([p.text for p in Document(out / f).paragraphs] + [c.text for t in Document(out / f).tables for r in t.rows for c in r.cells])
    C = T("PGPH_R2_cleaned.docx")
    m = {k: re.search(re.escape(l) + r" (\d+) \(", C) for k, l in [("unfit", "an unfit or not-cleared result in"), ("visa_permit_refusal_inadmissibility", "visa or residence-permit refusal or inadmissibility in"),
         ("entry_denial", "entry denial in"), ("removal_deportation", "removal, deportation or repatriation in"), ("work_authorisation_denial_revocation", "denial or revocation of work authorisation in")]}
    for k, v in m.items(): check(v is not None and int(v[1]) == len(dl(exp, k)), f"manuscript Results {k} = rectified")
    ab = re.search(r"stated visa refusal or inadmissibility in (\d+), entry denial in (\d+), removal in (\d+) and denial or revocation of work authorisation in (\d+)", C)
    check(ab is not None and [int(v) for v in ab.groups()] == [len(dl(exp, k)) for k in ("visa_permit_refusal_inadmissibility", "entry_denial", "removal_deportation", "work_authorisation_denial_revocation")], "abstract consequence counts = rectified")
    nrx, nj = len(rx), rx.jurisdiction_id.nunique()
    for f in ("PGPH_R2_Response_to_Reviewers.docx", "PGPH_R2_Cover_Letter.docx"):
        check(f"{nrx} versioned corrections in {nj} jurisdictions" in T(f), f"{f} states {nrx} corrections in {nj} jurisdictions")
    er = re.search(r"We extracted (\d+) evidence rows \((\d+) diagnostic, (\d+) administrative-test and (\d+) behavioural criteria\), of which (\d+) were excluded", C)
    check(er is not None and int(er[1]) == len(evr) == sum(int(x) for x in er.groups()[1:4]) and int(er[5]) == int((evr.applicable_to_pathway == "no").sum()),
          "manuscript evidence-row total equals the sum of its criterion-type counts and the data")
    check("Zimbabwe’s consequences were not counted" in C and "October 2016 version of the Ministry of Health" in C, "manuscript carries ZWE and BRN qualifications")
s2 = out / "supplements/PGPH_R2_S2_Appendix_Jurisdiction_Data.docx"
if s2.exists():  # Table S2d must reproduce the rectified provision-level coding
    from docx import Document
    tb = [t for t in Document(s2).tables if t.rows[0].cells[0].text == "Jurisdiction" and t.rows[0].cells[1].text == "Mechanism"]
    check(len(tb) == 1, "S2 Appendix contains Table S2d (legal consequence coding)")
    if tb:
        got = {r.cells[0].text: [c.text for c in r.cells[3:3 + len(F)]] for r in tb[0].rows[1:]}
        check(got == {name[j]: [exp.at[j, k] for k in F] for j in exp.index}, "Table S2d = rectified coding for all HD-named jurisdictions")
print(f"\n{'ALL PASS' if not fails else str(len(fails)) + ' FAILURES'}"); sys.exit(1 if fails else 0)
