"""
build_demo_cedar.py  —  CEDAR-42001 framework-usage demonstration driver.

Place at the REPO ROOT (next to app.py) and run from the repo root:
    python build_demo_cedar.py

Reads cedar_42001/core_table.xlsx (the human-formatted 'Clauses' sheet, flattened
internally), codes all 159 audit questions with the assessor coding below, runs each
through the existing engine (cedar_42001.assessment_engine.run_assessment), and writes:
    MR_AeonMove_demo.cedar         (loads in app.py review mode)
    MR_AeonMove_demo_report.xlsx   (assessment results + dashboard)

Engine modules are NOT modified. Only assessor inputs are set here; the engine derives
every finding, IRDMO, target, and corrective action. Coverage is asserted at the end.
"""
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
import pandas as pd
from cedar_42001.data_model import load_core_table_from_path, normalize_core_table
from cedar_42001.rulebook import load_controls_library
from cedar_42001.assessment_engine import run_assessment
from cedar_42001.maturity import SCORE_KEYS
from cedar_42001.defaults import ASSESSMENT_COLUMNS

CORE="cedar_42001/core_table.xlsx"; CTRL="cedar_42001/Controls_Library.xlsx"

def load_instrument(core_path):
    """Flatten the human-formatted 'Clauses' sheet into the loader's long format."""
    import re as _re
    raw=pd.read_excel(core_path, sheet_name="Clauses", header=None)
    sub_re=_re.compile(r'^\d+(\.\d+)+$')
    recs=[]
    for i in range(len(raw)):
        c=str(raw.iloc[i,1]).strip(); sub=str(raw.iloc[i,2]).strip(); qid=str(raw.iloc[i,3]).strip()
        aq=str(raw.iloc[i,4]).strip(); ird=str(raw.iloc[i,5]).strip(); desc=str(raw.iloc[i,6]).strip()
        if sub_re.match(sub) and qid and qid!="nan":
            recs.append({"Question ID":qid,"Clause":c,"Subclause":sub,"Audit Question":aq,"IRDMO":ird,"IRDMO Description":desc})
    flat=pd.DataFrame(recs)
    assert flat["Question ID"].nunique() in range(120,200), f"unexpected question count {flat['Question ID'].nunique()}"
    assert flat["Subclause"].nunique()>=25, f"unexpected subclause count {flat['Subclause'].nunique()}"
    return flat
G="G - Governance / AIMS layer";L1="L1 - Physical process and actuation";L2="L2 - Sensing and perception"
L3="L3 - Data processing and state estimation";L4="L4 - Middleware and communication"
L5="L5 - AI decision-making and control";L6="L6 - Application and mission logic";L7="L7 - Human oversight and interaction"

# baseline: Conformity / Defined
BASE_INP={"Requirement Exists?":"Yes","Required Evidence Exists?":"Yes","Implemented?":"Yes","Scope Adequate?":"Yes",
          "Systemic Issue?":"No","Repeated Issue?":"No","CPS Impact":"Low","Improvement Desirable?":"No","Safety/Security Critical?":"No"}
BASE_SCORES=(3,3,2,3,2); BASE_LAYER=G

# QID -> (layer, input-overrides, scores, observation, INTENT(finding,irdmo))
KEY={
 "Q1":(G,{"Required Evidence Exists?":"Partial","CPS Impact":"Medium"},(2,2,2,2,1),"Issues register omits AI failure modes (drift, adversarial).",("Minor NC","Repeatable")),
 "Q3":(G,{"Requirement Exists?":"Not assessed"},(0,0,0,0,0),"Climate-change relevance not determined; nothing to assess.",("Not assessed","")),
 "Q10":(L4,{"Scope Adequate?":"No","Systemic Issue?":"Yes","CPS Impact":"High","Safety/Security Critical?":"Yes"},(1,1,0,0,0),"AIMS scope excludes the fleet communication/control path.",("Major NC","Initial")),
 "Q27":(G,{"Implemented?":"Partial","CPS Impact":"Medium"},(2,2,2,2,1),"Policy commits to impact assessment & monitoring not operational.",("Minor NC","Repeatable")),
 "Q32":(G,{"Implemented?":"Partial","CPS Impact":"Medium"},(2,2,2,2,1),"No single AIMS owner; accountability shared.",("Minor NC","Repeatable")),
 "Q45":(G,{"Scope Adequate?":"Partial","Systemic Issue?":"Yes","CPS Impact":"High","Safety/Security Critical?":"Yes"},(2,2,2,2,1),"Risk procedure generic (27001); no safety-consequence category.",("Major NC","Repeatable")),
 "Q58":(G,{"Required Evidence Exists?":"No","Systemic Issue?":"Yes","CPS Impact":"High"},(2,2,2,1,1),"SoA marks controls implemented without evidence.",("Major NC","Repeatable")),
 "Q62":(G,{"Required Evidence Exists?":"No","Implemented?":"No","Systemic Issue?":"Yes","CPS Impact":"High","Safety/Security Critical?":"Yes"},(1,0,0,0,0),"Impact-assessment process drafted; never performed.",("Major NC","Initial")),
 "Q68":(G,{"Improvement Desirable?":"Yes"},(3,3,2,3,2),"AI-assurance objectives not measurable.",("OFI","Defined")),
 "Q78":(G,{"Implemented?":"Partial","CPS Impact":"Medium"},(2,2,2,2,1),"Competence undefined for ML/teleop roles.",("Minor NC","Repeatable")),
 "Q83":(L7,{"Implemented?":"Partial","CPS Impact":"Medium"},(2,2,2,2,1),"Control-room operators not briefed on AIMS responsibilities.",("Minor NC","Repeatable")),
 "Q104":(L6,{"CPS Impact":"Low"},(3,3,2,3,2),"WOS operational processes adequately controlled (low stakes).",("Conformity","Defined")),
 "Q107":(L1,{"CPS Impact":"High","Safety/Security Critical?":"Yes"},(3,3,4,2,2),"Functional-safety controls implemented, verified, monitored monthly.",("Conformity","Managed")),
 "Q114":(L2,{"Implemented?":"No","CPS Impact":"High","Safety/Security Critical?":"Yes"},(2,2,2,1,1),"Externally provided perception model not validated MR-side.",("Major NC","Repeatable")),
 "Q119":(L3,{"Implemented?":"Partial","CPS Impact":"Medium"},(3,3,3,2,2),"Data-handling risk treatment inconsistently implemented.",("Minor NC","Defined")),
 "Q132":(L5,{"Required Evidence Exists?":"No","Implemented?":"No","Systemic Issue?":"Yes","CPS Impact":"High","Safety/Security Critical?":"Yes"},(1,0,0,0,0),"No AI model-performance/drift monitoring.",("Major NC","Initial")),
 "Q134":(G,{"Implemented?":"No","CPS Impact":"Medium"},(2,2,2,2,1),"AI-specific internal audit not conducted.",("Minor NC","Repeatable")),
 "Q141":(G,{"Implemented?":"No","Systemic Issue?":"Yes","CPS Impact":"High"},(1,1,0,0,0),"Management review overdue; AIMS inputs not reviewed.",("Major NC","Initial")),
 "Q149":(G,{"Implemented?":"No","CPS Impact":"Medium"},(2,2,2,2,1),"No defined incident-notification process.",("Minor NC","Repeatable")),
 "Q150":(L5,{"CPS Impact":"High","Safety/Security Critical?":"Yes"},(4,4,4,4,3),"Closed-loop collision CAPA: corrected, effectiveness-reviewed, embedded, fed back.",("Conformity","Optimized")),
}

qlib,mrub,warn=normalize_core_table(load_instrument(CORE))
rb=load_controls_library(CTRL)
print("questions:",len(qlib)," | seeded:",len(KEY)," | warnings:",warn[:2])

rows=[]
for _,q in qlib.iterrows():
    qid=q["Question ID"]
    qd={k:q.get(k,"") for k in ["Question ID","Clause","Subclause","Audit Question","CPS Layer"]}
    if qid in KEY:
        layer,ov,sc,obs,intent=KEY[qid]; inp=dict(BASE_INP); inp.update(ov)
    else:
        layer,sc,obs,intent=BASE_LAYER,BASE_SCORES,"Baseline conformant control.",None; inp=dict(BASE_INP)
    inp["CPS Layer"]=layer; inp["Observation"]=obs
    scd=dict(zip(SCORE_KEYS,sc))
    out=run_assessment(qd,inp,scd,rb,maturity_rubric=None)
    row={c:out.get(c) for c in ASSESSMENT_COLUMNS}
    for k,v in inp.items(): row[k]=v
    for k,v in scd.items(): row[k]=v
    row["CPS Layer"]=layer
    rows.append((row,intent,qid))

df=pd.DataFrame([r for r,_,_ in rows], columns=ASSESSMENT_COLUMNS)
print("\nFindings:",df["Finding"].value_counts().to_dict())
print("IRDMO  :",df["Suggested IRDMO"].value_counts().to_dict())
print("Layers :",sorted({str(x).split(' - ')[0] for x in df['CPS Layer'].dropna()}))
print("Stakes :",df["CPS Impact"].value_counts().to_dict())

mism=[(qid,row["Finding"],row["Suggested IRDMO"],intent) for row,intent,qid in rows if intent and (row["Finding"]!=intent[0] or (intent[1] and row["Suggested IRDMO"]!=intent[1]))]
print("\nintent mismatches:",len(mism))
for m in mism: print("   ",m)

f5={"Conformity","OFI","Minor NC","Major NC","Not assessed"}; i5={"Initial","Repeatable","Defined","Managed","Optimized"}; l8={"G","L1","L2","L3","L4","L5","L6","L7"}
gF=set(df["Finding"].dropna()); gI=set(df["Suggested IRDMO"].dropna()); gL={str(x).split(' - ')[0] for x in df["CPS Layer"].dropna()}
print("\n=== COVERAGE ===")
print(" findings:","PASS" if f5<=gF else f"FAIL {f5-gF}")
print(" IRDMO   :","PASS" if i5<=gI else f"FAIL {i5-gI}")
print(" layers  :","PASS" if l8<=gL else f"FAIL {l8-gL}")
print(" stakes  :","PASS" if {"Low","Medium","High"}<=set(df['CPS Impact'].dropna()) else "FAIL")

# ---- emit .cedar bundle (app.py format) + report + roundtrip ----
import io, json, uuid, zipfile, math
from datetime import datetime, timezone
from cedar_42001 import export as cedar_export
def _san(v):
    if v is None: return None
    if isinstance(v,float): return None if math.isnan(v) else v
    if isinstance(v,(int,str,bool)): return v
    return str(v)
plain=[r for r,_,_ in rows]
manifest={"schema_version":"1.0","app_version":"cedar-batch-driver","saved_at_utc":datetime.now(timezone.utc).isoformat(timespec="seconds"),
 "saved_by":"","row_count":len(plain),"core_table_source":"core_table_clean.xlsx","controls_library_source":"Controls_Library.xlsx",
 "session_id":str(uuid.uuid4()),"notes":"Meridian Robotics AeonMove synthetic demonstration"}
import pathlib as _pl
out_cedar="MR_AeonMove_demo.cedar"
buf=io.BytesIO()
with zipfile.ZipFile(buf,"w",zipfile.ZIP_DEFLATED) as zf:
    zf.writestr("manifest.json",json.dumps(manifest,indent=2))
    zf.writestr("assessment_rows.json",json.dumps([{c:_san(r.get(c)) for c in ASSESSMENT_COLUMNS} for r in plain],indent=2,default=str))
    zf.writestr("core_table.xlsx",_pl.Path(CORE).read_bytes())  # original instrument preserved
    zf.writestr("controls_library.xlsx",_pl.Path(CTRL).read_bytes())
_pl.Path(out_cedar).write_bytes(buf.getvalue())

# report
summary=cedar_export.create_dashboard_summary(df,qlib,mrub)
xlsx=cedar_export.export_to_excel(df,summary,qlib,mrub,parsing_warnings=[],controls_rulebook=rb)
_pl.Path("MR_AeonMove_demo_report.xlsx").write_bytes(xlsx)

# roundtrip
with zipfile.ZipFile(out_cedar) as zf:
    names=set(zf.namelist()); m=json.loads(zf.read("manifest.json")); rr=json.loads(zf.read("assessment_rows.json"))
ok = {"manifest.json","assessment_rows.json","core_table.xlsx","controls_library.xlsx"}<=names and m["row_count"]==len(qlib) and all(set(ASSESSMENT_COLUMNS)<=set(x) for x in rr)
print("\n.cedar written:",out_cedar,"| bytes:",_pl.Path(out_cedar).stat().st_size)
print("report written: MR_AeonMove_demo_report.xlsx")
print("roundtrip:","PASS" if ok else "FAIL","| names:",sorted(names),"| rows:",len(rr))
