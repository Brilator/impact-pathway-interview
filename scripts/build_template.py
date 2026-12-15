"""Builds the Excel template (assets/impact_pathway_template.xlsx) from scripts/schema_source.py.
Run through scripts/build_refs.py."""
import sys, pathlib
sys.path.insert(0, str(pathlib.Path(__file__).resolve().parent))
import schema_source as s
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.utils import get_column_letter as L

F="Arial"
TEAL="0B6E6D"; INK="12303A"; GREY="5C686D"
fH=Font(name=F,bold=True,color="FFFFFF"); fB=Font(name=F); fBold=Font(name=F,bold=True)
fEx=Font(name=F,italic=True,color=GREY); fT=Font(name=F,bold=True,size=16,color=INK); fSub=Font(name=F,color=GREY)
fillH=PatternFill("solid",fgColor=TEAL); fillIn=PatternFill("solid",fgColor="FFF6D9"); fillEx=PatternFill("solid",fgColor="EEEEE8")
fillReqH=PatternFill("solid",fgColor="08504F"); fillWarn=PatternFill("solid",fgColor="FBE3C8")
thin=Side(style="thin",color="D5D8D3"); box=Border(left=thin,right=thin,top=thin,bottom=thin)
wrap=Alignment(wrap_text=True,vertical="top")

wb=Workbook()
# ---------------- Lists
lists={
 "category":[c for c,_ in s.TYPES],
 "type":[t for c,l in s.TYPES for t,r in l],
 "type_category":[c for c,l in s.TYPES for t,r in l],
 "type_rhythm":[r for c,l in s.TYPES for t,r in l],
 "type_description":[s.TYPE_DESC[t] for c,l in s.TYPES for t,r in l],
 "stage":["input","activity","output","outcome","impact"],
 "input_kind":["funding","staff","infrastructure","expertise","partnership","other"],
 "output_kinds":["people","artifacts","relationships","people, artifacts","people, relationships","artifacts, relationships","people, artifacts, relationships"],
 "change_in":["knowledge","behavior","practice","policy","collaboration"],
 "impact_area":["research_efficiency","bioinformatics_resource_uptake","scientific_legacy","infrastructure_sustainability","relationship_capital","policy_influence","human_capital","public_awareness","equal_opportunity"],
 "timeframe":["short","mid","long"],
 "purpose":["obtain_funding","legitimize_value","improve_operations","increase_visibility"],
 "timing":["ex_ante","ongoing","ex_post"],
 "item":["indicator","evidence"],
 "indicator_type":["quantitative","qualitative"],
 "collection_method":["existing_data","text_mining","survey","interview","case_study","logs","other"],
 "availability":["exists","to_collect"],
 "effort":["low","medium","high"],
 "evidence_type":["narrative","case_study","list_of_examples","testimonial","statistics","survey_result","document"],
 "schema_version":[s.VERSION],
 "stakeholders":["funders","management","scientific_community","national_authorities","regional_authorities","initiators","hosts","public"],
}
wl=wb.active; wl.title="Lists"
ref={}
for i,(k,vals) in enumerate(lists.items(),1):
    c=wl.cell(row=1,column=i,value=k); c.font=fH; c.fill=fillH
    for j,v in enumerate(vals,2): wl.cell(row=j,column=i,value=v).font=fB
    ref[k]=f"Lists!${L(i)}$2:${L(i)}${len(vals)+1}"
    wl.column_dimensions[L(i)].width=min(90,max(14,max(len(str(v)) for v in vals+[k])+2))
wl.freeze_panes="A2"

def dv(ws,key,rng,strict=True,prompt=None):
    d=DataValidation(type="list",formula1="="+ref[key],allow_blank=True,showErrorMessage=strict)
    if not strict: d.errorStyle="warning"
    if prompt: d.promptTitle=key; d.prompt=prompt; d.showInputMessage=True
    ws.add_data_validation(d); d.add(rng)

def header(ws,row,cols,req):
    for i,(name,w) in enumerate(cols,1):
        c=ws.cell(row=row,column=i,value=name+(" *" if name in req else ""))
        c.font=fH; c.fill=fillReqH if name in req else fillH; c.alignment=Alignment(wrap_text=True,vertical="center"); c.border=box
        ws.column_dimensions[L(i)].width=w
    ws.row_dimensions[row].height=34

# ---------------- Start here
st=wb.create_sheet("Start here",0)
st.column_dimensions["A"].width=4; st.column_dimensions["B"].width=110
st["B1"]="Impact pathway template"; st["B1"].font=fT
st["B2"]=f"Schema version {s.VERSION} · 5th BioHackathon Germany · one copy of this file per use case"; st["B2"].font=fSub
steps=["Make a copy of this file for your use case (File › Make a copy) and give it the name of your service or activity.",
"Sheet “Pathway”: fill in column G, one value per field. Column F shows the course example.",
"Sheet “Chain”: write your pathway in row 1, from left to right: input, activity, output, outcome, impact. It is easiest to start with the activity.",
"More than one output, outcome or impact? Add a row below. Leave cells empty that are the same as in the row above.",
"“indicators” and “evidence” are optional: how would you measure this step, and what can you already show? Inputs have neither.",
"Sheet “Indicator details”: every indicator needs a row with row #, stage, item, id (e.g. ind-1, unique in the file), name and indicator_type. Evidence rows can point to indicators with indicator_ref and say where the data comes from (data_source, collection_method, availability, effort). limitations can be given for both.",
"Column “Check” on each sheet shows what is still missing. When the count below is 0, the pathway is complete."]
r=4
st.cell(row=r,column=2,value="How to fill it in").font=fBold; r+=1
for i,t in enumerate(steps,1):
    c=st.cell(row=r,column=1,value=i); c.font=fBold
    c=st.cell(row=r,column=2,value=t); c.font=fB; c.alignment=wrap; st.row_dimensions[r].height=32; r+=1
r+=1
st.cell(row=r,column=2,value="Legend").font=fBold; r+=1
leg=[(fillH,fH,"Column heading"),(fillReqH,fH,"Column heading with * = required"),(fillIn,fB,"Yellow cells = your input (many have a drop-down list)"),(fillEx,fEx,"Grey rows = example (course on RDM basics); overwrite or delete them"),(fillWarn,fB,"Orange = something is missing in this row")]
for fill,font,txt in leg:
    c=st.cell(row=r,column=2,value=txt); c.fill=fill; c.font=font; r+=1
r+=1
st.cell(row=r,column=2,value="Notes").font=fBold; r+=1
for t in ["Allowed values in the drop-down lists are English; free text can be in any language.",
          "Indicators and evidence are optional everywhere. If you have them, they make the examples comparable.",
          "impact_area is low priority: fill it in only if it is easy.",
          "timeframe (impact): choose short (under 1 year), mid (1 to 3 years) or long (over 3 years).",
          "Not sure which type fits? Sheet Lists, column type_description, has one line per type.",
          "No id columns needed: the ids of all entries (inputs to impacts) are created when the template is converted.",
          "output_kinds is a list: choose one or more of people, artifacts, relationships (the drop-down offers the combinations).",
          f"Field descriptions are in sheet “Pathway”, column D, and on the slide “{s.N_ALL} fields, {s.N_REQ} required”."]:
    c=st.cell(row=r,column=2,value="• "+t); c.font=fB; c.alignment=wrap; r+=1
r+=1
st.cell(row=r,column=2,value="Open checks (0 = complete)").font=fBold; r+=1
st.cell(row=r,column=2,value='=COUNTIF(Pathway!H5:H18,"?*")+COUNTIF(Chain!U6:U35,"?*")+IF(Chain!H3="all stages filled",0,1)+COUNTIF(\'Indicator details\'!Q5:Q60,"?*")').font=Font(name=F,bold=True,size=14,color=TEAL)
st.cell(row=r,column=2).alignment=Alignment(horizontal="left")

# ---------------- Pathway
pw=wb.create_sheet("Pathway",1)
pw["A1"]="Pathway: metadata and assessment context"; pw["A1"].font=fT
pw["A2"]="Fill in column G. * = required."; pw["A2"].font=fSub
cols=[("Block",22),("Field",18),("Required",10),("Description",48),("Allowed values",40),("Example (course)",34),("Your pathway",40),("Check",30)]
header(pw,4,cols,[])
ex={k.split(".")[1]:v for k,v,_,_ in [(e[0],e[1],0,0) for e in s.EX] if k.startswith(("service_activity_metadata.","assessment_context."))}
ex.update({"type":"regular_training_course","language":"en","timing":"ex_post","key_actors":"Trainers of the RDM team","stakeholders":"management, funders"})
rows=[(b,f,r_,d,v) for b,f,r_,d,v in s.FIELDS if b in (s.SAM,"assessment_context")]
rowof={}
for i,(b,f,r_,d,v) in enumerate(rows,5):
    rowof[f]=i
    vals=[ "Service/Activity Metadata" if b==s.SAM else "Assessment Context", f, "yes" if r_==s.R else "", d, v, ex.get(f,"")]
    for j,val in enumerate(vals,1):
        c=pw.cell(row=i,column=j,value=val); c.font=fB; c.alignment=wrap; c.border=box
    pw.cell(row=i,column=2).font=fBold if r_==s.R else fB
    pw.cell(row=i,column=6).font=fEx; pw.cell(row=i,column=6).fill=fillEx
    g=pw.cell(row=i,column=7); g.fill=fillIn; g.border=box; g.alignment=wrap
    h=pw.cell(row=i,column=8); h.font=fB; h.border=box; h.alignment=wrap
    if r_==s.R: h.value=f'=IF(G{i}="","missing","")'
for f,key in [("category","category"),("type","type"),("timing","timing")]:
    dv(pw,key,f"G{rowof[f]}")
tr,cr=rowof["type"],rowof["category"]
pw.cell(row=tr,column=8).value=(f'=IF(G{tr}="","missing",IFERROR(IF(INDEX({ref["type_category"]},MATCH(G{tr},{ref["type"]},0))<>G{cr},'
    f'"belongs to category "&INDEX({ref["type_category"]},MATCH(G{tr},{ref["type"]},0)),""),"unknown type"))')
pw.cell(row=tr,column=5).value="choose from the list; must belong to the category above. A one-line description of every type is in sheet Lists, column type_description (rhythm fixed per type)"
pw.cell(row=rowof["stakeholders"],column=5).value="one or more, comma-separated: "+", ".join(lists["stakeholders"])
pw.cell(row=rowof["purpose"],column=5).value="one or more, comma-separated, main purpose first: "+", ".join(lists["purpose"])
pw.freeze_panes="C5"
pw.conditional_formatting.add(f"H5:H{4+len(rows)}",FormulaRule(formula=['LEN(H5)>0'],fill=fillWarn))

# ---------------- Chain (row-based)
ch=wb.create_sheet("Chain",2)
ch["A1"]="Chain: read each row from left to right, from input to impact"; ch["A1"].font=fT
ch["A2"]="One row is one path. Most use cases need one row. More outputs or outcomes? Add a row and leave cells empty that are the same as in the row above."; ch["A2"].font=fSub
groups=[("",[("#",5)]),
 ("INPUT",[("description",26),("kind",14)]),
 ("ACTIVITY",[("description",28),("indicators",22),("evidence",22)]),
 ("OUTPUT",[("description",28),("output_kinds",18),("indicators",22),("evidence",22)]),
 ("OUTCOME",[("description",28),("change_in",13),("impact_area (low priority)",20),("indicators",22),("evidence",22)]),
 ("IMPACT",[("description",28),("impact_area (low priority)",20),("timeframe",16),("indicators",22),("evidence",22)]),
 ("",[("Check",30)])]
fillCtl=PatternFill("solid",fgColor="5C686D"); 
col=1; colmap={}
for g,subs in groups:
    start=col
    for name,w in subs:
        c=ch.cell(row=5,column=col,value=name); c.font=fH; c.border=box; c.alignment=Alignment(wrap_text=True,vertical="center")
        c.fill=fillH if g in("OUTCOME","IMPACT") else (fillCtl if g else fillH)
        ch.column_dimensions[L(col)].width=w
        colmap[(g,name)]=L(col); col+=1
    if g:
        ch.merge_cells(start_row=4,start_column=start,end_row=4,end_column=col-1)
        c=ch.cell(row=4,column=start,value=g); c.font=Font(name=F,bold=True,color="FFFFFF",size=12)
        c.fill=fillH if g in("OUTCOME","IMPACT") else fillCtl; c.alignment=Alignment(horizontal="center")
ch.row_dimensions[5].height=34
cm=colmap
ex2=[{("","#"):1,("INPUT","description"):"Trainer time, two person-days per run",("INPUT","kind"):"staff",
 ("ACTIVITY","description"):"Run the course twice a year",("ACTIVITY","indicators"):"Course runs per year",("ACTIVITY","evidence"):"Course calendar, course page in TeSS",
 ("OUTPUT","description"):"Early-career researchers trained",("OUTPUT","output_kinds"):"people",("OUTPUT","indicators"):"Participants per run",("OUTPUT","evidence"):"Attendance lists",
 ("OUTCOME","description"):"Participants write data management plans",("OUTCOME","change_in"):"practice",("OUTCOME","impact_area (low priority)"):"human_capital",("OUTCOME","indicators"):"Share with a plan after 6 months",("OUTCOME","evidence"):"Follow-up survey, example plans",
 ("IMPACT","description"):"Data better documented and easier to reuse",("IMPACT","impact_area (low priority)"):"research_efficiency",("IMPACT","timeframe"):"long",("IMPACT","indicators"):"Reuse requests",("IMPACT","evidence"):"Repository audit, case studies"},
 {("","#"):2,("OUTPUT","description"):"Course materials and plan template published openly",("OUTPUT","output_kinds"):"artifacts",("OUTPUT","indicators"):"Material downloads",
 ("OUTCOME","description"):"Other trainers reuse the materials",("OUTCOME","change_in"):"practice",("OUTCOME","indicators"):"Known reuses",("OUTCOME","evidence"):"List of examples"}]
first,last=6,35
D=lambda g:cm[(g,"description")]
for i in range(first,last+1):
    data=ex2[i-first] if i-first<len(ex2) else None
    for (g,name),c_ in cm.items():
        if name=="Check": continue
        c=ch[f"{c_}{i}"]; c.border=box; c.alignment=wrap
        if (g,name)==("","#"):
            c.value=i-first+1; c.font=fBold; continue
        if data: c.value=data.get((g,name)); c.font=fEx; c.fill=fillEx
        else: c.font=fB; c.fill=fillIn
    k=ch[f"{cm[('','Check')]}{i}"]; k.border=box; k.font=fB; k.alignment=wrap
    rng=f"{cm[('INPUT','description')]}{i}:{cm[('IMPACT','evidence')]}{i}"
    k.value=(f'=IF(COUNTA({rng})=0,"",TRIM(IF(AND({D("INPUT")}{i}<>"",{cm[("INPUT","kind")]}{i}=""),"input kind missing; ","")'
             f'&IF(AND({D("OUTPUT")}{i}<>"",{cm[("OUTPUT","output_kinds")]}{i}=""),"output_kinds missing; ","")))')
    ch.row_dimensions[i].height=48
vr=lambda g,n:f"{cm[(g,n)]}{first}:{cm[(g,n)]}{last}"
dv(ch,"input_kind",vr("INPUT","kind")); dv(ch,"output_kinds",vr("OUTPUT","output_kinds")); dv(ch,"change_in",vr("OUTCOME","change_in"))
dv(ch,"impact_area",vr("OUTCOME","impact_area (low priority)")); dv(ch,"impact_area",vr("IMPACT","impact_area (low priority)"))
dv(ch,"timeframe",vr("IMPACT","timeframe"),prompt="short = under 1 year, mid = 1 to 3 years, long = over 3 years")
chk=cm[("","Check")]
ch.conditional_formatting.add(f"{chk}{first}:{chk}{last}",FormulaRule(formula=[f'LEN({chk}{first})>0'],fill=fillWarn))
ch.freeze_panes="B6"
# coverage line in row 3
ch["A3"]="Each stage needs at least one description:"; ch["A3"].font=fBold
cov=[]
for g in ["INPUT","ACTIVITY","OUTPUT","OUTCOME","IMPACT"]:
    cov.append(f'IF(COUNTA({D(g)}{first}:{D(g)}{last})=0,"{g.lower()} missing; ","")')
ch["H3"]='=IF(TRIM('+"&".join(cov)+')="","all stages filled",TRIM('+"&".join(cov)+'))'
ch["H3"].font=Font(name=F,bold=True,color=TEAL)
ch.page_setup.orientation="landscape"; ch.page_setup.fitToWidth=1; ch.page_setup.fitToHeight=0; ch.sheet_properties.pageSetUpPr.fitToPage=True

# ---------------- Indicators & Evidence (optional details)
ie=wb.create_sheet("Indicator details",3)
ie["A1"]="Indicator and evidence details (every indicator needs a row with id, name and indicator_type)"; ie["A1"].font=fT
ie["A2"]="One row per indicator, one per evidence with more than a description. Evidence points with indicator_ref to the id of the indicator(s) it supplies data for (same row # and stage). Columns marked (indicator) or (evidence) are for that item only; limitations is for both."; ie["A2"].font=fSub
cols=[("row #",8),("stage",13),("item",12),("id (indicator)",11),("indicator_ref (evidence)",16),("name (indicator) / description (evidence)",42),("indicator_type (indicator)",15),("unit (indicator)",12),("catalog_ref (indicator)",16),("limitations (both)",26),("evidence_type (evidence)",17),("link (evidence)",22),("data_source (evidence)",20),("collection_method (evidence)",18),("availability (evidence)",13),("effort (evidence)",10),("Check",30)]
header(ie,4,cols,["row #","stage","item","name (indicator) / description (evidence)"])
exie=[(1,"outcome","indicator","ind-1","","Share of participants with a data management plan after 6 months","quantitative","percent","","Says nothing about the quality of the plans","","","","","",""),
(1,"outcome","evidence","","ind-1","Follow-up survey after 6 months","","","","Self-reported, low response rate","survey_result","","follow-up survey","survey","to_collect","medium")]
first,last=5,60
NC=len(cols)-1
for i in range(first,last+1):
    data=exie[i-first] if i-first<len(exie) else None
    for j in range(1,NC+1):
        c=ie.cell(row=i,column=j,value=(data[j-1] if data and data[j-1]!="" else None)); c.border=box; c.alignment=wrap
        if data: c.font=fEx; c.fill=fillEx
        else: c.font=fB; c.fill=fillIn
    k=ie.cell(row=i,column=NC+1); k.border=box; k.font=fB; k.alignment=wrap
    k.value=(f'=IF(COUNTA(A{i}:P{i})=0,"",TRIM(IF(A{i}="","row # missing; ",IFERROR(IF(COUNTA(INDEX(Chain!$B$6:$T$35,A{i},0))=0,"row # is empty in Chain; ",""),"row # not in Chain; "))'
             f'&IF(B{i}="","stage missing; ",IF(B{i}="input","inputs have no indicators or evidence; ",""))&IF(C{i}="","item missing; ","")'
             f'&IF(F{i}="","name/description missing; ","")'
             f'&IF(C{i}="indicator",IF(D{i}="","id missing; ","")&IF(G{i}="","indicator_type missing; ","")&IF(E{i}<>"","indicator_ref is for evidence; ","")&IF(COUNTA(K{i}:P{i})>0,"evidence columns filled; ",""),"")'
             f'&IF(C{i}="evidence",IF(D{i}<>"","id is for indicators; ","")&IF(COUNTA(G{i}:I{i})>0,"indicator columns filled; ",""),"")))')
dv(ie,"stage",f"B{first}:B{last}")
for key,c_ in [("item","C"),("indicator_type","G"),("evidence_type","K"),("collection_method","N"),("availability","O"),("effort","P")]:
    dv(ie,key,f"{c_}{first}:{c_}{last}")
ie.conditional_formatting.add(f"Q{first}:Q{last}",FormulaRule(formula=[f'LEN(Q{first})>0'],fill=fillWarn))
ie.freeze_panes="G5"
wb.move_sheet("Lists",offset=0)  # stays last
wb.active=0
out=pathlib.Path(sys.argv[1]) if len(sys.argv)>1 else pathlib.Path(__file__).resolve().parent.parent/"assets"/"impact_pathway_template.xlsx"
wb.save(out); print("wrote", out)
