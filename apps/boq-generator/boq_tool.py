"""Makaan.ai BOQ Generator — Excel-based preliminary quantity and cost estimator."""
import argparse, os, sys, tkinter as tk
from tkinter import filedialog, messagebox, scrolledtext
from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference

NAVY="1F3864"; BLUE="0000FF"; YELLOW="FFF2CC"
ROOMS=[
("Living / Dining","Dry",18,14,"Vitrified",6,2,4,1),("Foyer / Entry","Dry",5,6,"Vitrified",2,0,1,0),
("Kitchen","Dry",10,9,"Anti-skid",3,1,3,2),("Utility / Wash","Wet",5,6,"Anti-skid",1,1,1,1),
("Bedroom 1 (Master)","Dry",14,13,"Vitrified",4,1,3,1),("Ensuite Bath","Bath",8,6,"Anti-skid",2,1,1,1),
("Bedroom 2","Dry",12,11,"Vitrified",3,1,3,1),("Bath 2","Bath",7,5,"Anti-skid",2,1,1,1),
("Bedroom 3","Dry",12,10,"Vitrified",3,1,3,1),("Common Bath","Bath",7,5,"Anti-skid",2,1,1,1),
("Corridor / Hall","Dry",22,5,"Vitrified",2,0,1,0),("Balcony 1","Balcony",8,4,"Anti-skid",1,0,0,0),
("Balcony 2","Balcony",6,4,"Anti-skid",1,0,0,0)]
OPENINGS=[
("D1","Main entrance door","Main Door","External",1,1.05,2.10),("D2","Bedroom doors","Door","Internal",3,.90,2.10),
("D3","Bathroom doors","Bath Door","Internal",3,.75,2.10),("W1","Living windows","Window","External",3,1.8,1.2),
("W2","Bedroom windows","Window","External",4,1.5,1.2),("W3","Kitchen window","Window","External",1,1.2,1.2),
("V1","Bathroom ventilators","Ventilator","External",3,.6,.6)]
RATES=[
("brick230","230 mm external masonry","cum",7000),("brick115","115 mm partition masonry","sqm",950),
("plin","Internal plaster 12 mm","sqm",350),("pext","External plaster 20 mm","sqm",450),
("pceil","Ceiling plaster 6 mm","sqm",350),("vit","Vitrified tile flooring","sqm",1100),
("anti","Anti-skid tile flooring","sqm",950),("skirt","Tile skirting","rm",150),
("dado","Bathroom wall dado","sqm",1000),("kdado","Kitchen dado","sqm",1000),
("gran","Granite kitchen platform","sqm",3500),("wp","Waterproofing","sqm",650),
("d1","Main entrance door","sqm",14000),("d2","Internal doors","sqm",6000),
("d3","Bathroom doors","sqm",3000),("win","Aluminium windows","sqm",5500),
("vent","Ventilators","sqm",4000),("pint","Internal painting","sqm",260),
("pceilp","Ceiling painting","sqm",220),("pextp","Exterior painting","sqm",280),
("ewc","EWC with cistern","nos",6500),("wb","Wash basin","nos",4500),
("sink","Kitchen sink","nos",7000),("shower","Shower/CP fittings","set",5000),
("plumb","Concealed plumbing","set",18000),("wm","Washing machine point","nos",2500),
("gey","Geyser point","nos",3500),("lt","Light point","nos",1200),
("fan","Fan/exhaust point","nos",1400),("s5","5A socket","nos",900),
("s15","15A power point","nos",1800),("tv","TV/data point","nos",1200),
("db","Distribution board","nos",12000),("earth","Earthing set","set",8000)]
SETTINGS=[("Floor-to-ceiling height (m)",3.0),("External wall thickness (m)",.23),
("Internal wall thickness (m)",.115),("Built-up area (sq ft)",1800),
("Contractor overhead & profit (%)",.10),("Contingency (%)",.03),("GST (%)",.18)]

def style_header(ws,row,n):
    for col in range(1,n+1):
        c=ws.cell(row,col); c.font=Font(bold=True,color="FFFFFF"); c.fill=PatternFill("solid",fgColor=NAVY)
        c.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
        c.border=Border(*( [Side(style="thin",color="999999")]*4 ))

def write_template(path):
    wb=Workbook(); ws=wb.active; ws.title="Rooms"
    headers=["Room","Type (Dry/Bath/Wet/Balcony)","Length (ft)","Breadth (ft)","Floor finish","Light points","Fan/exhaust points","5A sockets","15A points"]
    ws.append(headers); style_header(ws,1,len(headers))
    for r in ROOMS: ws.append(r)
    for row in ws.iter_rows(min_row=2):
        for c in row: c.font=Font(color=BLUE)
    for i,w in enumerate([30,25,12,12,18,12,15,12,12],1): ws.column_dimensions[get_column_letter(i)].width=w
    op=wb.create_sheet("Openings"); op.append(["Mark","Description","Category","Location","Nos","Width (m)","Height (m)"]); style_header(op,1,7)
    for r in OPENINGS: op.append(r)
    for row in op.iter_rows(min_row=2):
        for c in row: c.font=Font(color=BLUE)
    st=wb.create_sheet("Settings"); st.append(["Parameter","Value"]); style_header(st,1,2)
    for r in SETTINGS: st.append(r)
    for row in st.iter_rows(min_row=2): row[1].font=Font(color=BLUE); row[1].fill=PatternFill("solid",fgColor=YELLOW)
    rt=wb.create_sheet("Rates"); rt.append(["Key","Description","Unit","Rate (INR)"]); style_header(rt,1,4)
    for r in RATES: rt.append(r)
    for row in rt.iter_rows(min_row=2): row[3].font=Font(color=BLUE); row[3].fill=PatternFill("solid",fgColor=YELLOW)
    ins=wb.create_sheet("Instructions")
    for line in ["Edit blue cells in Rooms and Openings.","Enter dimensions in feet in the Rooms sheet.","Update yellow rate cells using current local supplier / SOR rates.","Generate BOQ and review all assumptions before using the estimate."]: ins.append([line])
    ins.column_dimensions["A"].width=110
    wb.save(path); return path

def read_input(path):
    wb=load_workbook(path,data_only=True)
    if "Rooms" not in wb.sheetnames: raise ValueError("Input workbook must contain a Rooms sheet.")
    rooms=[]
    for r in wb["Rooms"].iter_rows(min_row=2,values_only=True):
        if not r or not r[0]: continue
        vals=list(r)+[None]*9
        if vals[2] in (None,"") or vals[3] in (None,""): continue
        rooms.append((str(vals[0]),str(vals[1] or "Dry"),float(vals[2]),float(vals[3]),str(vals[4] or "Vitrified"),
                      *[float(x or 0) for x in vals[5:9]]))
    if not rooms: raise ValueError("No valid rooms found. Fill room name, length and breadth.")
    ops=[]
    if "Openings" in wb.sheetnames:
        for r in wb["Openings"].iter_rows(min_row=2,values_only=True):
            if r and r[0] and len(r)>6 and all(x not in (None,"") for x in r[4:7]):
                ops.append((str(r[0]),str(r[1] or ""),str(r[2] or "Door"),str(r[3] or "Internal"),float(r[4]),float(r[5]),float(r[6])))
    settings={k:v for k,v in SETTINGS}
    if "Settings" in wb.sheetnames:
        for r in wb["Settings"].iter_rows(min_row=2,values_only=True):
            if r and r[0] in settings and r[1] is not None: settings[r[0]]=float(r[1])
    rates={k:v for k,_,_,v in RATES}
    if "Rates" in wb.sheetnames:
        for r in wb["Rates"].iter_rows(min_row=2,values_only=True):
            if r and r[0] in rates and isinstance(r[3],(int,float)): rates[r[0]]=float(r[3])
    return rooms,ops,settings,rates

def build_boq(rooms,ops,settings,rates,out_path,project="Residential Project"):
    sqm=.092903; ft=.3048
    area=sum(r[2]*r[3] for r in rooms); area_m=area*sqm
    baths=sum(1 for r in rooms if r[1].lower()=="bath"); wet=sum(1 for r in rooms if r[1].lower() in ("bath","wet","balcony"))
    ext_len=2*(area*1.25*1.6)**.5* (area*1.25/((area*1.25*1.6)**.5))**0 # shape proxy
    ext_len=2*(2.0*(area*1.25/2.0)**.5)*ft
    room_perim=sum(2*(r[2]+r[3])*ft for r in rooms)
    int_len=max((room_perim-ext_len)/2,0)
    ext_open=sum(o[4]*o[5]*o[6] for o in ops if o[3].lower()=="external")
    int_open=sum(o[4]*o[5]*o[6] for o in ops if o[3].lower()=="internal")
    open_cat={cat:sum(o[4]*o[5]*o[6] for o in ops if o[2].lower()==cat.lower()) for cat in ("Main Door","Door","Bath Door","Window","Ventilator")}
    height=settings["Floor-to-ceiling height (m)"]
    ext_wall=max(ext_len*height-ext_open,0)*settings["External wall thickness (m)"]
    int_wall=max(int_len*height-int_open,0)*settings["Internal wall thickness (m)"]
    wet_area=sum(r[2]*r[3]*sqm for r in rooms if r[1].lower() in ("bath","wet","balcony"))
    dry_vit=sum(r[2]*r[3]*sqm for r in rooms if r[4].lower()=="vitrified")
    dry_anti=sum(r[2]*r[3]*sqm for r in rooms if r[4].lower()=="anti-skid")
    perims={t:sum(2*(r[2]+r[3])*ft for r in rooms if r[1].lower()==t) for t in ("dry","bath","wet","balcony")}
    light=sum(r[5] for r in rooms); fans=sum(r[6] for r in rooms); sockets=sum(r[7] for r in rooms); power=sum(r[8] for r in rooms)
    items=[
    ("A","Masonry","External 230 mm wall masonry","brick230","cum",ext_wall,"Approximate wall length × height less openings"),
    ("A","Masonry","Internal 115 mm partition masonry","brick115","sqm",max(int_len*height-int_open,0),"Approximate internal wall area"),
    ("B","Plastering","Internal wall plaster","plin","sqm",max((room_perim-int_len)*height,0),"Approximate internal wall faces"),
    ("B","Plastering","External wall plaster","pext","sqm",max(ext_len*(height+.15)-ext_open,0),"External wall face area"),
    ("B","Plastering","Ceiling plaster","pceil","sqm",area_m,"Room floor area proxy"),
    ("C","Flooring & tiling","Vitrified flooring","vit","sqm",dry_vit,"Rooms with vitrified finish"),
    ("C","Flooring & tiling","Anti-skid flooring","anti","sqm",dry_anti,"Rooms with anti-skid finish"),
    ("C","Flooring & tiling","Vitrified skirting","skirt","rm",perims["dry"],"Dry-room perimeter proxy"),
    ("C","Flooring & tiling","Bathroom wall dado","dado","sqm",perims["bath"]*2.1,"Assumed 2.1 m dado height"),
    ("C","Flooring & tiling","Kitchen dado","kdado","sqm",5*.6,"Assumed kitchen platform length × dado height"),
    ("C","Flooring & tiling","Granite kitchen platform","gran","sqm",5*.6,"Assumed 5 m × 0.6 m platform"),
    ("D","Waterproofing","Wet-area waterproofing","wp","sqm",wet_area*1.3,"Floor plus allowance for wall turn-up"),
    ("E","Doors & windows","Main entrance door","d1","sqm",open_cat["Main Door"],"Openings schedule"),
    ("E","Doors & windows","Internal doors","d2","sqm",open_cat["Door"],"Openings schedule"),
    ("E","Doors & windows","Bathroom doors","d3","sqm",open_cat["Bath Door"],"Openings schedule"),
    ("E","Doors & windows","Windows","win","sqm",open_cat["Window"],"Openings schedule"),
    ("E","Doors & windows","Ventilators","vent","sqm",open_cat["Ventilator"],"Openings schedule"),
    ("F","Painting","Internal painting","pint","sqm",max((room_perim-int_len)*height,0),"Approximate internal wall area"),
    ("F","Painting","Ceiling painting","pceilp","sqm",area_m,"Room floor area proxy"),
    ("F","Painting","Exterior painting","pextp","sqm",max(ext_len*(height+.15)-ext_open,0),"External wall area proxy"),
    ("G","Plumbing","EWC with cistern","ewc","nos",baths,"One per bathroom"),
    ("G","Plumbing","Wash basin","wb","nos",baths,"One per bathroom"),
    ("G","Plumbing","Kitchen sink","sink","nos",1,"One assumed kitchen sink"),
    ("G","Plumbing","Shower / CP fittings","shower","set",baths,"One per bathroom"),
    ("G","Plumbing","Concealed plumbing","plumb","set",baths+1,"Bathrooms plus kitchen/utility allowance"),
    ("H","Electrical","Light points","lt","nos",light,"From room schedule"),
    ("H","Electrical","Fan / exhaust points","fan","nos",fans,"From room schedule"),
    ("H","Electrical","5A sockets","s5","nos",sockets,"From room schedule"),
    ("H","Electrical","15A power points","s15","nos",power,"From room schedule"),
    ("H","Electrical","Distribution board","db","nos",1,"One assumed DB"),
    ("H","Electrical","Earthing set","earth","set",1,"One assumed earthing set")]
    wb=Workbook(); dash=wb.active; dash.title="Dashboard"; sm=wb.create_sheet("Summary"); bq=wb.create_sheet("BOQ")
    rm=wb.create_sheet("Rooms"); ip=wb.create_sheet("Inputs"); rt=wb.create_sheet("Rates"); rd=wb.create_sheet("Read Me")
    bq.append(["Section","Description","Key","Unit","Quantity","Rate (INR)","Amount (INR)","Basis / notes"]); style_header(bq,1,8)
    section_totals={}
    for sec,title,desc,key,unit,qty,basis in items:
        rate=rates.get(key,0); amount=round(qty*rate,2)
        bq.append([title,desc,key,unit,round(qty,2),rate,amount,basis])
        section_totals[title]=section_totals.get(title,0)+amount
    for row in bq.iter_rows(min_row=2):
        for c in row: c.border=Border(bottom=Side(style="thin",color="DDDDDD"))
    sm.append(["Section","Amount (INR)","Share"]); style_header(sm,1,3)
    base=sum(section_totals.values())
    for title,amount in section_totals.items(): sm.append([title,amount,amount/base if base else 0])
    oh=base*settings["Contractor overhead & profit (%)"]; contingency=base*settings["Contingency (%)"]
    pre=base+oh+contingency; gst=pre*settings["GST (%)"]; total=pre+gst
    for row in [["Base cost",base],["Contractor overhead & profit",oh],["Contingency",contingency],["Total before GST",pre],["GST",gst],["GRAND TOTAL (preliminary)",total]]:
        sm.append(row)
    rm.append(["Room","Type","Length (ft)","Breadth (ft)","Area (sq ft)","Area (sqm)","Finish","Lights","Fans","5A sockets","15A points"])
    style_header(rm,1,11)
    for r in rooms: rm.append([r[0],r[1],r[2],r[3],r[2]*r[3],r[2]*r[3]*sqm,r[4],*r[5:9]])
    ip.append(["Assumption","Value"]); style_header(ip,1,2)
    for k,v in settings.items(): ip.append([k,v])
    for k,desc,unit,rate in RATES: rt.append([k,desc,unit,rates.get(k,rate)])
    style_header(rt,1,4)
    notes=["Makaan.ai BOQ Generator — preliminary estimate only.",
    "Rates are illustrative placeholders; replace with current local SOR/DSR or supplier quotations.",
    "Wall lengths, opening quantities and several allowances are approximate. Verify against dimensioned drawings.",
    "RCC frame, foundations and structural design are excluded. A qualified engineer/quantity surveyor must review this BOQ."]
    for n in notes: rd.append([n])
    rd.column_dimensions["A"].width=120
    pie=PieChart(); pie.title="Cost share by section"; pie.add_data(Reference(sm,min_col=2,min_row=1,max_row=1+len(section_totals)),titles_from_data=True); pie.set_categories(Reference(sm,min_col=1,min_row=2,max_row=1+len(section_totals))); dash.add_chart(pie,"A1")
    bar=BarChart(); bar.type="bar"; bar.title="Cost by section"; bar.add_data(Reference(sm,min_col=2,min_row=1,max_row=1+len(section_totals)),titles_from_data=True); bar.set_categories(Reference(sm,min_col=1,min_row=2,max_row=1+len(section_totals))); dash.add_chart(bar,"J1")
    area_chart=BarChart(); area_chart.title="Room areas"; area_chart.add_data(Reference(rm,min_col=5,min_row=1,max_row=1+len(rooms)),titles_from_data=True); area_chart.set_categories(Reference(rm,min_col=1,min_row=2,max_row=1+len(rooms))); dash.add_chart(area_chart,"A18")
    top=BarChart(); top.type="bar"; top.title="Highest BOQ item amounts"; top.add_data(Reference(bq,min_col=7,min_row=1,max_row=min(bq.max_row,11)),titles_from_data=True); top.set_categories(Reference(bq,min_col=2,min_row=2,max_row=min(bq.max_row,11))); dash.add_chart(top,"J18")
    dash["A36"]="Project"; dash["B36"]=project; dash["A37"]="Grand total (INR)"; dash["B37"]=total; dash["A38"]="Built-up area (sq ft)"; dash["B38"]=settings["Built-up area (sq ft)"]
    dash["A39"]="Cost per sq ft (INR)"; dash["B39"]=round(total/settings["Built-up area (sq ft)"],2) if settings["Built-up area (sq ft)"] else 0
    for ws in wb.worksheets:
        ws.freeze_panes="A2"
        for col in ws.columns:
            letter=get_column_letter(col[0].column); width=min(max(max(len(str(c.value or "")) for c in col)+2,12),48)
            ws.column_dimensions[letter].width=max(ws.column_dimensions[letter].width or 0,width)
    wb.calculation.fullCalcOnLoad=True; wb.save(out_path); return out_path

def run(input_path,out_path=None,project=None,log=print):
    rooms,ops,settings,rates=read_input(input_path)
    out_path=out_path or os.path.join(os.path.dirname(os.path.abspath(input_path)),"BOQ_output.xlsx")
    log("Reading room schedule..."); build_boq(rooms,ops,settings,rates,out_path,project or os.path.basename(input_path))
    log("BOQ workbook saved: "+out_path); return out_path

def gui():
    root=tk.Tk(); root.title("Makaan.ai — BOQ Generator"); root.geometry("650x440")
    path=tk.StringVar(); project=tk.StringVar(value="Residential Project")
    tk.Label(root,text="MAKAAN.AI  |  BILL OF QUANTITIES GENERATOR",font=("Arial",16,"bold")).pack(pady=12)
    tk.Label(root,text="1. Choose your completed Excel room schedule").pack(anchor="w",padx=14)
    row=tk.Frame(root); row.pack(fill="x",padx=14)
    tk.Entry(row,textvariable=path).pack(side="left",fill="x",expand=True)
    tk.Button(row,text="Browse",command=lambda:path.set(filedialog.askopenfilename(filetypes=[("Excel workbook","*.xlsx")]))).pack(side="left",padx=6)
    tk.Label(root,text="2. Project name").pack(anchor="w",padx=14,pady=(12,0))
    tk.Entry(root,textvariable=project).pack(fill="x",padx=14)
    logbox=scrolledtext.ScrolledText(root,height=12); logbox.pack(fill="both",expand=True,padx=14,pady=12)
    def log(s): logbox.insert("end",s+"\n"); logbox.see("end"); root.update_idletasks()
    def template():
        p=filedialog.asksaveasfilename(defaultextension=".xlsx",initialfile="BOQ_input_template.xlsx")
        if p: write_template(p); log("Template created: "+p)
    def generate():
        if not path.get(): messagebox.showwarning("BOQ Generator","Select an input workbook first."); return
        p=filedialog.asksaveasfilename(defaultextension=".xlsx",initialfile="BOQ_output.xlsx")
        if not p:return
        try: run(path.get(),p,project.get(),log); messagebox.showinfo("Done","BOQ saved successfully.")
        except Exception as e: log("ERROR: "+str(e)); messagebox.showerror("BOQ Generator",str(e))
    buttons=tk.Frame(root); buttons.pack(pady=(0,12))
    tk.Button(buttons,text="Generate BOQ",width=20,command=generate).pack(side="left",padx=5)
    tk.Button(buttons,text="Save blank input template",width=25,command=template).pack(side="left",padx=5)
    root.mainloop()

if __name__=="__main__":
    parser=argparse.ArgumentParser(); parser.add_argument("input",nargs="?"); parser.add_argument("-o","--output"); parser.add_argument("--template",action="store_true"); parser.add_argument("--project")
    args=parser.parse_args()
    if args.template: write_template("BOQ_input_template.xlsx")
    elif args.input: run(args.input,args.output,args.project)
    else: gui()
