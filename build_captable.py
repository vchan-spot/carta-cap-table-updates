#!/usr/bin/env python3
"""Build Spot AI's monthly cap-table workbook (3 linked tabs) from a Carta
'summary_cap_detailed_cap_ledgers' export.

Usage: python3 build_captable.py <carta_export.xlsx> <YYYY-MM-DD> "<As of M/D/YYYY>" <out.xlsx>

Produces: Major Investors + Simple Cap Table (both SUMIF/cell-linked) driven off a
per-share-class Detailed Cap source tab, with a live Preferred Conversion Ratio block.
Everything recalculates in Excel/LibreOffice; verify with a headless recalc afterward.
"""
import sys, openpyxl
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from openpyxl.utils import get_column_letter, column_index_from_string as ci

EXPORT, ASOF_ISO, ASOF, OUT = sys.argv[1], sys.argv[2], sys.argv[3], sys.argv[4]
src = openpyxl.load_workbook(EXPORT, data_only=True)
det = src['Detailed Cap Table']; summ = src['Summary Cap Table']

# ---- Detailed Cap Table export columns we keep (primary class cols, no conversion helpers) ----
# export: A id,B name,C CS,D PA1,F PA,H PB,J PB1,L PB2,N PSA1,P PSA2,R PSA3,T PSA4,V opts,W warr,X out,Y fd,Z %o,AA %fd
COLS=[1,2,3,4,6,8,10,12,14,16,18,20,22,23,24,25,26,27]
HDRS=['Stakeholder ID','Name','Common (CS)','Series A-1 (PA1)','Series A (PA)','Series B (PB)','Series B-1 (PB1)',
      'Series B-2 (PB2)','New Series A (PSA1)','Series A-2 (PSA2)','Series A-3 (PSA3)','Series A-4 (PSA4)',
      'Options & RSUs','Common Warrants','Outstanding Shares','Fully Diluted Shares','Outstanding Ownership','Fully Diluted Ownership']
# Detailed output column letter for each share-class key
KEYCOL={'CS':'C','PA1':'D','PA':'E','PB':'F','PB1':'G','PB2':'H','PSA1':'I','PSA2':'J','PSA3':'K','PSA4':'L'}

# stakeholder rows
data=[]
for r in range(6, det.max_row+1):
    name=det.cell(r,2).value
    if name is None: continue
    lbl=str(name)
    if lbl.startswith('Options and RSU') or lbl.startswith('Shares available') or lbl.startswith('Fully diluted') \
       or lbl.startswith('Total Shares') or lbl.startswith('Percentage') or lbl.startswith('Share Class Original'):
        break
    data.append([det.cell(r,c).value for c in COLS])
data.sort(key=lambda x:(-(x[15] or 0), -(x[14] or 0)))
N=len(data)

# ---- read Summary for authorized / cash / options / warrants / safe (dynamic month to month) ----
def find(sub):
    for r in range(5, summ.max_row+1):
        v=summ.cell(r,1).value
        if v and sub.lower() in str(v).lower(): return r
    return None
def sv(r,c): 
    return summ.cell(r,c).value if r else None
CLASSMETA={  # key -> (summary label substring)
 'CS':'Common (CS)','PA1':'Series A-1 Preferred (PA1)','PA':'Series A Preferred (PA)','PB':'Series B Preferred (PB)',
 'PB1':'Series B-1 Preferred (PB1)','PB2':'Series B-2 Preferred (PB2)','PSA1':'New Series A Preferred (PSA1)',
 'PSA2':'Series A-2 Preferred (PSA2)','PSA3':'Series A-3 Preferred (PSA3)','PSA4':'Series A-4 Preferred (PSA4)'}
meta={}
for k,lab in CLASSMETA.items():
    r=find(lab); meta[k]={'auth':sv(r,2),'out':sv(r,3) or 0,'cash':sv(r,7) or 0}
r_opt_out=find('Options and RSUs issued'); r_opt_av=find('Shares available for issuance')
r_warr=find('Common Warrants (WC)'); r_safe=find('SAFE Convertibles'); r_tot=find('Totals')
OPT_AVAIL=sv(r_opt_av,4) or 0; SAFE_CASH=sv(r_safe,7) or 0

# ---- Original Issue Price / Conversion Price row (for conversion ratios) ----
oiprow=None
for r in range(det.max_row,5,-1):
    if str(det.cell(r,2).value or '').startswith('Share Class Original'): oiprow=r; break
CONV=[('Series A-1 (PA1)','D','E'),('Series A (PA)','F','G'),('Series B (PB)','H','I'),('Series B-1 (PB1)','J','K'),
      ('Series B-2 (PB2)','L','M'),('New Series A (PSA1)','N','O'),('Series A-2 (PSA2)','P','Q'),
      ('Series A-3 (PSA3)','R','S'),('Series A-4 (PSA4)','T','U')]
conv=[(nm, det.cell(oiprow,ci(oc)).value, det.cell(oiprow,ci(cc)).value) for nm,oc,cc in CONV] if oiprow else []

# active preferred = preferred classes with outstanding>0 (Common handled separately)
PREF_ORDER=['PSA1','PSA2','PSA3','PSA4','PA1','PA','PB','PB1','PB2']
active_pref=[k for k in PREF_ORDER if meta[k]['out']>0]
PREF_LABEL={'PSA1':'New Series A','PSA2':'Series A-2','PSA3':'Series A-3','PSA4':'Series A-4',
            'PA1':'Series A-1','PA':'Series A','PB':'Series B','PB1':'Series B-1','PB2':'Series B-2'}
CONV_DETAIL_ROW={'Series A-1 (PA1)':0,'Series A (PA)':1,'Series B (PB)':2,'Series B-1 (PB1)':3,'Series B-2 (PB2)':4,
                 'New Series A (PSA1)':5,'Series A-2 (PSA2)':6,'Series A-3 (PSA3)':7,'Series A-4 (PSA4)':8}
PREF_TO_CONVLABEL={'PSA1':'New Series A (PSA1)','PSA3':'Series A-3 (PSA3)','PSA4':'Series A-4 (PSA4)','PSA2':'Series A-2 (PSA2)',
                   'PA1':'Series A-1 (PA1)','PA':'Series A (PA)','PB':'Series B (PB)','PB1':'Series B-1 (PB1)','PB2':'Series B-2 (PB2)'}

# ---------- styling ----------
title=Font(bold=True,size=13,color='1F3864'); sub=Font(italic=True,size=9,color='595959')
bold=Font(bold=True); hfont=Font(bold=True,color='FFFFFF'); hfill=PatternFill('solid',fgColor='1F4E78')
sect=Font(bold=True,color='1F3864'); sectfill=PatternFill('solid',fgColor='D9E1F2'); totfill=PatternFill('solid',fgColor='EEECE1')
ital=Font(italic=True,size=9); thin=Side(style='thin',color='BFBFBF'); box=Border(left=thin,right=thin,top=thin,bottom=thin)
NUM='#,##0'; PCT='0.00%'; PCT3='0.000%'; CUR='$#,##0.00'; RATIO='0.000000'; PRICE='$0.000000'
def sh(ws,row,c1,c2):
    for c in range(c1,c2+1):
        cc=ws.cell(row,c); cc.font=hfont; cc.fill=hfill; cc.border=box
        cc.alignment=Alignment(wrap_text=True,vertical='center',horizontal='center')
    ws.row_dimensions[row].height=30
wb=openpyxl.Workbook(); wb.remove(wb.active)

# ================= Detailed Cap (source) =================
d=wb.create_sheet('Detailed Cap')
d['A1']='Spot AI, Inc. Detailed Cap Table'; d['A1'].font=title
d['A2']=ASOF+' • Source: Carta • per share class • sorted by fully-diluted shares desc'; d['A2'].font=sub
for i,h in enumerate(HDRS): d.cell(4,1+i,h)
sh(d,4,1,len(HDRS))
r=5
for rr in data:
    for i,v in enumerate(rr):
        c=i+1; cell=d.cell(r,c,v)
        if 3<=c<=16 and isinstance(v,(int,float)): cell.number_format=NUM
        if c in (17,18) and isinstance(v,(int,float)): cell.number_format=PCT3
    r+=1
last=4+N; tot=last+2
d.cell(tot,2,'Total (issued)').font=bold; d.cell(tot,2).fill=totfill
for c in range(3,17):
    L=get_column_letter(c); cell=d.cell(tot,c,f'=SUM({L}5:{L}{last})'); cell.number_format=NUM; cell.font=bold; cell.fill=totfill
d.cell(tot,17,f'=O{tot}/O{tot}').number_format=PCT3; d.cell(tot,17).font=bold; d.cell(tot,17).fill=totfill
d.cell(tot,18,f'=P{tot}/P{tot+2}').number_format=PCT3; d.cell(tot,18).font=bold; d.cell(tot,18).fill=totfill
d.cell(tot+1,2,'Options available for grant'); d.cell(tot+1,13,OPT_AVAIL).number_format=NUM
d.cell(tot+2,2,'Company fully diluted (incl. option pool)'); d.cell(tot+2,16,f'=P{tot}+M{tot+1}').number_format=NUM; d.cell(tot+2,16).font=bold
w={'A':18,'B':40}
for c in range(3,19): w[get_column_letter(c)]=15
for col,ww in w.items(): d.column_dimensions[col].width=ww
d.freeze_panes='C5'
DT="'Detailed Cap'"; OUT_TOT=f"{DT}!$O${tot}"; FDCO=f"{DT}!$P${tot+2}"; OPTAVAIL=f"{DT}!$M${tot+1}"

# ================= Major Investors (linked) =================
mi=wb.create_sheet('Major Investors')
mi['B2']='Spot AI'; mi['B2'].font=title
mi['B3']='Summary Capitalization Table — Major Investors'; mi['B3'].font=Font(bold=True,size=11)
mi['B4']=ASOF; mi['B4'].font=sub
cols=['Holder Name','Common']+[PREF_LABEL[k] for k in active_pref]+['Options','Common Warrants','Total Outstanding','Total Fully Diluted','% Outstanding','% Fully Diluted']
for i,l in enumerate(cols): mi.cell(5,2+i,l)
sh(mi,5,2,1+len(cols))
srcletters=['C']+[KEYCOL[k] for k in active_pref]+['M','N','O','P']
COUT=6+len(active_pref); CFD=COUT+1; CPO=CFD+1; CPF=CPO+1
def holder(r,label,crit):
    mi.cell(r,2,label)
    for j,sl in enumerate(srcletters):
        mi.cell(r,3+j,f'=SUMIF({DT}!$B:$B,"{crit}",{DT}!${sl}:${sl})').number_format=NUM
    mi.cell(r,CPO,f'={get_column_letter(COUT)}{r}/{OUT_TOT}').number_format=PCT
    mi.cell(r,CPF,f'={get_column_letter(CFD)}{r}/{FDCO}').number_format=PCT
FOUNDERS=[('Tanuj Thapliyal','Tanuj Thapliyal'),('Sudarshan Bhatija','Sudarshan Bhatija'),('Rishabh Gupta','Rishabh Gupta')]
KEYINV=[('Redpoint Ventures','*Redpoint*'),('Scale Venture Partners VII, L.P.','*Scale Venture Partners*'),
        ('NextEquity Partners II, LLC','*NextEquity*'),('Bessemer Venture Partners','*Bessemer*'),
        ('StepStone Group LP','*StepStone*'),('Qualcomm Ventures LLC','*Qualcomm*'),('AT&T Ventures, LLC','*AT&T*'),
        ('GSBackers','*GSBackers*'),('Cheyenne Ventures Fund 1, LP','*Cheyenne*'),('Pledge Ventures I SCSp','*Pledge*'),
        ('Village Global','*Village Global*'),('Ourcrowd AI, L.P.','*Ourcrowd*')]
mi.cell(6,2,'Founders').font=sect; mi.cell(6,2).fill=sectfill
rr=7
for lab,crit in FOUNDERS: holder(rr,lab,crit); rr+=1
rr+=1; mi.cell(rr,2,'Key Investors').font=sect; mi.cell(rr,2).fill=sectfill; rr+=1
for lab,crit in KEYINV: holder(rr,lab,crit); rr+=1
rr+=1
ao=rr; mi.cell(ao,2,'All Others')
for j,sl in enumerate(srcletters):
    L=get_column_letter(3+j); mi.cell(ao,3+j,f'={DT}!${sl}${tot}-SUM({L}7:{L}{ao-1})').number_format=NUM
mi.cell(ao,CPO,f'={get_column_letter(COUT)}{ao}/{OUT_TOT}').number_format=PCT
mi.cell(ao,CPF,f'={get_column_letter(CFD)}{ao}/{FDCO}').number_format=PCT
tr=ao+2; mi.cell(tr,2,'Total (issued)')
for j,sl in enumerate(srcletters): mi.cell(tr,3+j,f'={DT}!${sl}${tot}').number_format=NUM
mi.cell(tr,CPO,f'={get_column_letter(COUT)}{tr}/{OUT_TOT}').number_format=PCT
mi.cell(tr,CPF,f'={get_column_letter(CFD)}{tr}/{FDCO}').number_format=PCT
for c in range(2,CPF+1): mi.cell(tr,c).font=bold; mi.cell(tr,c).fill=totfill
cr=tr+2; mi.cell(cr,2,'Preferred Conversion Ratio').font=bold
noterow=cr+2
mi.cell(noterow,2,'Note: linked to Detailed Cap via SUMIF (investor entities grouped by wildcard). % Fully Diluted uses company FD base incl. unallocated option pool.').font=ital
db=noterow+2
mi.cell(db,2,'Preferred conversion detail  —  Conversion Ratio = Original Issue Price ÷ Conversion Price').font=sect; mi.cell(db,2).fill=sectfill
for i,h in enumerate(['Series','Orig. Issue Price','Conversion Price','Conversion Ratio (common per pref.)']): mi.cell(db+1,2+i,h).font=bold
base=db+2; ratiocell={}
for idx,(nm,oip,cp) in enumerate(conv):
    row=base+idx; mi.cell(row,2,nm); mi.cell(row,3,oip).number_format=PRICE; mi.cell(row,4,cp).number_format=PRICE
    mi.cell(row,5,f'=C{row}/D{row}').number_format=RATIO; ratiocell[nm]=row
for j,k in enumerate(active_pref):
    col=3+1+j; lab=PREF_TO_CONVLABEL[k]
    if lab in ratiocell:
        mi.cell(cr,col,f'=E{ratiocell[lab]}').number_format=RATIO; mi.cell(cr,col).font=bold
mi.column_dimensions['B'].width=34
for c in range(3,CPF+1): mi.column_dimensions[get_column_letter(c)].width=16
mi.column_dimensions[get_column_letter(CFD)].width=20
mi.freeze_panes='A6'

# ================= Simple Cap Table (linked) =================
s=wb.create_sheet('Simple Cap Table')
s['B2']='Spot AI'; s['B2'].font=title
s['B3']='Summary Capitalization Table'; s['B3'].font=Font(bold=True,size=11)
s['B4']=ASOF; s['B4'].font=sub
for i,l in enumerate(['Share Class','Total Shares Authorized','Total Outstanding Shares','Total Fully Diluted Shares','Total Available for Grant or Issuance','% of Total Outstanding','% of Total Fully Diluted','Cash Raised (USD)']): s.cell(5,2+i,l)
sh(s,5,2,9)
def crow(r,label,key):
    m=meta[key]; auth=m['auth']; cashv=m['cash']; col=KEYCOL[key]
    s.cell(r,2,label)
    if auth is not None: s.cell(r,3,auth).number_format=NUM
    s.cell(r,4,f'={DT}!${col}${tot}').number_format=NUM
    s.cell(r,5,f'={DT}!${col}${tot}').number_format=NUM
    if auth is not None: s.cell(r,6,f'=C{r}-D{r}').number_format=NUM
    s.cell(r,7,f'=D{r}/{OUT_TOT}').number_format=PCT
    s.cell(r,8,f'=E{r}/{FDCO}').number_format=PCT
    if cashv: s.cell(r,9,cashv).number_format=CUR
r=7; crow(r,'Common Stock','CS'); r+=1
s.cell(r+1,2,'Preferred Stock').font=sect; s.cell(r+1,2).fill=sectfill; r+=2
for key,lab in [('PSA1','New Series A'),('PSA2','Series A-2'),('PSA3','Series A-3'),('PSA4','Series A-4'),('PA1','Series A-1 (legacy)'),('PA','Series A (legacy)'),('PB','Series B (legacy)'),('PB1','Series B-1 (legacy)'),('PB2','Series B-2 (legacy)')]:
    crow(r,lab,key); r+=1
s.cell(r,2,'Convertibles').font=sect; s.cell(r,2).fill=sectfill; r+=1
s.cell(r,2,'SAFE Convertibles')
if SAFE_CASH: s.cell(r,9,SAFE_CASH).number_format=CUR
r+=1
s.cell(r,2,'Options & Warrants').font=sect; s.cell(r,2).fill=sectfill; r+=1
s.cell(r,2,'Common Warrants'); s.cell(r,5,f'={DT}!$N${tot}').number_format=NUM; s.cell(r,8,f'=E{r}/{FDCO}').number_format=PCT; r+=1
s.cell(r,2,'Options Outstanding'); s.cell(r,5,f'={DT}!$M${tot}').number_format=NUM; s.cell(r,8,f'=E{r}/{FDCO}').number_format=PCT; r+=1
s.cell(r,2,'Options Available for Grant'); s.cell(r,5,f'={OPTAVAIL}').number_format=NUM; s.cell(r,8,f'=E{r}/{FDCO}').number_format=PCT
r+=2
s.cell(r,2,'Total'); s.cell(r,4,f'={OUT_TOT}').number_format=NUM; s.cell(r,5,f'={FDCO}').number_format=NUM
s.cell(r,7,f'=D{r}/{OUT_TOT}').number_format=PCT; s.cell(r,8,f'=E{r}/{FDCO}').number_format=PCT
s.cell(r,9,f'=SUM(I7:I{r-1})').number_format=CUR
for c in range(2,10): s.cell(r,c).font=bold; s.cell(r,c).fill=totfill
for col,ww in {'B':26,'C':22,'D':22,'E':22,'F':26,'G':16,'H':16,'I':18}.items(): s.column_dimensions[col].width=ww
s.freeze_panes='A6'

wb._sheets.sort(key=lambda x:['Major Investors','Simple Cap Table','Detailed Cap'].index(x.title))
wb.save(OUT)
print('saved',OUT,'| stakeholders',N,'| active preferred',active_pref,'| detail total row',tot)
