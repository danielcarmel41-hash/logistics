"""Clean, manager-friendly Excel report (values only) generated from the recalculated planning workbook."""
import openpyxl, pandas as pd, datetime as dt, warnings
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import BarChart, Reference
warnings.filterwarnings('ignore')
SRC='output/Quarter_End_Truck_Planning_Dashboard.xlsx'; OUT='output/Quarter_End_Truck_Booking_Report.xlsx'
SD='mm-dd-yy'                       # Excel built-in "Short Date"
BLUE='00082E'; AZ='2E8FD6'; SKY='78BAE6'; GR='696969'
wb=openpyxl.load_workbook(SRC,data_only=True)
st=wb['Assumptions & Settings']; REPORT=st['B5'].value; CAPS,CAPD=st['B7'].value,st['B8'].value
def grab(ws,hr,r1,ncol):
    rows=[[c.value for c in r] for r in ws.iter_rows(min_row=hr,max_row=r1,max_col=ncol)]
    return pd.DataFrame(rows[1:],columns=rows[0])
plan=grab(wb['Weekly Booking Plan'],12,411,22); plan=plan[plan['Week start'].notna()&(plan['Week start']!='')].copy()
T=wb['Shipment Tracking']; hdr=[c.value for c in T[5]]
trk=pd.DataFrame([[c.value for c in r] for r in T.iter_rows(min_row=6,max_row=805,max_col=len(hdr))],columns=hdr)
trk=trk[trk['Line ID'].notna()&(trk['Line ID']!='')].copy()
SHORT=[('No pallet','No pallets'),('NOT SYNCED','TT not synced'),('Wrong forwarder','Wrong forwarder'),('Pickup date passed','Pickup date passed'),('No TT','No TT'),('No family','No family type'),('No value','No value'),('No WH closure','No closure data'),('Pickup within','Pickup within 7 days'),('High pallet','High pallet volume'),('Long TT','Long TT'),('Tight WH','Tight buffer'),('Non-standard','Non-standard forwarder')]
def short(r):
    r=str(r or ''); return '; '.join(v for k,v in SHORT if k in r)
ACTION={'No pallets':'Add pallets in Backlog (col BZ)','TT not synced':'Agree delivery date with customer or change document close date','Wrong forwarder':'Change forwarder in system to the rule result','Pickup date passed':'Ship now or re-plan with customer','No TT':'Add transit time','No value':'Add shipment value in SE REP','No closure data':'Get customer warehouse closure dates','No family type':'Add family type in SE REP'}
def nk(d,w,c,cu,a,cg,f):
    return (pd.Timestamp(d).strftime('%Y%m%d') if pd.notna(d) else '',w,c,str(cu)[:30],' '.join(str(a).split())[:30],cg,f)
trk['_k']=[nk(*x) for x in zip(trk['Pickup date (= doc close)'],trk['Sending warehouse'],trk['Country'],trk['Customer'],trk['Delivery address'],trk['DG / Non-DG'],trk['Assigned forwarder (rule)'])]
plan['_k']=[nk(*x) for x in zip(plan['Pickup date (doc close)'],plan['Sending warehouse'],plan['Destination country'],plan['Customer'],plan['Delivery address'],plan['Cargo type'],plan['Forwarder'])]
uq=lambda seq: ', '.join(dict.fromkeys(str(v) for v in seq if v not in (None,'')))
_g=trk.groupby('_k'); ORD={k:uq(v['Order #']) for k,v in _g}; LIN={k:uq(v['Line ID']) for k,v in _g}; PNM={k:uq(v['Part number']) for k,v in _g}
plan['Issue']=plan['Risk reasons (worst line of the stop)'].map(short)
trk['Issue']=trk['Risk reasons'].map(short)
num=lambda s: pd.to_numeric(s,errors='coerce')
# ---------- styles ----------
F=lambda sz=10,b=False,c='232323',i=False: Font(name='Segoe UI',size=sz,bold=b,color=c,italic=i)
HF=F(10,True,'FFFFFF'); HFILL=PatternFill('solid',start_color=BLUE,end_color=BLUE)
thin=Side(style='thin',color='D5DCE8'); BOX=Border(bottom=thin)
RISK={'Red':('F7B6B6','7A0000'),'Orange':('FFD59A','7A4A00'),'Green':('BFE3C8','1D5A33')}
out=openpyxl.Workbook()
def sheet_table(ws,df,widths,datecols=(),numfmt=None,riskcol=None,r0=1,boldcols=()):
    for j,c in enumerate(df.columns):
        x=ws.cell(row=r0,column=j+1,value=c); x.font=HF; x.fill=HFILL; x.alignment=Alignment(wrap_text=True,horizontal='center',vertical='center')
    ws.row_dimensions[r0].height=32
    for i,row in enumerate(df.itertuples(index=False)):
        for j,v in enumerate(row):
            if isinstance(v,pd.Timestamp): v=None if pd.isna(v) else v.to_pydatetime()
            if isinstance(v,float) and pd.isna(v): v=None
            if isinstance(v,float) and v==int(v) and df.columns[j] not in (numfmt or {}): v=int(v)
            c=ws.cell(row=r0+1+i,column=j+1,value=v); c.font=F(9,b=df.columns[j] in boldcols); c.border=BOX
            col=df.columns[j]
            if col in datecols or isinstance(v,dt.datetime): c.number_format=SD; c.alignment=Alignment(horizontal='center')
            elif numfmt and col in numfmt: c.number_format=numfmt[col]
            if riskcol and col==riskcol and v in RISK:
                c.fill=PatternFill('solid',start_color=RISK[v][0],end_color=RISK[v][0]); c.font=F(9,True,RISK[v][1]); c.alignment=Alignment(horizontal='center')
    for j,w in enumerate(widths): ws.column_dimensions[L(j+1)].width=w
    ws.freeze_panes=ws.cell(row=r0+1,column=1)
    ws.auto_filter.ref=f'A{r0}:{L(df.shape[1])}{r0+len(df)}'
    ws.sheet_view.zoomScale=100
def title(ws,text,sub):
    ws['A1']=text; ws['A1'].font=F(16,True,BLUE); ws['A2']=sub; ws['A2'].font=F(9,c=GR)
# ---------- data prep ----------
plan['Trucks to book']=num(plan['TRUCKS TO BOOK']); plan['Pallets']=num(plan['Pallets']); plan['Value']=num(plan['Shipment value (USD)'])
wk=plan.groupby('Week start').apply(lambda g: pd.Series({
 'Delivery stops':len(g),'Order lines':num(g['Lines']).sum(),'Pallets':g['Pallets'].sum(),'Value (USD)':g['Value'].sum(),
 'Trucks DBS':g.loc[g['Forwarder']=='DBS','Trucks to book'].sum(),'Trucks MNT':g.loc[g['Forwarder']=='MNT','Trucks to book'].sum(),
 'TOTAL TRUCKS':g['Trucks to book'].sum(),'of which DG':g.loc[g['Cargo type']=='DG','Trucks to book'].sum(),'of which Non-DG':g.loc[g['Cargo type']!='DG','Trucks to book'].sum(),
 'Red':(g['Risk']=='Red').sum(),'Orange':(g['Risk']=='Orange').sum(),'Green':(g['Risk']=='Green').sum()})).reset_index()
wk['Week start']=pd.to_datetime(wk['Week start']); wk['Week end']=wk['Week start']+pd.Timedelta(days=6)
wk.insert(1,'Week end',wk.pop('Week end')); wk.insert(2,'Week #',wk['Week start'].dt.isocalendar().week.astype(int))
tot=wk.drop(columns=['Week start','Week end','Week #']).sum(); 
peak=wk.loc[wk['TOTAL TRUCKS'].idxmax()]
rep=pd.Timestamp(REPORT)
_rw=wb['SE_REP']; _rh=[c.value for c in _rw[1]]; _ti=_rh.index('Type')
SHIPPED=sum(1 for r in _rw.iter_rows(min_row=2,values_only=True) if r[_ti]=='Shipped')
nxt=plan[(pd.to_datetime(plan['Pickup date (doc close)'])>=rep)&(pd.to_datetime(plan['Pickup date (doc close)'])<=rep+pd.Timedelta(days=7))]
nlines=len(trk); norders=trk['Order #'].nunique()
sync_stops=(plan['Issue'].str.contains('TT not synced')).sum(); sync_lines=trk['Issue'].str.contains('TT not synced').sum()
miss_pal=trk['Issue'].str.contains('No pallets').sum(); wrong=trk['Issue'].str.contains('Wrong forwarder').sum(); noclose=trk['Issue'].str.contains('No closure data').sum(); noval=trk['Issue'].str.contains('No value').sum()
fmt=lambda d: pd.Timestamp(d).strftime('%d/%m/%Y')
# ---------- 1. Managers brief ----------
B=out.active; B.title='Managers brief'; B.sheet_view.showGridLines=False
B.column_dimensions['A'].width=3; B.column_dimensions['B'].width=34; B.column_dimensions['C'].width=110
B['B1']='Quarter-end truck planning'; B['B1'].font=F(18,True,BLUE)
B['B2']=f'Snapshot as of {fmt(REPORT)}  |  all truck numbers are estimates until bookings are confirmed'; B['B2'].font=F(9,c=GR)
rows=[('SECTION','What this report is'),
('Purpose','Shows what leaves the warehouse before quarter end, when, from which warehouse, to which customer and address, with which forwarder - and how many trucks to book each week.'),
('SECTION','The numbers in one view'),
('Scope',f'{norders:,} orders / {nlines:,} order lines, {int(tot["Delivery stops"])} delivery stops, {int(tot["Pallets"]):,} pallets, ${tot["Value (USD)"]/1e6:,.1f}M shipment value.'),
('Trucks to book',f'{int(tot["TOTAL TRUCKS"])} trucks in total: {int(tot["Trucks DBS"])} with DBS and {int(tot["Trucks MNT"])} with MNT ({int(tot["of which DG"])} DG / CSS Battery, {int(tot["of which Non-DG"])} Non-DG).'),
('Peak week',f'Week of {fmt(peak["Week start"])}: {int(peak["TOTAL TRUCKS"])} trucks, {int(peak["Delivery stops"])} stops, {int(peak["Pallets"]):,} pallets.'),
('Next 7 days',f'{len(nxt)} stops / {int(nxt["Trucks to book"].sum())} trucks have a pickup date between {fmt(rep)} and {fmt(rep+pd.Timedelta(days=7))}.'),
('Risk',f'{int(tot["Red"])} stops RED, {int(tot["Orange"])} ORANGE, {int(tot["Green"])} GREEN.'),
('SECTION','How to read it'),
('Weekly overview','One row per week: stops, pallets, value and trucks (DBS / MNT, DG / Non-DG), plus how many stops are red / orange / green. The chart shows trucks per week.'),
('Booking plan','The working list. One row per order line (order, line, P/N). "Truck no." shows which truck of the delivery stop (pickup date + sending warehouse + customer + delivery address + cargo type + forwarder) the line is loaded on: 1, 2 ..., or a range when the line fills several trucks. "Booking plan by stop" gives the truck totals.'),
('By order / Shipment lines','Same data per order and per order line. Exceptions lists only the lines that need action, with what to do.'),
('SECTION','How trucks are counted'),
('Rule','Each stop leaves on its own truck(s), because the orders cannot be consolidated: trucks = pallets / capacity, rounded UP. Capacity is 33 pallets; DG / CSS Battery 9 pallets. DG and Non-DG never share a truck.'),
('Forwarder','MNT: all UK shipments and every battery (CSS Battery and other batteries, any country). DBS: everything else, including CSS-OD accessories. Export: sea / air shipments - forwarder to be decided. Lines whose forwarder in the system differs from this rule are flagged.'),
('SECTION','How dates and risk work'),
('Pickup date','Equals the shipping-document close date. It cannot be brought forward. Weekend / holiday dates move to the previous working day.'),
('Customer closure','Arrival = pickup date + transit time (working days). If arrival lands inside the customer warehouse closure, the stop is RED "TT not synced" and Exceptions shows the latest pickup date that would still fit.'),
('Colours','RED = cannot be planned or will fail (missing pallets / TT, pickup date passed, wrong forwarder, TT not synced). ORANGE = attention, even if the closure is not at risk: pickup within 7 days of the report date (urgency), 20+ pallets on a stop, arrival within 2 days of the closure, long transit time versus the time left, missing value or closure data. GREEN = none of these. The Issue column always states the reason.'),
('SECTION','Open items - decisions or data needed'),
('TT not synced',f'{sync_stops} stops ({sync_lines} lines): delivery would arrive while the customer warehouse is closed. Needs a decision with the customer or a change of the document close date.'),
('Wrong forwarder',f'{wrong} lines already assigned to a forwarder that conflicts with the rule - correct in the system.'),
('Missing data',f'{miss_pal} line without pallets, {noval} lines without value, {noclose} lines for customers with no closure dates. These are listed in Exceptions and were not estimated.'),
('Not included',f'{SHIPPED} lines with Type "Shipped" in SE REP (a shipment already exists) are not planned, and UPS courier lines are not part of the truck plan. Sea / air shipments are marked Export and need no truck.'),
('Assumptions','DG = CSS Battery products (Product Sub-Group "OEM CSS BATTERY"); other batteries are ordinary cargo. Transit times are working days. Pallets come from the previous Backlog file; lines without a Backlog match use quantity / units per pallet from SE REP. TT for lines without a Backlog line comes from the same warehouse + zip route in the Backlog (TT Routes tab of the workbook); lines with neither are flagged. Holidays 25-26 Dec and 1 Jan.')]
r=4
for k,v in rows:
    if k=='SECTION':
        r+=1
        for c in (2,3): B.cell(row=r,column=c).fill=PatternFill('solid',start_color=BLUE,end_color=BLUE)
        B.cell(row=r,column=2,value=v).font=F(10,True,'FFFFFF')
    else:
        a=B.cell(row=r,column=2,value=k); a.font=F(10,True,BLUE); a.alignment=Alignment(vertical='top')
        b=B.cell(row=r,column=3,value=v); b.font=F(10); b.alignment=Alignment(wrap_text=True,vertical='top')
        B.row_dimensions[r].height=15*max(1,-(-len(v)//105))+3
        for c in (2,3): B.cell(row=r,column=c).border=BOX
    r+=1
# ---------- 2. Weekly overview ----------
W=out.create_sheet('Weekly overview'); title(W,'Weekly overview','Per pickup week (Monday start): delivery stops, pallets, value and trucks to book. RED / ORANGE / GREEN count delivery stops.')
wk2=wk.copy()
sheet_table(W,wk2,[16,11,11,10,10,11,14,10,10,12,10,12,7,8,7],datecols=('Week start','Week end'),numfmt={'Value (USD)':'#,##0','Pallets':'#,##0','Order lines':'#,##0'},r0=4,boldcols=('TOTAL TRUCKS',))
n=len(wk2); tr=4+n+1
W.cell(row=tr,column=1,value='TOTAL').font=F(10,True)
for j,c in enumerate(wk2.columns):
    if c in ('Week start','Week end','Week #'): continue
    x=W.cell(row=tr,column=j+1,value=float(tot[c]) if c!='Value (USD)' else float(tot[c])); x.font=F(10,True); x.number_format='#,##0'
for j in range(1,len(wk2.columns)+1): W.cell(row=tr,column=j).fill=PatternFill('solid',start_color='EEF3FA',end_color='EEF3FA')
ci={c:j+1 for j,c in enumerate(wk2.columns)}
for rr in range(5,5+n):
    W.cell(row=rr,column=ci['Red']).fill=PatternFill('solid',start_color='F7B6B6',end_color='F7B6B6')
    W.cell(row=rr,column=ci['Orange']).fill=PatternFill('solid',start_color='FFD59A',end_color='FFD59A')
    W.cell(row=rr,column=ci['Green']).fill=PatternFill('solid',start_color='BFE3C8',end_color='BFE3C8')
ch=BarChart(); ch.type='col'; ch.grouping='stacked'; ch.overlap=100; ch.title='Trucks to book per pickup week'; ch.width=22; ch.height=8.5; ch.roundedCorners=False
ch.add_data(Reference(W,min_col=ci['Trucks DBS'],max_col=ci['Trucks MNT'],min_row=4,max_row=4+n),titles_from_data=True)
ch.set_categories(Reference(W,min_col=1,min_row=5,max_row=4+n))
ch.series[0].graphicalProperties.solidFill=BLUE; ch.series[1].graphicalProperties.solidFill=SKY
ch.x_axis.number_format=SD; ch.x_axis.delete=False; ch.y_axis.delete=False; ch.legend.position='b'; ch.legend.overlay=False
W.add_chart(ch,f'A{tr+3}')
# week x country trucks
m=plan.pivot_table(index='Destination country',columns='Week start',values='Trucks to book',aggfunc='sum',fill_value=0)
m.columns=[pd.Timestamp(c) for c in m.columns]; m['Total']=m.sum(axis=1); m=m.sort_values('Total',ascending=False).reset_index().rename(columns={'Destination country':'Trucks by country'})
r0=tr+3+19
W.cell(row=r0-1,column=1,value='Trucks to book by destination country and week').font=F(12,True,BLUE)
for j,c in enumerate(m.columns):
    x=W.cell(row=r0,column=j+1,value=c.to_pydatetime() if isinstance(c,pd.Timestamp) else c); x.font=HF; x.fill=HFILL; x.alignment=Alignment(horizontal='center')
    if isinstance(c,pd.Timestamp): x.number_format=SD
for i,row in enumerate(m.itertuples(index=False)):
    for j,v in enumerate(row):
        c=W.cell(row=r0+1+i,column=j+1,value=(int(v) if isinstance(v,(int,float)) and not isinstance(v,bool) else v)); c.font=F(9,b=(j==len(row)-1)); c.border=BOX
        if j>0: c.number_format='0;-0;"-"'; c.alignment=Alignment(horizontal='center')
W.freeze_panes='A5'
# ---------- 3. Booking plan ----------
P=out.create_sheet('Booking plan by stop'); title(P,'Booking plan by stop - lines grouped per truck','Trucks to book = whole trucks for that stop (33 pallets; DG 9). Sorted by pickup date. Use the filters in the header row.')
_pu=pd.to_datetime(plan['Pickup date (doc close)']); _cl=pd.to_datetime(plan['Customer WH closes from'])
bp=pd.DataFrame({'Week start':pd.to_datetime(plan['Week start']),'PU week #':pd.to_datetime(plan['Week start']).dt.isocalendar().week.astype(int),'Pickup date':_pu,'Sending warehouse':plan['Sending warehouse'],'Destination':plan['Destination country'],'Customer':plan['Customer'],'Delivery address':plan['Delivery address'],'Order(s)':plan['_k'].map(ORD),'Line(s)':plan['_k'].map(LIN),'P/N':plan['_k'].map(PNM),'Cargo':plan['Cargo type'],'Forwarder':plan['Forwarder'],'Pallets':plan['Pallets'],'TT (days)':num(plan['TT (days)']),'Value (USD)':plan['Value'],'Customer WH closes':_cl,'Days PU to WH closure':(_cl-_pu).dt.days,'Arrival':pd.to_datetime(plan['Arrival if shipped at pickup date']),'Trucks to book':plan['Trucks to book'],'Risk':plan['Risk'],'Issue':plan['Issue']})
sheet_table(P,bp,[11,8,11,13,14,32,46,16,30,30,9,9,8,7,12,12,10,11,9,8,40],datecols=('Week start','Pickup date','Customer WH closes','Arrival'),numfmt={'Value (USD)':'#,##0'},riskcol='Risk',r0=4,boldcols=('Trucks to book',))
P.freeze_panes='G5'
trk['_trucks']=trk['_k'].map(dict(zip(plan['_k'],plan['Trucks to book'])))
tl=trk[trk['Pickup date (= doc close)'].notna()].copy()
_pu2=pd.to_datetime(tl['Pickup date (= doc close)']); _cl2=pd.to_datetime(tl['Binding WH closure start'])
bl=pd.DataFrame({'Week start':pd.to_datetime(tl['Pickup week (Mon)']),'PU week #':pd.to_datetime(tl['Pickup week (Mon)']).dt.isocalendar().week.astype(int),'Pickup date':_pu2,'Sending warehouse':tl['Sending warehouse'],'Destination':tl['Country'],'Customer':tl['Customer'],'Delivery address':tl['Delivery address'],'Order':tl['Order #'],'Line':tl['Line ID'],'P/N':tl['Part number'],'Product':tl['Product (sub-group)'],'Cargo':tl['DG / Non-DG'],'Forwarder':tl['Assigned forwarder (rule)'],'Pallets':num(tl['Pallets']),'TT (days)':num(tl['TT (days)']),'Value (USD)':num(tl['Shipment value (USD)']),'Customer WH closes':_cl2,'Days PU to WH closure':(_cl2-_pu2).dt.days,'Arrival':pd.to_datetime(tl['Arrival if shipped at doc close']),'Stop trucks':tl['_trucks'],'Risk':tl['Risk indicator'],'Issue':tl['Issue']}).sort_values(['Pickup date','Sending warehouse','Destination','Customer','Order','Line'],key=lambda s: s.astype(str) if s.name=='Line' else s)
_tn={}
_tt=tl.assign(_p=num(tl['Pallets']).fillna(0),_cap=tl['DG / Non-DG'].map(lambda c:9 if c=='DG' else 33))
for _k,_g in _tt.groupby('_k'):
    _cum=0
    for _i,_r in _g.sort_values(['_p','Line ID'],ascending=[False,True]).iterrows():
        _p=_r['_p']
        if _p<=0 or pd.isna(_r['_trucks']) or _r['_trucks']<=0: _tn[_i]=None; continue
        _a=int(_cum//_r['_cap'])+1; _b=int(-(-(_cum+_p)//_r['_cap'])); _tn[_i]=_a if _a==_b else f'{_a}\u2013{_b}'; _cum+=_p
bl['Truck no.']=[_tn.get(_i) for _i in bl.index]
bl=bl.drop(columns=['Stop trucks'])
bl=bl[[c for c in bl.columns if c not in ('Truck no.','Risk','Issue')]+['Truck no.','Risk','Issue']]
PL=out.create_sheet('Booking plan'); title(PL,'Booking plan - one row per order line','Each order line on its own row. "Truck no." = which truck of the delivery stop the line is loaded on (1, 2 ...; a range such as 1\u20134 when the line fills several trucks). The stop is the same customer, address, day, warehouse, cargo and forwarder; truck totals are in Booking plan by stop.')
sheet_table(PL,bl,[11,8,11,13,14,32,46,10,15,18,28,9,9,8,7,12,12,10,11,10,8,40],datecols=('Week start','Pickup date','Customer WH closes','Arrival'),numfmt={'Value (USD)':'#,##0'},riskcol='Risk',r0=4,boldcols=('Truck no.',))
PL.freeze_panes='G5'
out.move_sheet('Booking plan',offset=-1)
# ---------- 4. By order ----------
ords=trk.assign(share=num(trk['Truck allocation (share)']),pal=num(trk['Pallets']),val=num(trk['Shipment value (USD)']),rk=trk['Risk indicator'].map({'Red':3,'Orange':2,'Green':1}))
og=ords.groupby(['Order #','Pickup date (= doc close)','DG / Non-DG'],dropna=False).agg(Customer=('Customer','first'),Destination=('Country','first'),Forwarder=('Assigned forwarder (rule)','first'),Lines=('Line ID','size'),Pallets=('pal','sum'),Value=('val','sum'),Trucks=('share','sum'),PN=('Part number',uq),rk=('rk','max')).reset_index()
og['Risk']=og['rk'].map({3:'Red',2:'Orange',1:'Green'}); og=og.sort_values(['Pickup date (= doc close)','Order #'])
O=out.create_sheet('By order'); title(O,'By order','One row per order, pickup date and cargo type. "Trucks" is this order\'s share of the truck(s) - whole numbers when the order has the truck to itself.')
bo=pd.DataFrame({'Order':og['Order #'],'Pickup date':pd.to_datetime(og['Pickup date (= doc close)']),'Customer':og['Customer'],'Destination':og['Destination'],'Cargo':og['DG / Non-DG'],'Forwarder':og['Forwarder'],'P/N':og['PN'],'Lines':og['Lines'],'Pallets':og['Pallets'],'Value (USD)':og['Value'],'Trucks':og['Trucks'],'Risk':og['Risk']})
sheet_table(O,bo,[10,11,32,14,9,9,30,7,8,12,8,8],datecols=('Pickup date',),numfmt={'Value (USD)':'#,##0','Trucks':'0.0#'},riskcol='Risk',r0=4,boldcols=('Trucks',))
# ---------- 5. Exceptions ----------
ex=trk[trk['Issue'].str.contains('No pallets|TT not synced|Wrong forwarder|Pickup date passed|No TT|No value|No closure data|No family')].copy()
def action(i):
    return ' | '.join(ACTION[k] for k in ACTION if k in i)
ex['Action']=ex['Issue'].map(action)
X=out.create_sheet('Exceptions'); title(X,'Exceptions - lines that need action',f'{len(ex)} order lines. Orange-only items (e.g. pickup within 7 days) are not listed here.')
xd=pd.DataFrame({'Order':ex['Order #'],'Line':ex['Line ID'],'Customer':ex['Customer'],'Destination':ex['Country'],'Pickup date':pd.to_datetime(ex['Pickup date (= doc close)']),'Customer WH closes':pd.to_datetime(ex['Binding WH closure start']),'Latest pickup that fits':pd.to_datetime(ex['Latest pickup that meets WH closure']),'P/N':ex['Part number'],'Pallets':num(ex['Pallets']),'Issue':ex['Issue'],'What to do':ex['Action']}).sort_values(['Pickup date','Order'])
sheet_table(X,xd,[10,15,30,13,11,12,13,18,8,38,60],datecols=('Pickup date','Customer WH closes','Latest pickup that fits'),r0=4)
# ---------- 6. Shipment lines ----------
Lg=out.create_sheet('Shipment lines'); title(Lg,'Shipment lines','All order lines from SE REP with the planning result.')
ld=pd.DataFrame({'Line':trk['Line ID'],'Order':trk['Order #'],'Customer':trk['Customer'],'Destination':trk['Country'],'Sending warehouse':trk['Sending warehouse'],'Cargo':trk['DG / Non-DG'],'P/N':trk['Part number'],'Product':trk['Product (sub-group)'],'Pallets':num(trk['Pallets']),'TT (days)':num(trk['TT (days)']),'Value (USD)':num(trk['Shipment value (USD)']),'Pickup date':pd.to_datetime(trk['Pickup date (= doc close)']),'Customer WH closes':pd.to_datetime(trk['Binding WH closure start']),'Forwarder (rule)':trk['Assigned forwarder (rule)'],'Forwarder (system)':trk['Current forwarder (in system)'],'Status':trk['Planning status'],'Risk':trk['Risk indicator']}).sort_values(['Pickup date','Order'])
sheet_table(Lg,ld,[15,10,32,14,13,9,18,28,8,7,12,11,12,10,12,28,8],datecols=('Pickup date','Customer WH closes'),numfmt={'Value (USD)':'#,##0'},riskcol='Risk',r0=4)
for ws in out.worksheets:
    ws.page_setup.orientation='landscape'; ws.page_setup.fitToWidth=1; ws.page_setup.fitToHeight=0
    ws.sheet_properties.pageSetUpPr=openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.sheet_properties.tabColor=BLUE if ws.title in ('Managers brief','Weekly overview') else AZ
out.save(OUT); print(OUT,len(bp),len(og),len(xd),len(ld),'| trucks',tot['TOTAL TRUCKS'])
