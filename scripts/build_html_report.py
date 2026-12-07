"""Builds a self-contained, filterable HTML page from the recalculated dashboard workbook."""
import openpyxl, json, datetime as dt, warnings
warnings.filterwarnings('ignore')
SRC='output/Quarter_End_Truck_Planning_Dashboard.xlsx'; OUT='output/Quarter_End_Truck_Planning.html'
wb=openpyxl.load_workbook(SRC,data_only=True)
def iso(v): return v.strftime('%Y-%m-%d') if isinstance(v,(dt.datetime,dt.date)) else None
def num(v):
    return float(v) if isinstance(v,(int,float)) else None
ISS=[('No pallet','No pallets'),('NOT SYNCED','TT not synced'),('Wrong forwarder','Wrong forwarder'),('Pickup date passed','Pickup date passed'),('No TT','No TT'),('No family','No family type'),('No value','No value'),('No WH closure','No closure data'),('Pickup within','Pickup within 7 days'),('High pallet','High pallet volume'),('Long TT','Long TT'),('Tight WH','Tight buffer'),('Non-standard','Non-standard forwarder')]
ACTION={'No pallets':'Add pallets in Backlog (col BZ)','TT not synced':'Agree delivery date with customer or change document close date','Wrong forwarder':'Change forwarder in system to the rule result','Pickup date passed':'Ship now or re-plan with customer','No TT':'Add transit time','No value':'Add shipment value in SE REP','No closure data':'Get customer warehouse closure dates','No family type':'Add family type in SE REP'}
def shorts(rs): return [v for k,v in ISS if k in (rs or '')]
P=wb['Weekly Booking Plan']; stops=[]
for r in P.iter_rows(min_row=13,max_row=412,max_col=22,values_only=True):
    if r[1] in (None,''): continue
    stops.append(dict(week=iso(r[1]),pickup=iso(r[2]),whs=r[3],country=r[4],customer=r[5],address=r[6],cargo=r[7],fwd=r[8],lines=num(r[9]),pallets=num(r[10]),tt=num(r[11]),value=num(r[12]),closeFrom=iso(r[13]),reopen=iso(r[14]),arrival=iso(r[15]),trucks=num(r[16]),share=num(r[17]),risk=r[20],issue=shorts(r[21])))
T=wb['Shipment Tracking']; hdr=[c.value for c in T[5]]; ix={h:i for i,h in enumerate(hdr)}

lines=[]
for r in T.iter_rows(min_row=6,max_row=805,max_col=len(hdr),values_only=True):
    if r[ix['Line ID']] in (None,''): continue
    g=lambda h: r[ix[h]]
    rs=g('Risk reasons') or ''
    lines.append(dict(id=g('Line ID'),order=g('Order #'),customer=g('Customer'),address=g('Delivery address'),pn=g('Part number'),pnDesc=g('Product (sub-group)'),country=g('Country'),whs=g('Sending warehouse'),family=g('Family type'),cargo=g('DG / Non-DG'),mode=g('Mode'),pallets=num(g('Pallets')),palSrc=g('Pallet source'),tt=num(g('TT (days)')),value=num(g('Shipment value (USD)')),docClose=iso(g('Doc close date')),closeFrom=iso(g('Binding WH closure start')),reopen=iso(g('Binding WH closure end')),arrival=iso(g('Arrival if shipped at doc close')),week=iso(g('Pickup week (Mon)')),fwd=g('Assigned forwarder (rule)'),curFwd=g('Current forwarder (in system)'),fwdCheck=g('Forwarder check'),share=num(g('Truck allocation (share)')),status=g('Planning status'),risk=g('Risk indicator'),issue=shorts(rs),latestFit=iso(g('Latest pickup that meets WH closure')),action=' | '.join(ACTION[k] for k in ACTION if k in shorts(rs))))
def nk(d,w,c,cu,a,cg,f): return (d or '',w,c,str(cu)[:30],' '.join(str(a).split())[:30],cg,f)
from collections import defaultdict
grp=defaultdict(lambda:{'orders':[],'lines':[],'pn':[],'desc':{}})
for l in lines:
    g_=grp[nk(l['docClose'],l['whs'],l['country'],l['customer'],l['address'],l['cargo'],l['fwd'])]
    for k_,v_ in (('orders',l['order']),('lines',l['id']),('pn',l['pn'])):
        if v_ and v_ not in g_[k_]: g_[k_].append(v_)
    if l['pn']: g_['desc'][l['pn']]=l['pnDesc']
for s_ in stops:
    g_=grp.get(nk(s_['pickup'],s_['whs'],s_['country'],s_['customer'],s_['address'],s_['cargo'],s_['fwd']),None)
    s_['orders']=', '.join(map(str,g_['orders'])) if g_ else ''
    s_['lineIds']=', '.join(g_['lines']) if g_ else ''
    s_['pn']=', '.join(g_['pn']) if g_ else ''
    s_['pnDesc']='; '.join(f"{k}: {v}" for k,v in g_['desc'].items()) if g_ else ''
    s_['daysClose']=(dt.date.fromisoformat(s_['closeFrom'])-dt.date.fromisoformat(s_['pickup'])).days if s_['closeFrom'] and s_['pickup'] else None
sk={nk(s_['pickup'],s_['whs'],s_['country'],s_['customer'],s_['address'],s_['cargo'],s_['fwd']):s_ for s_ in stops}
for l in lines:
    s_=sk.get(nk(l['docClose'],l['whs'],l['country'],l['customer'],l['address'],l['cargo'],l['fwd']))
    l['stopTrucks']=s_['trucks'] if s_ else None
    l['stopPallets']=s_['pallets'] if s_ else None
_by=defaultdict(list)
for l in lines:
    if l['stopTrucks'] is not None: _by[nk(l['docClose'],l['whs'],l['country'],l['customer'],l['address'],l['cargo'],l['fwd'])].append(l)
for _k,_ls in _by.items():
    cum=0
    for l in sorted(_ls,key=lambda l:(-(l['pallets'] or 0),str(l['id']))):
        p_=l['pallets'] or 0; cap=9 if l['cargo']=='DG' else 33
        if p_<=0 or not l['stopTrucks']: l['truckNo']=''; continue
        a=int(cum//cap)+1; b=int(-(-(cum+p_)//cap)); l['truckNo']=str(a) if a==b else f"{a}\u2013{b}"; cum+=p_
_rw=wb['SE_REP']; _rh=[c.value for c in _rw[1]]; _ti=_rh.index('Type')
shipped=sum(1 for r in _rw.iter_rows(min_row=2,values_only=True) if r[_ti]=='Shipped')
meta=dict(shippedExcluded=shipped,generated=dt.date.today().isoformat(),reportDate=iso(wb['Assumptions & Settings']['B5'].value),capStd=wb['Assumptions & Settings']['B7'].value,capDG=wb['Assumptions & Settings']['B8'].value)
data=json.dumps(dict(meta=meta,stops=stops,lines=lines),ensure_ascii=False,separators=(',',':'))
import sys
html=open(sys.argv[1] if len(sys.argv)>1 else 'scripts/html_template.html',encoding='utf8').read().replace('/*DATA*/null',data)
OUT=sys.argv[2] if len(sys.argv)>2 else OUT
open(OUT,'w',encoding='utf8').write(html); print(OUT,len(stops),len(lines),len(html)//1024,'KB')
