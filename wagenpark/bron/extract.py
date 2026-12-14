import openpyxl,json,sys,datetime
f=sys.argv[1]
wb=openpyxl.load_workbook(f,keep_vba=True); wv=openpyxl.load_workbook(f,data_only=True)
def val(ws,c):
    v=wb[ws][c].value
    if isinstance(v,str) and v.startswith('='): return wv[ws][c].value
    return v
D=wb['Dashboard']
st={'lopendJaar':D['C3'].value,'doorschuifVan':D['C12'].value,'doorschuifNaar':D['F12'].value,
 'p':{'aanbet':D['F15'].value,'belet':D['F16'].value,'opbouw':D['F17'].value,'slot':D['F18'].value,'slotJr':D['F19'].value,'lev':D['F20'].value,'lease':D['F22'].value,'btw':D['F23'].value}}
vn=[n for n in wb.sheetnames if n.startswith('In gebruik')][0]
ws=wb[vn]; V=[]
keys=['nr','kred','kent','doel','wijze','ber','jaar','lev','kost','actjr','activa','aanb','bijk','slot','expl','lease','status']
r=5
def rowv(r,deel):
    o={}
    for i,k in enumerate(keys):
        c=ws.cell(r,i+1); v=c.value
        if isinstance(v,str) and v.startswith('='):
            if k in('aanb','bijk','slot') and v in('=p_Slot','=p_Aanbet','=p_Belet+p_Opbouw'): v=v
            else: v=wv[vn].cell(r,i+1).value
        o[k]=v
    o['ctrl']=ws.cell(r,19).value
    return o
while ws.cell(r,1).value: V.append(rowv(r,1)); r+=1
l1=r-1; d2=l1+6; r=d2
while not (isinstance(ws.cell(r,1).value,str) and ws.cell(r,1).value.startswith('Totaal')):
    if ws.cell(r,1).value: V.append(rowv(r,2))
    r+=1
for o in V:
    if o['wijze']=='Lease-koop': o['kost']=None
st['voertuigen']=V
vin=[n for n in wb.sheetnames if n.startswith('Voertuigen komende')][0]
wi=wb[vin]; I=[]; r=5
while wi.cell(r,1).value:
    g=lambda c: wi.cell(r,c).value
    reg=g(4); h=g(8)
    o={'nr':g(1),'kred':g(2),'doel':g(3),'reg':reg,'jaar':g(5),'activa':g(10),'expl':g(11),'opm':g(17),'hm':g(21),'hd':g(23)}
    fill=wi.cell(r,10).fill.fgColor.rgb if wi.cell(r,10).fill and wi.cell(r,10).fill.fill_type else None
    o['activaGeel']= fill in ('FFFFFF00',)
    if reg=='Lease-koop':
        o['std']= isinstance(h,str) and h.startswith('=(p_Aanbet+p_Belet+p_Opbouw+p_Slot)')
        if not o['std']:
            o['ha']=wv[vin].cell(r,18).value; o['hb']=wv[vin].cell(r,19).value; o['hs']=wv[vin].cell(r,20).value
        jl=g(12); o['jlease']=None if (isinstance(jl,str) and 'p_Lease' in jl) else jl
    else:
        o['teact']=h; o['afschr']=g(6); o['jlease']=0
    I.append(o); r+=1
st['vi']=I
wb_=wb['Buiten gebruik']; B=[]; r=5
while wb_.cell(r,1).value:
    vals=[wb_.cell(r,c).value for c in range(1,8)]
    d=vals[5]
    if isinstance(d,datetime.datetime): d=d.strftime('%Y-%m-%d')
    B.append(dict(zip(['nr','kred','kent','doel','jaar','datum','activa'],vals[:5]+[d,vals[6]]))); r+=1
st['bg']=B
L=[]; wl=wb['Wijzigingen']
for row in wl.iter_rows(min_row=2,values_only=True):
    if row[0] is None: continue
    a=list(row); a[0]=a[0].strftime('%Y-%m-%dT%H:%M:%S') if isinstance(a[0],datetime.datetime) else a[0]
    L.append([("" if x is None else x) for x in a])
st['log']=L
A=[]; wa=wb['Archief']
for row in wa.iter_rows(min_row=3,values_only=True):
    if row[0] is None: continue
    a=[(x.strftime('%Y-%m-%dT%H:%M:%S') if isinstance(x,datetime.datetime) else x) for x in row]
    A.append(a)
st['archief']=A
# geschrapt: Stand kolom D
S=wb['Stand']; st['geschrapt']=[S.cell(r,4).value for r in range(2,300) if S.cell(r,4).value]
# oude lijst
wo=wv['Oude lijst voertuigen']; rows=[]
for row in wo.iter_rows(min_row=2,values_only=True):
    rows.append([("" if x is None else (x.strftime('%d-%m-%Y') if isinstance(x,datetime.datetime) else x)) for x in row])
while rows and all(x=="" for x in rows[-1]): rows.pop()
st['oudeLijst']=rows
st['stand']=None
print(json.dumps(st,ensure_ascii=False,default=str))
