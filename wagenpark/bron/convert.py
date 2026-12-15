# Zet de gegevens uit de Excel (data.json, gemaakt met extract.py) om naar de startgegevens van de nieuwe app (zonder bedragen).
# Gebruik: python3 -I convert.py data.json > startdata.json
import json, sys, uuid
d = json.load(open(sys.argv[1]))
oud = d['oudeLijst']
def basis(nr): return str(nr or '').split('-')[0]
def schoon(x): return ('' if x is None else str(x)).strip()
merkNr, merkKent, constrKent = {}, {}, {}
for r in oud[1:]:
    if not r or not schoon(r[0]).startswith('V'): continue
    m = (schoon(r[2]) + ' ' + schoon(r[3])).strip()
    if schoon(r[0]) and ' ' not in schoon(r[0]): merkNr.setdefault(schoon(r[0]), m)
    if schoon(r[1]) and schoon(r[1]).lower() not in ('x', 'geen'):
        merkKent[schoon(r[1])] = m
        c = schoon(r[4]).lower().replace(' ', '-')
        constrKent[schoon(r[1])] = 'Lease-koop' if 'lease' in c else ('Koop' if 'koop' in c else '')
def uid(): return uuid.uuid4().hex[:16]
V = []
for v in d['voertuigen']:
    kent = schoon(v['kent'])
    x = dict(id=uid(), nr=v['nr'], kent=kent, merk=merkKent.get(kent) or merkNr.get(basis(v['nr']), ''), doel=schoon(v['doel']), ber=schoon(v['ber']),
             constr=v['wijze'], jaar=v['jaar'], inGebruik=None, lev=v['lev'], kred=v['kred'], activa=v['activa'], expl=v['expl'], opm='')
    if v['status'] == 'In gebruik': x['status'] = 'in gebruik'
    else: x.update(status='gepland', vervangJaar=d['lopendJaar'], auto=False)
    V.append(x)
for i in d['vi']:
    if i['reg'] not in ('Koop', 'Lease-koop') or str(i.get('opm') or '').startswith('VERVALLEN'): continue
    oudV = next((x for x in V if basis(x['nr']) == basis(i['nr']) and x['status'] == 'in gebruik'), None)
    V.append(dict(id=uid(), nr=i['nr'], kent='', merk='', doel=schoon(i['doel']), ber=oudV['ber'] if oudV else '', constr=i['reg'], jaar=None, inGebruik=None,
                  lev=i.get('afschr') if i['reg'] == 'Koop' else d['p']['lev'], kred=i['kred'], activa=i['activa'], expl=i['expl'], opm=schoon(i.get('opm')),
                  status='gepland', vervangt=oudV['id'] if oudV else None, vervangJaar=i['jaar'], auto=not i.get('hm')))
for g in d['bg']:
    kent = schoon(g['kent'])
    V.append(dict(id=uid(), nr=g['nr'], kent=kent, merk=merkKent.get(kent, ''), doel=schoon(g['doel']), ber='', constr=constrKent.get(kent, ''), jaar=g['jaar'],
                  inGebruik=None, lev=None, kred=g['kred'], activa=g['activa'], expl=None, opm='', status='buiten gebruik',
                  buitenDatum=str(g['datum']) if g['datum'] else None, reden=''))
log = [dict(t=r[0], wie=r[1], actie=r[2], nr=r[4] or '', tekst=(schoon(r[5]) + ': ' + schoon(r[6]) + ' → ' + schoon(r[7])) if r[5] else '') for r in d['log']]
print(json.dumps(dict(app='wagenpark', versie=2, voertuigen=V, oudeLijst=oud, log=log, gebruikers=[], instellingen=dict(doorschuifVan=d['doorschuifVan'], doorschuifNaar=d['doorschuifNaar']),
                      oudArchief=d['archief']), ensure_ascii=False))
