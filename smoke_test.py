from model import read_data,stage1,stage2
x=read_data('ornek_veri.xlsx')
print('loaded',len(x['DEMAND_STOCK']),'demand rows')
p=stage1(x,10)
print('stage1',p['status'],p.get('objective'))
if p['rows']:
 s=stage2(x,p['rows'],5)
 print('stage2',s['status'],'scheduled',len(s['rows']),'shortfalls',len(s['shortfalls']))
