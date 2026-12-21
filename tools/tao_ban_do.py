import json, math, sys
S=json.load(open(sys.argv[1])); PT=json.load(open(sys.argv[2]))
# canonical display names (khớp tên tỉnh trong file mapping VPBank — 63 tỉnh cũ)
FIX={'VN-39':'Đồng Nai','VN-53':'Bắc Kạn','VN-66':'Hưng Yên','VN-SG':'Hồ Chí Minh','VN-26':'Huế','VN-43':'Bà Rịa Vũng Tàu','VN-CT':'Cần Thơ','VN-HN':'Hà Nội','VN-HP':'Hải Phòng'}
ALIAS={'VN-SG':['TP. Hồ Chí Minh','TP Hồ Chí Minh','Thành phố Hồ Chí Minh','HCM','Sài Gòn'],'VN-26':['Thừa Thiên Huế','Thừa Thiên - Huế','TT Huế'],
       'VN-43':['Bà Rịa - Vũng Tàu','Vũng Tàu'],'VN-55':['Bạc Liêu'],'VN-HN':['TP. Hà Nội'],'VN-DN':['TP. Đà Nẵng'],'VN-HP':['TP. Hải Phòng'],'VN-CT':['TP. Cần Thơ'],
       'VN-14':['Hoà Bình'],'VN-34':['Khánh Hoà'],'VN-21':['Thanh Hoá'],'VN-72':['Đăk Nông'],'VN-33':['Đăk Lăk','Dak Lak']}
LAT0=16.0; K=60.0; c=math.cos(math.radians(LAT0))
X0,Y0=102.05,23.45
px=lambda lon,lat:(round((lon-X0)*c*K,1), round((Y0-lat)*K,1))
def ring(r):
    pts=[px(*p) for p in r]; out=[]; 
    for p in pts:
        if not out or p!=out[-1]: out.append(p)
    s='M'+'L'.join(f'{x:g},{y:g}' for x,y in out)+'Z'; return s
lab={}
for f in PT['features']:
    lab[f['properties']['iso_3166_2']]=px(*f['geometry']['coordinates'])
prov=[]
for f in S['features']:
    p=f['properties']; iso=p['iso_3166_2']; g=f['geometry']
    polys=g['coordinates'] if g['type']=='MultiPolygon' else [g['coordinates']]
    d=''.join(ring(r) for poly in polys for r in poly)
    name=FIX.get(iso, p['name_vi'])
    prov.append(dict(id=iso,n=name,a=ALIAS.get(iso,[]),d=d,c=lab[iso]))
prov.sort(key=lambda z:z['n'])
W=round((117.2-X0)*c*K); H=round((Y0-8.3)*K)
# Quần đảo Hoàng Sa, Trường Sa (vị trí tượng trưng một số đảo chính)
HS=[(111.6,16.83),(112.34,16.83),(111.75,16.53),(112.0,16.45),(111.2,15.78),(112.73,16.67)]
TS=[(114.33,11.43),(114.28,10.38),(114.47,10.72),(115.0,10.0),(113.85,10.17),(112.1,8.65),(114.65,11.05),(115.8,9.9),(116.0,10.75)]
geo=dict(w=W,h=H,prov=prov,hs=[px(*p) for p in HS],ts=[px(*p) for p in TS],
         src='Ranh giới tỉnh (63 tỉnh cũ, trước sáp nhập 2025): Natural Earth (public domain), đã giản lược')
open(sys.argv[3],'w',encoding='utf-8').write('window.VN_MAP='+json.dumps(geo,ensure_ascii=False,separators=(',',':'))+';\n')
print(W,H,len(prov))
