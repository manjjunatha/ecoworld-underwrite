import json, sys
sys.path.insert(0,'/home/claude/work')
from openpyxl import load_workbook
from model_core import run
wb=load_workbook('out/Ecoworld_Underwrite_Model.xlsx',data_only=True)
rx=wb['4_Returns']; cx=wb['3_CashFlow']; sx=wb['5_Sensitivity']
keys=['scen','price','psf_tot','psf_op','psf_diff','price_re','vs_mv','gross1','gross_y','noi1','ey','gsec','spread','capspread','gsec_move','irr','irr_re','hurdle','gap','npv','npv25','npv50','pvtv','tvshare','walk','walk_disc','walk25','walk50','rate_h','walk_rate','walk_psf','be_occ','be_ok','val_gap','moic']
N={k:rx.cell(5+i,2).value for i,k in enumerate(keys)}
assert rx['A5'].value.startswith('Scenario') and rx['A39'].value.startswith('Equity')
row=lambda r:[cx.cell(r,4+t).value for t in range(11)]
N['cf']=dict(rent=row(26),oi=row(27),rev=row(28),opex=row(29),noi=row(30),capex=row(31),cfb=row(32),blend=row(25),ip=row(10),mr=row(11),net=[cx['C34'].value]+[cx.cell(34,4+t).value for t in range(10)],tv=cx['M33'].value)
N['scen_tbl']={nm:[sx.cell(r,c).value for r in range(15,24)] for nm,c in (('Bear',5),('Base',6),('Bull',7))}
N['torn']=[(sx.cell(r-1,1).value.replace(' — input',''),sx.cell(r-1,5).value,sx.cell(r-1,6).value,sx.cell(r,5).value,sx.cell(r,6).value,sx.cell(r,7).value) for r in (28,30,32,34,36,38)]
N['g1']=dict(caps=[sx.cell(42+i,3).value for i in range(8)],gs=[sx.cell(41,4+j).value for j in range(7)],v=[[sx.cell(42+i,4+j).value for j in range(7)] for i in range(8)])
N['g2']=dict(occ=[sx.cell(53+i,3).value for i in range(6)],d=[sx.cell(52,4+j).value for j in range(5)],v=[[sx.cell(53+i,4+j).value for j in range(5)] for i in range(6)])
N['g3']=dict(r=[sx.cell(62+i,3).value for i in range(6)],p=[sx.cell(61,4+j).value for j in range(6)],v=[[sx.cell(62+i,4+j).value for j in range(7)] for i in range(6)])
def solve(f,lo,hi):
    for _ in range(80):
        m=(lo+hi)/2
        if (f(m)<0.115)==(f(lo)<0.115): lo=m
        else: hi=m
    return m
N['flip_g']=solve(lambda x:run(2,g=x)['irr'],0,0.3)
N['flip_cap']=solve(lambda x:run(2,cap=x)['irr'],0.03,0.0775)
N['q9']=run(2,shock=0.3)['irr']; N['q9_bear']=run(2,shock=0.3,g=0.0,d=12)['irr']
N['valuer_like_walk']=run(2,g=0.05,opex=0.08,d=3)['walk']
N['g7']=run(2,g=0.07)['irr']; N['best']=run(2,g=0.07,cap=0.07)['irr']
N['noi_cagr']=(N['cf']['noi'][10]/N['cf']['noi'][0])**0.1-1
N['walk_110']=run(2,disc=0.11)['walk']
N['cap25']=run(2,cap=0.0775)['irr']-run(2,cap=0.08)['irr']
# python vs excel check
o=run(2)
N['_diff']=max(abs(N['irr']-o['irr']),abs(N['walk']-o['walk'])/1e4,max(abs(a-b) for a,b in zip(N['cf']['noi'],o['noi'])))
json.dump(N,open('numbers.json','w'),indent=1,default=str)
print({k:(round(v,5) if isinstance(v,float) else v) for k,v in N.items() if not isinstance(v,(dict,list))})
print([(t[0][:25],round(t[3],4),round(t[4],4),round(t[5])) for t in N['torn']])
for ws in wb:
    for r in ws.iter_rows():
        for c in r:
            if isinstance(c.value,str) and c.value.startswith('CHECK'): print(ws.title, ws.cell(c.row,3).value if ws.title!='4_Returns' else ws.cell(c.row,2).value)
