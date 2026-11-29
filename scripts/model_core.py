"""Independent Python replica of the Excel model logic (used to audit the workbook and fill data-table caches)."""
FACTS=dict(A=7684894, occ_fact=0.946, R0=103.7, MR0=115.0, wale=6.4, esc=0.15, step=3, cap=0.0775, disc=0.115,
           OI0=28.78+4.81+0.39+0.32, oig=0.05, capex=0.02, exitcost=0.005, price=13125.0, pm=488.7)
ASSUME=dict(g=0.04, occ=0.946, d=6, opex=0.09, mult=2, shock=0.0)
SCEN={1:dict(g=0.0,occ=0.88,d=9,cap=0.085,disc=0.12),2:{},3:dict(g=0.07,occ=0.97,d=3,cap=0.0725,disc=0.1125)}
def irr(fl):
    lo,hi=-0.9,1.0
    for _ in range(300):
        m=(lo+hi)/2; v=sum(c/(1+m)**i for i,c in enumerate(fl))
        lo,hi=(m,hi) if v>0 else (lo,m)
    return m
def run(scen=2, **kw):
    p=dict(FACTS); p.update(ASSUME); p.update(SCEN[scen]); p.update(kw)
    L=p['A']*p['occ']; f=1/(p['mult']*p['wale'])
    e=[]
    for t in range(1,12):
        tgt=max(f,p['shock']) if t==2 else f
        e.append(max(0,min(tgt,1-sum(e))))
    MR=[p['MR0']*(1+p['g'])**(k-1) for k in range(1,12)]
    out=dict(e=e,MR=MR,blend=[],rent=[],oi=[],rev=[],opex=[],noi=[],capex=[],cf=[])
    for t in range(1,12):
        ip=p['R0']*(1+p['esc'])**(t//p['step'])
        unexp=1-sum(e[:t]); coh=0
        for k in range(1,t+1):
            coh+= e[k-1]*(MR[k-1]*(12-p['d'])/12 if k==t else MR[k-1]*(1+p['esc'])**((t-k)//p['step']))
        b=unexp*ip+coh
        rent=L*b*12/1e7; oi=p['OI0']*(1+p['oig'])**(t-1)*p['occ']/p['occ_fact']
        R=rent+oi; ox=p['opex']*R; n=R-ox; cx=p['capex']*R
        for key,v in zip(['blend','rent','oi','rev','opex','noi','capex','cf'],[b,rent,oi,R,ox,n,cx,n-cx]): out[key].append(v)
    tv=out['noi'][10]/p['cap']*(1-p['exitcost'])
    flows=[-p['price']]+out['cf'][:9]+[out['cf'][9]+tv]
    r=p['disc']; pv=sum(flows[i]/(1+r)**i for i in range(1,11))
    out.update(tv=tv,flows=flows,irr=irr(flows),pv=pv,npv=pv-p['price'],walk=pv,ey=out['noi'][0]/p['price'],
               pvtv=tv/(1+r)**10, tvshare=(tv/(1+r)**10)/pv, be_occ=p['occ']*p['price']/pv, disc=r, cap=p['cap'],
               irr_ex_pm=irr([-(p['price']-p['pm'])]+flows[1:]))
    return out
if __name__=='__main__':
    for s in (1,2,3):
        o=run(s); print(s, round(o['irr'],5), round(o['npv'],1), round(o['walk'],1), round(o['ey'],5), round(o['tvshare'],4), round(o['be_occ'],4))
