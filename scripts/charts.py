import json, matplotlib; matplotlib.use('Agg')
import matplotlib.pyplot as plt, numpy as np
from matplotlib.colors import TwoSlopeNorm
N=json.load(open('numbers.json'))
NAVY='#1F3864'; TEAL='#138D90'; GREY='#8C8C8C'; LG='#D9D9D9'; RED='#B03A2E'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':10,'axes.spines.top':False,'axes.spines.right':False,'axes.edgecolor':GREY,'axes.labelcolor':'#333','xtick.color':'#333','ytick.color':'#333'})
def save(fig,n): fig.tight_layout(); fig.savefig(f'charts/{n}.png',dpi=200); plt.close(fig)
# 1 rates
lab=['RBI repo','Entry yield\n(NOI₁ ÷ price)','10Y G-sec','Valuer\ncap rate','Unlevered\nIRR','Hurdle\n(valuer disc.)']
val=[0.055,N['ey'],N['gsec'],0.0775,N['irr'],N['hurdle']]
fig,ax=plt.subplots(figsize=(7.5,3.6)); b=ax.bar(lab,[v*100 for v in val],color=[GREY,RED,NAVY,GREY,TEAL,NAVY],width=0.6)
for r,v in zip(b,val): ax.text(r.get_x()+r.get_width()/2,v*100+0.15,f'{v*100:.2f}%',ha='center',fontsize=9,fontweight='bold')
ax.set_ylabel('%'); ax.set_ylim(0,13); ax.yaxis.grid(True,color=LG); ax.set_axisbelow(True)
ax.set_title(f"Entry yield sits ~{abs(N['spread']):.0f} bp below the 10Y G-sec; IRR sits ~{abs(N['gap']):.0f} bp below the hurdle",fontsize=10,loc='left')
save(fig,'c1_rates')
# 2 waterfall
cf=N['cf']; g=N['gross1']; rent1=cf['rent'][0]; oi=cf['oi'][0]; ox=cf['opex'][0]; noi=cf['noi'][0]
steps=[('Gross in-place\nrent',g,'abs'),('Expiry downtime\n& re-let',rent1-g,'d'),('Other income\n(parking, CAM)',oi,'d'),('Opex (9%)',ox,'d'),('Year-1 NOI',noi,'abs')]
fig,ax=plt.subplots(figsize=(7.5,3.6)); run=0
for i,(l,v,t) in enumerate(steps):
    if t=='abs': ax.bar(i,v,color=NAVY,width=0.6); run=v; y=v
    else:
        bot=run if v>=0 else run+v; ax.bar(i,abs(v),bottom=bot,color=TEAL if v>=0 else RED,width=0.6); run+=v; y=max(run,run-v)
    ax.text(i,(v if t=='abs' else y)+10,f'{v:,.1f}',ha='center',fontsize=9,fontweight='bold')
ax.set_xticks(range(5)); ax.set_xticklabels([s[0] for s in steps]); ax.set_ylim(600,960); ax.set_ylabel('₹ Cr'); ax.yaxis.grid(True,color=LG); ax.set_axisbelow(True)
ax.set_title(f"From rent to NOI: ₹{g:,.0f} Cr gross rent becomes ₹{noi:,.0f} Cr NOI ({N['ey']*100:.2f}% on price)",fontsize=10,loc='left')
save(fig,'c2_waterfall')
# 3 cash flows
yrs=np.arange(1,11); nois=cf['noi'][:10]
fig,ax=plt.subplots(figsize=(7.5,3.6))
ax.bar(yrs,nois,color=NAVY,width=0.6,label='NOI')
ax.bar([10],[cf['tv']/10],bottom=[nois[9]],color=TEAL,width=0.6,label=f"Terminal value ÷ 10 (TV = ₹{cf['tv']:,.0f} Cr)")
for x,v in zip(yrs,nois): ax.text(x,v+15,f'{v:,.0f}',ha='center',fontsize=8)
ax.set_xticks(yrs); ax.set_xticklabels([f'Y{y}' for y in yrs]); ax.set_ylabel('₹ Cr'); ax.legend(frameon=False,fontsize=8,loc='upper left')
ax.yaxis.grid(True,color=LG); ax.set_axisbelow(True)
ax.set_title(f"NOI grows ~{N['noi_cagr']*100:.1f}% a year (₹{cf['noi'][0]:,.0f} → ₹{cf['noi'][10]:,.0f} Cr in Y11); {N['tvshare']*100:.0f}% of value is the exit",fontsize=10,loc='left')
save(fig,'c3_cashflow')
# 4 heatmap
G=N['g1']; v=np.array(G['v'])*100
fig,ax=plt.subplots(figsize=(7.5,3.9))
ax.imshow(v,cmap='RdYlGn',norm=TwoSlopeNorm(vmin=7,vcenter=11.5,vmax=13),aspect='auto')
ax.set_xticks(range(len(G['gs']))); ax.set_xticklabels([f'{x*100:.0f}%' for x in G['gs']]); ax.set_yticks(range(len(G['caps']))); ax.set_yticklabels([f'{x*100:.2f}%' for x in G['caps']])
for i in range(v.shape[0]):
    for j in range(v.shape[1]):
        base=(abs(G['caps'][i]-0.0775)<1e-9 and abs(G['gs'][j]-0.04)<1e-9)
        ax.text(j,i,f'{v[i,j]:.1f}%',ha='center',va='center',fontsize=8,fontweight='bold' if base else 'normal')
        if base: ax.add_patch(plt.Rectangle((j-0.5,i-0.5),1,1,fill=False,ec='black',lw=2))
ax.set_xlabel('Market-rent growth p.a. (assumption)'); ax.set_ylabel('Exit cap rate (assumption)')
ax.set_title('Unlevered IRR — no cell reaches the 11.50% hurdle (box = base case)',fontsize=10,loc='left')
save(fig,'c4_heatmap')
# 5 scenarios
S=N['scen_tbl']; names=['Bear','Base','Bull']
fig,ax=plt.subplots(figsize=(7.5,3.4)); x=np.arange(3)
ax.bar(x-0.18,[S[n][0]*100 for n in names],0.36,color=[RED,TEAL,NAVY],label='Unlevered IRR')
ax.bar(x+0.18,[S[n][1]*100 for n in names],0.36,color=LG,label='Hurdle (scenario discount rate)')
for i,n in enumerate(names):
    ax.text(i-0.18,S[n][0]*100+0.2,f'{S[n][0]*100:.2f}%',ha='center',fontsize=9,fontweight='bold'); ax.text(i+0.18,S[n][1]*100+0.2,f'{S[n][1]*100:.2f}%',ha='center',fontsize=9)
ax.set_xticks(x); ax.set_xticklabels([f"{n}\nWalk-away ₹{S[n][4]:,.0f} Cr" for n in names]); ax.set_ylim(0,16); ax.set_ylabel('%'); ax.legend(frameon=False,fontsize=8,loc='upper center',ncol=2)
ax.yaxis.grid(True,color=LG); ax.set_axisbelow(True); ax.set_title(f"Only the Bull case clears its hurdle — and only by {S['Bull'][2]:.0f} bp",fontsize=10,loc='left')
save(fig,'c5_scenarios')
# 6 tornado
T=[t for t in N['torn'] if not t[0].startswith('Q9')]; T.sort(key=lambda t:t[5]); base=N['irr']*100
fig,ax=plt.subplots(figsize=(7.5,3.4))
def fmt(n,v): return f'{v*100:.2f}%' if 'cap' in n.lower() else (f'{v:.0f} mo' if 'Downtime' in n else f'{v*100:.0f}%')
for i,(n,a,b,ia,ib,sw) in enumerate(T):
    lo,hi=min(ia,ib)*100,max(ia,ib)*100
    ax.barh(i,lo-base,left=base,color=RED,height=0.55); ax.barh(i,hi-base,left=base,color=TEAL,height=0.55)
    ax.text(lo-0.05,i,fmt(n,a if ia<ib else b),ha='right',va='center',fontsize=8); ax.text(hi+0.05,i,fmt(n,b if ib>ia else a),ha='left',va='center',fontsize=8)
ax.axvline(base,color='black',lw=1); ax.axvline(11.5,color=NAVY,lw=1.2,ls='--'); ax.text(11.45,-0.45,'Hurdle 11.50%',fontsize=8,color=NAVY,ha='right')
ax.set_yticks(range(len(T))); ax.set_yticklabels([f'{t[0]}  ({t[5]:.0f} bp)' for t in T]); ax.set_xlim(7.3,12)
ax.set_xlabel('Unlevered IRR, % (others at base)'); ax.set_title('Rent growth moves IRR most; no single driver reaches the hurdle',fontsize=10,loc='left')
save(fig,'c6_tornado')
print('charts ok')
