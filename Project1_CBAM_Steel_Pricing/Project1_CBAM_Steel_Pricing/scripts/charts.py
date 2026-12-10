import json, matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt
N=json.load(open("nums.json")); Y=N["years"]
NAVY="#1F3A5F"; TEAL="#1B8A8F"; GREY="#8A94A0"; RED="#B5473A"
plt.rcParams.update({"font.family":"DejaVu Sans","font.size":10,"axes.spines.top":False,"axes.spines.right":False})
def save(fig,n): fig.tight_layout(); fig.savefig(f"ch/{n}.png",dpi=200); plt.close(fig)

# 1 cost per tonne
fig,ax=plt.subplots(figsize=(7.2,3.6))
ax.plot(Y,N["cost_d"],color=RED,marker="o",lw=2.2,label="Default values (EU default + mark-up)")
ax.plot(Y,N["cost_v"],color=TEAL,marker="o",lw=2.2,label="Verified data (proxy 2.42 tCO2/t)")
ax.fill_between(Y,N["cost_v"],N["cost_d"],color="#E8EDF2",alpha=.8)
for i in (0,1,4,8):
    ax.annotate(f"€{N['cost_d'][i]:.0f}",(Y[i],N["cost_d"][i]),textcoords="offset points",xytext=(0,7),ha="center",color=RED,fontsize=9)
    ax.annotate(f"€{N['cost_v'][i]:.0f}",(Y[i],N["cost_v"][i]),textcoords="offset points",xytext=(0,-14),ha="center",color=TEAL,fontsize=9)
ax.set_ylabel("CBAM cost, € per tonne"); ax.set_ylim(0,540); ax.set_xticks(Y); ax.legend(frameon=False,loc="upper left",fontsize=9)
ax.text(0.99,0.02,"2026: avg. of Q1–Q3 official prices €77.65. 2027+: €85 scenario price.",transform=ax.transAxes,ha="right",fontsize=7.5,color=GREY)
save(fig,"cost")
# 2 % of unit value
fig,ax=plt.subplots(figsize=(7.2,3.6))
import numpy as np
x=np.arange(len(Y)); w=.38
ax.bar(x-w/2,[p*100 for p in N["pct_d"]],w,color=RED,label="Default values")
ax.bar(x+w/2,[p*100 for p in N["pct_v"]],w,color=TEAL,label="Verified data (proxy)")
ax.axhspan(15,22,color="#F3D9A4",alpha=.6,zorder=0); ax.text(8.45,18.5,"GTRI headline\n15–22%",fontsize=8,va="center",ha="left",color="#7A5B12")
ax.set_xticks(x); ax.set_xticklabels(Y); ax.set_ylabel("% of unit value (€665/t)"); ax.set_xlim(-.6,9.6); ax.legend(frameon=False,fontsize=9,loc="upper left")
save(fig,"pct")
# 3 exposure
fig,ax=plt.subplots(figsize=(7.2,3.6))
labs=["EU default\n(4.28)","Default\n+30% (2028+)","Tata Steel\nstandalone","SAIL","Jindal\nSteel","India avg.\n(approx.)","JSW Steel\n(FY26)","AM/NS\nIndia"]
vals=[4.28,5.564,3.20,3.01,2.79,2.54,2.423,2.18]; cols=[RED,RED,GREY,GREY,GREY,GREY,TEAL,TEAL]
b=ax.bar(labs,vals,color=cols)
for r,v in zip(b,vals): ax.text(r.get_x()+r.get_width()/2,v+.07,f"{v:.2f}",ha="center",fontsize=9)
ax.set_ylabel("tCO2 (or tCO2e) per tonne"); ax.set_ylim(0,6.5); plt.setp(ax.get_xticklabels(),fontsize=8)
ax.text(0.99,0.97,"Actuals: Scope 1+2 per tonne of CRUDE steel, FY2024-25 (JSW FY26). Proxies, not CBAM values.",transform=ax.transAxes,ha="right",va="top",fontsize=7.5,color=GREY)
save(fig,"exposure")
# 4 NPV/breakeven
fig,ax=plt.subplots(figsize=(7.2,3.4))
t=np.linspace(0,600,200); sav=N["sav"][1]; cost=25000
ax.plot(t,(sav*t-cost)/1000,color=NAVY,lw=2.2); ax.axhline(0,color=GREY,lw=1)
be=N["be"]; ax.plot([be],[0],"o",color=RED); ax.annotate(f"Breakeven ≈ {be:.0f} t/yr",(be,0),xytext=(be+50,-18),arrowprops=dict(arrowstyle="->",color=RED),color=RED)
ax.set_xlabel("Tonnes shipped to the EU per year"); ax.set_ylabel("Net benefit of verification, € thousand (2027)")
ax.text(0.99,0.05,"Saving €231/t (2027) − annual verification cost €25,000",transform=ax.transAxes,ha="right",fontsize=8,color=GREY)
save(fig,"breakeven")
# 5 imports
fig,ax=plt.subplots(figsize=(7.2,3.2))
ax.bar(["2024","2025","Jan-Sep 2026"],[1.584,0.806,0.713],color=[GREY,NAVY,NAVY],width=.5)
for i,v in enumerate([1.584,0.806,0.713]): ax.text(i,v+.04,f"{v:.2f} Mt",ha="center",fontsize=9)
ax.set_ylabel("EU imports of CN 7208 from India, Mt"); ax.set_ylim(0,2.1)
ax2=ax.twinx(); ax2.spines["top"].set_visible(False)
ax2.plot(["2024","2025","Jan-Sep 2026"],[657,579,544],color=TEAL,marker="s",lw=2); ax2.set_ylim(400,760); ax2.set_ylabel("Customs unit value, €/t",color=TEAL)
for i,v in enumerate([657,579,544]): ax2.annotate(f"€{v}",(i,v),xytext=(8,6),textcoords="offset points",color=TEAL,fontsize=8)
save(fig,"imports")
# 6 pass-through bars
fig,ax=plt.subplots(figsize=(7.2,3.2))
pt=N["pt_rows"]; labs=["Buyer bears all\n(0%)","Even split\n(50%)","Exporter bears all\n(100%)"]
x=np.arange(3); ax.bar(x-.2,[r[3]*100 for r in pt],.4,color=RED,label="Default values"); ax.bar(x+.2,[r[5]*100 for r in pt],.4,color=TEAL,label="Verified data")
for i,r in enumerate(pt):
    ax.text(i-.2,r[3]*100+1,f"{r[3]*100:.1f}%",ha="center",fontsize=9); ax.text(i+.2,r[5]*100+1,f"{r[5]*100:.1f}%",ha="center",fontsize=9)
ax.set_xticks(x); ax.set_xticklabels(labs); ax.set_ylabel("Implied price discount, % (2027)"); ax.legend(frameon=False); ax.set_ylim(0,58)
save(fig,"passthrough")
# 7 destinations
import pandas as pd
ms=pd.read_pickle("eu_by_ms.pkl")
names=["Italy","Belgium","Spain","Denmark","Germany"]; t=[ms.loc[n,"t2025"]/1000 for n in names]
fig,ax=plt.subplots(figsize=(7.2,3.2))
bars=ax.bar(names,t,color=[NAVY,NAVY,NAVY,NAVY,RED])
for r,v in zip(bars,t): ax.text(r.get_x()+r.get_width()/2,v+4,f"{v:,.1f} kt" if v>1 else f"{v*1000:,.0f} t",ha="center",fontsize=9)
ax.set_ylabel("2025 imports of CN 7208 from India, kt"); ax.set_ylim(0,330)
ax.text(0.99,0.95,"EU total 2025: 806 kt. Source: EU Trade Explorer / Eurostat.",transform=ax.transAxes,ha="right",va="top",fontsize=8,color=GREY)
save(fig,"dest")
print("charts ok")
