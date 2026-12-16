"""Draw the star-schema diagram (screenshots/star_schema.png)."""
from pathlib import Path
import matplotlib; matplotlib.use("Agg")
import matplotlib.pyplot as plt
from matplotlib.patches import FancyBboxPatch
OUT = Path(__file__).resolve().parent.parent / "screenshots" / "star_schema.png"
fig,ax=plt.subplots(figsize=(10,6.6)); ax.set_xlim(0,100); ax.set_ylim(0,66); ax.axis("off")
def box(x,y,w,h,title,fields,color):
    ax.add_patch(FancyBboxPatch((x,y),w,h,boxstyle="round,pad=0,rounding_size=1.2",fc="white",ec=color,lw=2,zorder=2))
    ax.add_patch(FancyBboxPatch((x,y+h-5),w,5,boxstyle="round,pad=0,rounding_size=1.2",fc=color,ec=color,zorder=3))
    ax.text(x+w/2,y+h-2.5,title,ha="center",va="center",color="white",fontsize=11,fontweight="bold",family="Arial",zorder=4)
    for i,(f,key) in enumerate(fields):
        ax.text(x+1.8,y+h-8.3-i*3.2,f,fontsize=8.8,family="Arial",color="#1F2A44" if key else "#1b1f29",fontweight="bold" if key else "normal",zorder=4)
FX,FY,FW,FH=37,8,26,38
box(FX,FY,FW,FH,"FactSales  (5,011)",[("Order ID",0),("Date",1),("ProductKey",1),("RegionKey",1),("ChannelKey",1),("Customer ID",0),("Unit Price",0),("Quantity",0),("Discount %",0)],"#1F2A44")
dims=[(3,38,24,19,"DimDate  (365)",[("Date",1),("Year · Quarter",0),("Month · Month Number",0),("Week Day · Is Weekend",0)],(27,47.5),(FX,40)),
      (73,38,24,19,"DimProduct  (21)",[("ProductKey",1),("Product",0),("Category",0),("List Price",0)],(73,47.5),(FX+FW,36)),
      (3,4,24,16,"DimRegion  (8)",[("RegionKey",1),("Region",0),("Area",0)],(27,12),(FX,22)),
      (73,4,24,16,"DimChannel  (3)",[("ChannelKey",1),("Channel",0),("Channel Type",0)],(73,12),(FX+FW,22))]
for x,y,w,h,t,f,a,b in dims:
    ax.plot([a[0],b[0]],[a[1],b[1]],color="#9AA3AF",lw=1.6,zorder=1)
    left = a[0] < 50
    ax.text(a[0]+(1.2 if left else -1.2),a[1]+1.2,"1",fontsize=9,color="#6B7280",ha="left" if left else "right",family="Arial")
    ax.text(b[0]+(-1.2 if left else 1.2),b[1]+0.8,"*",fontsize=12,color="#6B7280",ha="right" if left else "left",family="Arial")
    box(x,y,w,h,t,f,"#2F6FDE")
ax.text(50,63,"Power BI data model: star schema",ha="center",fontsize=14,fontweight="bold",color="#1F2A44",family="Arial")
ax.text(50,59.5,"1 fact table · 4 dimensions · many-to-one (1 → *) · keys in bold",ha="center",fontsize=9.5,color="#6B7280",family="Arial")
OUT.parent.mkdir(exist_ok=True)
fig.savefig(OUT,dpi=130,bbox_inches="tight",facecolor="white")
