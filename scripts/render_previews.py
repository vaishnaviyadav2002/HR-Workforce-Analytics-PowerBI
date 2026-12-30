"""Generate verified static previews from independently checked metrics, not Power BI screenshots."""
import json
from pathlib import Path
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
ROOT=Path(__file__).resolve().parents[1]
s=json.loads((ROOT/'reports/verified_metrics.json').read_text())
navy='#17364B'; teal='#187F83'; orange='#C57037'; gray='#586A75'; pale='#F1F6F7'
plt.rcParams.update({'font.family':'DejaVu Sans','font.size':11,'axes.spines.top':False,'axes.spines.right':False,'axes.spines.left':False,'axes.spines.bottom':False,'text.color':navy,'xtick.color':gray,'ytick.color':gray})
def base(title,sub):
    fig=plt.figure(figsize=(14,8),facecolor=pale)
    fig.text(.045,.94,title,fontsize=23,fontweight='bold',color=navy)
    fig.text(.045,.9,sub,fontsize=12,color=gray)
    return fig
def cards(fig,values,y=.775):
    n=len(values); left=.045; gap=.012; width=(.91-(n-1)*gap)/n
    for i,(name,value,color) in enumerate(values):
        x=left+i*(width+gap); a=fig.add_axes([x,y,width,.10]); a.set_facecolor('white'); a.set_xticks([]);a.set_yticks([])
        a.text(.045,.67,name,fontsize=10,color=gray,transform=a.transAxes);a.text(.045,.13,str(value),fontsize=23,fontweight='bold',color=color,transform=a.transAxes)
def bar_labels(ax,bars):
    ax.bar_label(bars,padding=5,color=navy,fontsize=10)
fig=base('Accepted workforce','Fictional HR snapshot • 31 December 2025')
cards(fig,[('Accepted employees',s['accepted_rows'],navy),('Active headcount',s['active_headcount'],teal),('Left employees',s['left_employees'],navy),('Departments',s['active_departments'],teal)])
a=fig.add_axes([.12,.16,.50,.53]); a.set_facecolor('white')
keys=list(s['active_by_department']); vals=list(s['active_by_department'].values()); bars=a.barh(keys,vals,color=teal);a.invert_yaxis();a.set_xlim(0,155);bar_labels(a,bars);a.set_title('Active employees by department',loc='left',fontweight='bold',pad=14);a.tick_params(axis='y',length=0);a.tick_params(axis='x',length=0);a.grid(axis='x',alpha=.15);a.set_axisbelow(True)
b=fig.add_axes([.68,.16,.275,.53]);b.axis('off');b.text(0,1.04,'Accepted workforce by location',fontweight='bold',fontsize=12)
table_rows=[[key,s['location_accepted'][key],s['location_active'][key]] for key in s['location_accepted']]
tbl=b.table(cellText=table_rows,colLabels=['Location','Accepted','Active'],cellLoc='center',colLoc='center',bbox=[0,.35,1,.6]);tbl.auto_set_font_size(False);tbl.set_fontsize(11)
for (row,col),c in tbl.get_celld().items():c.set_edgecolor(pale);c.set_facecolor(navy if row==0 else 'white');c.get_text().set_color('white' if row==0 else navy)
b.text(0,.15,'28 source forms await HR review.',color=orange,fontweight='bold',fontsize=11)
fig.text(.045,.045,'VERIFIED STATIC PREVIEW • Python / SQLite results, not a Power BI screenshot.',fontsize=9,color=gray)
fig.savefig(ROOT/'screenshots/workforce-preview.png',dpi=150,bbox_inches='tight');plt.close(fig)

fig=base('Migration readiness','Six data-quality rules • both stages use the original 503 rows')
cards(fig,[('Raw rows',503,navy),('Accepted',475,teal),('Review',28,orange),('Extra rows',3,orange),('Repaired',18,teal)])
cards(fig,[('Error before',f"{s['before_rate']:.2%}",orange),('Error after',f"{s['after_rate']:.2%}",teal),('Score before',f"{s['before_score']:.2%}",navy),('Score after',f"{s['after_score']:.2%}",teal)],y=.65)
a=fig.add_axes([.175,.15,.75,.43]);a.set_facecolor('white')
mapping={'BadDepartment':'Department','MissingEmail':'Email','MissingPhone':'Phone','MissingDOB':'Birth date','DuplicateID':'Repeated ID','MissingID':'Missing ID'}
k=list(mapping);pos=range(len(k))
bars=a.barh([i-.18 for i in pos],[s['flag_counts_before'][i] for i in k],height=.33,color=orange,label='Before')
bars2=a.barh([i+.18 for i in pos],[s['flag_counts_after'][i] for i in k],height=.33,color=teal,label='After')
a.set_yticks(list(pos),[mapping[i] for i in k]);a.invert_yaxis();a.set_xlim(0,26);bar_labels(a,bars);bar_labels(a,bars2);a.grid(axis='x',alpha=.15);a.set_axisbelow(True);a.legend(loc='lower right',frameon=False);a.set_title('Rows failing each rule',loc='left',fontweight='bold',pad=12);a.tick_params(length=0)
fig.text(.045,.075,'The 18 repaired rows had a fixable department spelling. 28 unresolved forms remain outside the accepted set.',fontsize=11,color=navy)
fig.text(.045,.035,'VERIFIED STATIC PREVIEW • Python / SQLite results, not a Power BI screenshot.',fontsize=9,color=gray)
fig.savefig(ROOT/'screenshots/quality-preview.png',dpi=150,bbox_inches='tight');plt.close(fig)
