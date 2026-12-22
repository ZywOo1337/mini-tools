from pathlib import Path
from zipfile import ZipFile
from lxml import etree
import csv
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.font_manager import FontProperties
from matplotlib.ticker import PercentFormatter

OUT = Path(__file__).parent
SOURCE = Path(r'E:/Wechatfiles/xwechat_files/LOCAL_USER/msg/file/2026-10/高质量做好湖南大学生充分就业服务和管理工作调查问卷－默认报告.docx')
NS = {'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
with ZipFile(SOURCE) as z:
    root = etree.fromstring(z.read('word/document.xml'))
tables = root.findall('w:body/w:tbl', NS)
def data(i):
    rows=[]
    for row in tables[i-1].findall('w:tr',NS)[1:-1]:
        cells=[''.join(c.xpath('.//w:t/text()',namespaces=NS)) for c in row.findall('w:tc',NS)]
        rows.append((cells[0], int(cells[1]), float(cells[2].rstrip('%'))))
    return rows
bar=data(11)
pie=data(12)
assert sum(r[1] for r in pie)==5033
for row in bar+pie:
    assert abs(row[1]/5033*100-row[2])<.006
font = FontProperties(fname='C:/Windows/Fonts/msyh.ttc')
plt.rcParams.update({'font.family':font.get_name(),'axes.unicode_minus':False,
    'font.size':11, 'text.color':'#263445','axes.labelcolor':'#3E4C59',
    'xtick.color':'#4C5966','ytick.color':'#4C5966','svg.fonttype':'path',
    'pdf.fonttype':42,'savefig.facecolor':'white'})
BLUE='#3E7395'
COLORS=['#3E7395','#66A6A2','#D5A36C','#B9C2CC']
bar_short=['职业规划\n前置','法律维权\n教育','心理韧性\n培养','技能迭代\n更新','校友／就业\n社群','畅通求职\n渠道']
order=sorted(range(6),key=lambda i:-bar[i][1])

def draw_bar(ax):
    vals=[bar[i][2] for i in order]
    bars=ax.bar(range(6),vals,width=.57,color=[('#285775' if j==0 else BLUE) for j in range(6)],zorder=3)
    ax.set_ylim(0,60)
    ax.set_xticks(range(6),[bar_short[i] for i in order],fontsize=10)
    ax.set_yticks(range(0,61,10))
    ax.yaxis.set_major_formatter(PercentFormatter(100,decimals=0))
    ax.set_ylabel('选择比例',labelpad=10)
    ax.set_axisbelow(True)
    ax.grid(axis='y',color='#E5E9ED',linewidth=.7)
    ax.tick_params(axis='both',length=0,pad=9)
    for s in ['top','right']: ax.spines[s].set_visible(False)
    for s in ['left','bottom']: ax.spines[s].set_color('#B9C2CC'); ax.spines[s].set_linewidth(.7)
    for rect,i in zip(bars,order):
        ax.text(rect.get_x()+rect.get_width()/2,rect.get_height()+1.4,
                f'{bar[i][2]:.2f}%',ha='center',va='bottom',fontsize=11,fontweight='bold')
        ax.text(rect.get_x()+rect.get_width()/2,rect.get_height()-3.8,
                f'n={bar[i][1]:,}',ha='center',va='center',fontsize=8.6,color='white')

def draw_pie(ax):
    wedges,_,ats=ax.pie([r[1] for r in pie],startangle=90,counterclock=False,
        colors=COLORS,autopct=lambda p:f'{p:.2f}%',pctdistance=.68,
        wedgeprops={'edgecolor':'white','linewidth':1.8},
        textprops={'fontsize':12,'color':'white','fontweight':'bold'})
    ats[3].set_color('#263445')
    ax.set_aspect('equal')
    labs=[f'{label}    {row[1]:,}人' for label,row in zip(['非常好','一般','较差','不清楚／不了解'],pie)]
    ax.legend(wedges,labs,loc='upper center',bbox_to_anchor=(.5,-.045),
              frameon=False,ncol=2,fontsize=10.3,handlelength=1.1,columnspacing=1.2,labelspacing=1.0)

fig=plt.figure(figsize=(15.6,8.6),facecolor='white')
fig.text(.065,.933,'湖南大学生就业服务调查',fontsize=22,fontweight='bold')
fig.text(.065,.882,'科研风格可视化示例  ·  问卷第11题与第12题',fontsize=11.5,color='#657380')
fig.text(.065,.793,'A   高校就业服务最应加强的工作',fontsize=14,fontweight='bold')
fig.text(.065,.754,'多选题  |  有效作答 N = 5,033  |  按选择比例降序排列',fontsize=10,color='#657380')
fig.text(.615,.793,'B   校企合作／产教融合模式评价',fontsize=14,fontweight='bold')
fig.text(.615,.754,'单选题  |  有效作答 N = 5,033',fontsize=10,color='#657380')
draw_bar(fig.add_axes([.075,.225,.455,.46]))
draw_pie(fig.add_axes([.635,.265,.30,.46]))
fig.text(.065,.105,'注：A图为多选题，各项比例均以本题有效作答人数为分母，合计可超过100%；选项名称作简化。',fontsize=9,color='#657380')
fig.text(.065,.069,'数据来源：《高质量做好湖南大学生充分就业服务和管理工作调查问卷》默认报告，第11、12题。',fontsize=9,color='#657380')
fig.savefig(OUT/'科研风格示例_柱状图与饼图.png',dpi=230)
fig.savefig(OUT/'科研风格示例_柱状图与饼图.svg')
plt.close(fig)

for kind,drawer,title,subtitle in [
    ('柱状图',draw_bar,'高校就业服务最应加强的工作','第11题  ·  多选题  ·  有效作答 N = 5,033'),
    ('饼图',draw_pie,'校企合作／产教融合模式评价','第12题  ·  单选题  ·  有效作答 N = 5,033')]:
    f=plt.figure(figsize=(8.2,6.5),facecolor='white')
    f.text(.10,.92,title,fontsize=17,fontweight='bold')
    f.text(.10,.867,subtitle,fontsize=10,color='#657380')
    if kind=='柱状图':
        drawer(f.add_axes([.115,.21,.80,.56]))
        note='注：多选题，比例合计可超过100%；选项名称作简化。'
    else:
        drawer(f.add_axes([.23,.27,.54,.54]))
        note='注：按各选项作答人数计算比例，保留两位小数。'
    f.text(.10,.073,note,fontsize=9,color='#657380')
    f.text(.10,.035,'来源：湖南大学生就业服务和管理工作调查问卷默认报告。',fontsize=8.5,color='#657380')
    f.savefig(OUT/f'{kind}_600dpi.png',dpi=600)
    f.savefig(OUT/f'{kind}_可编辑.svg')
    plt.close(f)

with (OUT/'示例图表数据.csv').open('w',encoding='utf-8-sig',newline='') as fp:
    writer=csv.writer(fp)
    writer.writerow(['题号','题型','原始选项','人数','比例（%）','有效作答人数'])
    for num,kind,rows in [(11,'多选题',bar),(12,'单选题',pie)]:
        for label,n,p in rows: writer.writerow([num,kind,label,n,f'{p:.2f}',5033])
print('Charts exported:', OUT)
