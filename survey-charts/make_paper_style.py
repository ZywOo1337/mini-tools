from pathlib import Path
from zipfile import ZipFile
from lxml import etree
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.font_manager import fontManager
from matplotlib.ticker import MultipleLocator, FormatStrFormatter

OUT=Path(__file__).parent/'论文插图版'
OUT.mkdir(exist_ok=True)
SRC=Path(r'E:/Wechatfiles/xwechat_files/LOCAL_USER/msg/file/2026-10/高质量做好湖南大学生充分就业服务和管理工作调查问卷－默认报告.docx')
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
with ZipFile(SRC) as z: root=etree.fromstring(z.read('word/document.xml'))
tables=root.findall('w:body/w:tbl',NS)
def read(q):
    rows=[]
    for tr in tables[q-1].findall('w:tr',NS)[1:-1]:
        cs=[''.join(c.xpath('.//w:t/text()',namespaces=NS)) for c in tr.findall('w:tc',NS)]
        rows.append((cs[0],int(cs[1]),float(cs[2].rstrip('%'))))
    return rows
bar,pie=read(11),read(12)
assert sum(x[1] for x in pie)==5033
for row in bar+pie: assert abs(row[1]/5033*100-row[2])<.006
fontManager.addfont('C:/Windows/Fonts/simsun.ttc')
fontManager.addfont('C:/Windows/Fonts/times.ttf')
plt.rcParams.update({'font.family':['Times New Roman','SimSun'],
    'font.size':11,'text.color':'black','axes.labelcolor':'black',
    'axes.linewidth':.8,'xtick.color':'black','ytick.color':'black',
    'axes.unicode_minus':False,'svg.fonttype':'path','pdf.fonttype':42,
    'savefig.facecolor':'white'})

def barplot(ax):
    vals=[r[2] for r in bar]
    ax.bar(range(6),vals,width=.55,color='0.73',edgecolor='black',linewidth=.7)
    ax.set_ylim(0,60)
    ax.set_xlim(-.65,5.65)
    ax.set_xticks(range(6),['职业规划\n前置','法律维权\n教育','心理韧性\n培养','技能迭代\n更新','校友/就业\n社群','畅通求职\n渠道'],fontsize=10.5)
    ax.set_ylabel('选择比例 / %',fontsize=12,labelpad=8)
    ax.yaxis.set_major_locator(MultipleLocator(10))
    ax.yaxis.set_major_formatter(FormatStrFormatter('%d'))
    ax.tick_params(axis='y',direction='in',length=3.5,width=.8,pad=5)
    ax.tick_params(axis='x',length=0,pad=8)
    ax.spines[['top','right']].set_visible(False)
    for i,v in enumerate(vals): ax.text(i,v+1.2,f'{v:.2f}',ha='center',va='bottom',fontsize=11)

def pieplot(ax):
    wedges,texts,nums=ax.pie([r[1] for r in pie],
        labels=['非常好','一般','较差','不清楚/不了解'],
        colors=['0.92','0.73','0.53','white'],
        startangle=90,counterclock=False,labeldistance=1.10,pctdistance=.69,
        autopct=lambda x:f'{x:.2f}%',
        wedgeprops={'edgecolor':'black','linewidth':.7},
        textprops={'fontsize':11,'color':'black'})
    ax.set_aspect('equal')

def export(fig,stem):
    fig.savefig(OUT/f'{stem}.png',dpi=600)
    fig.savefig(OUT/f'{stem}.svg')

fig=plt.figure(figsize=(12.6,5.4),facecolor='white')
barplot(fig.add_axes([.066,.26,.425,.66]))
pieplot(fig.add_axes([.60,.29,.32,.64]))
fig.text(.28,.115,'图1  高校就业服务工作需求（多选）',ha='center',fontsize=12)
fig.text(.765,.115,'图2  校企合作与产教融合模式评价',ha='center',fontsize=12)
fig.text(.28,.055,'注：N=5033；各项选择比例之和可超过100%。',ha='center',fontsize=9)
fig.text(.765,.055,'注：N=5033；单选题。',ha='center',fontsize=9)
fig.savefig(OUT/'论文插图预览.png',dpi=220)
plt.close(fig)

fig=plt.figure(figsize=(7.1,5.3),facecolor='white')
barplot(fig.add_axes([.12,.27,.84,.66]))
fig.text(.54,.115,'图1  高校就业服务工作需求（多选）',ha='center',fontsize=12)
fig.text(.54,.05,'注：N=5033；各项选择比例之和可超过100%；选项名称作简化。',ha='center',fontsize=9)
export(fig,'图1_就业服务需求_柱状图')
plt.close(fig)

fig=plt.figure(figsize=(6.3,5.3),facecolor='white')
pieplot(fig.add_axes([.16,.24,.69,.70]))
fig.text(.5,.115,'图2  校企合作与产教融合模式评价',ha='center',fontsize=12)
fig.text(.5,.05,'注：N=5033；单选题。',ha='center',fontsize=9)
export(fig,'图2_产教融合评价_饼图')
plt.close(fig)
print(OUT)
