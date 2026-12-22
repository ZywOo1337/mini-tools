from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from lxml import etree
import csv, json, math, textwrap
import numpy as np
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
from matplotlib.font_manager import fontManager, FontProperties
from matplotlib.ticker import MultipleLocator, FormatStrFormatter
from PIL import Image, ImageOps, ImageDraw, ImageFont

BASE=Path(__file__).parent
OUT=BASE/'湖南就业问卷_全套科研图表'
for d in ['高清PNG','矢量SVG','预览']: (OUT/d).mkdir(parents=True,exist_ok=True)
SRC=Path(r'E:/Wechatfiles/xwechat_files/LOCAL_USER/msg/file/2026-10/高质量做好湖南大学生充分就业服务和管理工作调查问卷－默认报告.docx')
NS={'w':'http://schemas.openxmlformats.org/wordprocessingml/2006/main'}
with ZipFile(SRC) as z: root=etree.fromstring(z.read('word/document.xml'))
tables=root.findall('w:body/w:tbl',NS)
assert len(tables)==15
questions={}
pending=None
for el in root.find('w:body',NS):
    if el.tag.endswith('}p'):
        txt=''.join(el.xpath('.//w:t/text()',namespaces=NS))
        if txt.startswith('第') and '题' in txt and '[ ' not in txt:
            import re
            m=re.match(r'第(\d+)题\s+(.*)',txt)
            if m: pending=(int(m[1]),txt)
    elif el.tag.endswith('}tbl') and pending:
        q,txt=pending
        rows=[]
        trs=el.findall('w:tr',NS)
        for tr in trs[1:-1]:
            cs=[''.join(c.xpath('.//w:t/text()',namespaces=NS)) for c in tr.findall('w:tc',NS)]
            rows.append({'original':cs[0],'count':int(cs[1]),'pct':float(cs[2].rstrip('%'))})
        last=[''.join(c.xpath('.//w:t/text()',namespaces=NS)) for c in trs[-1].findall('w:tc',NS)]
        n=int(last[1])
        multi='[多选题]' in txt
        for r in rows: assert abs(r['count']/n*100-r['pct'])<.006,(q,r)
        if not multi: assert sum(r['count'] for r in rows)==n,q
        questions[q]={'question':txt,'multi':multi,'n':n,'rows':rows}
        pending=None

META={
1:('受访者身份构成',['高校管理层/教师','在校学生','应届/往届毕业生','企业/用人单位代表']),
2:('受访者所在学校类型',['双一流高校','普通本科高校','高职高专','不清楚']),
3:('受访者专业领域构成',['理工农医类','人文社科类','经管法类','教育与文化艺术类','其他']),
4:('大学生就业结构性矛盾认知',['择业认知\n功利化','职业定位\n模糊化','服务模式\n固化','专业设置\n滞后于产业','实践能力\n薄弱','就业权益\n保障缺位']),
5:('大学生在就业市场中面临的困难',['学历歧视与\n社会认可度低','技能与岗位\n需求不匹配','吃苦耐劳精神及\n职业稳定性不足','新兴职业\n系统培训不足','优质岗位\n信息渠道不畅','实习实践\n经历不足']),
6:('对大学生从事新就业形态工作的支持态度',['非常支持','比较支持','不太支持','反对']),
7:('受访者自报的毕业后状态',['已签约/已就业','积极求职中','备考中','自主创业/自由职业/灵活就业','暂不就业/在家待业','其他']),
8:('选择当前状态的主要原因',['职业方向明确/已有心仪机会','提升学历/考取证书','以考公考编为目标','找不到对口或满意工作','不感兴趣/考虑转型','家庭允许/不急就业','缺乏求职信心','其他']),
9:('受访者报告的未就业主要障碍',['未找到对口\n或满意岗位','技能能力与\n岗位要求有差距','薪资待遇\n低于预期','工作地点/\n通勤限制','缺乏\n求职技巧','缺乏实习\n实践经验','就业焦虑\n或迷茫','就业信息\n渠道不畅','其他']),
10:('受访者的就业去向偏好',['党政机关/事业单位','国有企业','大型民营/知名企业','中小民营/创业公司','自主创业','灵活就业/自由职业','继续深造','外企','其他']),
11:('高校就业服务工作需求',['职业规划\n前置','法律维权\n教育','心理韧性\n培养','技能迭代\n更新','校友/就业\n社群','畅通求职\n渠道']),
12:('校企合作与产教融合模式评价',['非常好','一般','较差','不清楚/不了解']),
13:('高校专业设置与社会新需求匹配度评价',['匹配度高','基本匹配','匹配度低','脱节严重','不了解']),
14:('高校提供的就业服务举措',['校园招聘会/\n企业宣讲会','求职技能\n培训','企业参观/\n跟岗实习','就业跟踪\n回访','创业指导/\n孵化支持','数字技能\n培训']),
15:('改善大学生就业困境的举措认知',['低年级开设\n职业生涯规划课','行业协会/社区\n拓展就业渠道','调整专业并深化\n校企产教融合','建设省级\n数字化就业平台'])}
fontManager.addfont('C:/Windows/Fonts/simsun.ttc')
fontManager.addfont('C:/Windows/Fonts/times.ttf')
NOTE_FONT=FontProperties(fname='C:/Windows/Fonts/simsun.ttc')
plt.rcParams.update({'font.family':['Times New Roman','SimSun'],'font.size':11,
    'text.color':'black','axes.labelcolor':'black','axes.linewidth':.8,
    'xtick.color':'black','ytick.color':'black','axes.unicode_minus':False,
    'svg.fonttype':'path','savefig.facecolor':'white'})

def barplot(ax,rows,labels):
    vals=[r['pct'] for r in rows]
    ax.bar(range(len(rows)),vals,width=.55,color='0.73',edgecolor='black',linewidth=.7)
    top=math.ceil((max(vals)+7)/10)*10
    ax.set_ylim(0,top)
    ax.set_xlim(-.65,len(rows)-.35)
    ax.set_xticks(range(len(rows)),labels,fontsize=10.5)
    ax.set_ylabel('选择比例 / %',fontsize=12,labelpad=8)
    ax.yaxis.set_major_locator(MultipleLocator(10))
    ax.yaxis.set_major_formatter(FormatStrFormatter('%d'))
    ax.tick_params(axis='y',direction='in',length=3.5,width=.8,pad=5)
    ax.tick_params(axis='x',length=0,pad=8)
    ax.spines[['top','right']].set_visible(False)
    for i,v in enumerate(vals): ax.text(i,v+top*.02,f'{v:.2f}',ha='center',va='bottom',fontsize=11)

def wrap_label(s,width=10):
    return '\n'.join(textwrap.wrap(s,width=width,break_long_words=True,break_on_hyphens=False))

def pieplot(ax,rows,labels,q):
    n=sum(r['count'] for r in rows)
    colors=(['0.92','0.73','0.53','white'] if len(rows)==4 else [str(x) for x in np.linspace(.96,.48,len(rows))])
    wedges,_=ax.pie([r['count'] for r in rows],colors=colors,startangle=90,counterclock=False,
        wedgeprops={'edgecolor':'black','linewidth':.7})
    groups={-1:[],1:[]}
    for i,(w,r,label) in enumerate(zip(wedges,rows,labels)):
        a=np.deg2rad((w.theta1+w.theta2)/2)
        x,y=np.cos(a),np.sin(a)
        pct=r['pct']
        if pct>=4:
            ax.text(.68*x,.68*y,f'{pct:.2f}%',ha='center',va='center',fontsize=11)
        txt=wrap_label(label)+(f'\n{pct:.2f}%' if pct<4 else '')
        side=1 if x>=0 else -1
        groups[side].append({'x':x,'y':y,'txt':txt,'lines':txt.count('\n')+1})
    for side,items in groups.items():
        items.sort(key=lambda it:it['y'])
        if not items: continue
        ys=[it['y']*1.08 for it in items]
        gaps=[.14*(items[i-1]['lines']+items[i]['lines'])/2+.10 for i in range(1,len(items))]
        for i in range(1,len(ys)): ys[i]=max(ys[i],ys[i-1]+gaps[i-1])
        if ys[-1]>1.12:
            offset=ys[-1]-1.12
            ys=[y-offset for y in ys]
        for it,y in zip(items,ys):
            # Thin leaders preserve tiny categories without enlarging their sector.
            ax.plot([it['x'],side*1.10,side*1.23],[it['y'],y,y],color='black',lw=.6)
            ax.text(side*1.27,y,it['txt'],ha='left' if side==1 else 'right',va='center',fontsize=10.5,linespacing=1.25)
    ax.set_aspect('equal')
    ax.set_xlim(-2.16,2.16)
    ax.set_ylim(-1.35,1.35)

manifest=[]
for q,item in questions.items():
    title,labels=META[q]
    rows=item['rows']
    assert len(rows)==len(labels)
    for row,label in zip(rows,labels): row['chart_label']=label.replace('\n','')
    multi=item['multi']
    width=11.2 if q==9 else (8.5 if q in (5,14,15) else 8.0)
    fig=plt.figure(figsize=(width,6.0),facecolor='white')
    if multi:
        barplot(fig.add_axes([.105,.285,.85,.65]),rows,labels)
        suffix='（多选）'
        notes=[f'注：N={item["n"]}；多选题，各项选择比例之和可超过100%。',
               '第15题限选3项；选项名称作简化。' if q==15 else '选项名称作简化，排列顺序与问卷一致。']
        if q==9: notes[1]='原报告本题分母为5033，未单列未就业子样本；选项名称作简化。'
    else:
        pieplot(fig.add_axes([.025,.23,.95,.73]),rows,labels,q)
        suffix=''
        notes=[f'注：N={item["n"]}；单选题，比例四舍五入至两位小数。',
               '选项名称作简化，分类与原报告一致。']
        if q==7: notes[1]='按原报告全部作答者统计，不作为毕业生就业率；选项名称作简化。'
        if q==3: notes[1]='专业分类沿用问卷原有口径；选项名称作简化。'
    fig.text(.53,.142,f'图{q}  {title}{suffix}',ha='center',fontsize=12)
    fig.text(.105,.087,notes[0],fontproperties=NOTE_FONT,fontsize=10.5)
    fig.text(.105,.052,notes[1],fontproperties=NOTE_FONT,fontsize=10.5)
    fig.text(.105,.017,f'来源：湖南大学生就业调查问卷默认报告，第{q}题。',fontproperties=NOTE_FONT,fontsize=10.5)
    kind='柱状图' if multi else '饼图'
    stem=f'图{q:02d}_{title}_{kind}'
    fig.savefig(OUT/'高清PNG'/f'{stem}.png',dpi=600)
    fig.savefig(OUT/'矢量SVG'/f'{stem}.svg')
    preview=Image.open(OUT/'高清PNG'/f'{stem}.png').convert('RGB')
    preview.thumbnail((round(width*130),780),Image.Resampling.LANCZOS)
    preview.save(OUT/'预览'/f'{stem}.png')
    plt.close(fig)
    manifest.append({'question':q,'title':title,'type':kind,'file':stem,'n':item['n']})
    print(f'Finished {q:02d}',flush=True)

with (OUT/'图表数据与原始选项.csv').open('w',encoding='utf-8-sig',newline='') as fp:
    w=csv.writer(fp)
    w.writerow(['题号','原题','题型','原始选项','图中简写','人数','原报告比例（%）','本题有效作答人数'])
    for q,item in questions.items():
        for r in item['rows']: w.writerow([q,item['question'],'多选' if item['multi'] else '单选',r['original'],r['chart_label'],r['count'],f'{r["pct"]:.2f}',item['n']])
(OUT/'使用说明.txt').write_text('湖南大学生就业问卷科研风格可视化\n\n共15张图：9张饼图、6张柱状图，对应问卷第1—15题。\n高清PNG：600 dpi，可插入Word或论文。\n矢量SVG：可无损缩放，适合进一步排版。\n图表数据与原始选项.csv：保留原题、完整选项、简写、人数和比例，便于核对。\n\n统计说明\n1. 各题有效作答人数均为5033，柱状图按原报告人数比例绘制，保留问卷选项顺序。\n2. 多选题以有效作答人数为分母，不按选择次数重新归一化。第15题限选3项。\n3. 饼图按人数确定扇形面积，显示原报告两位小数百分比；舍入可能导致百分比合计不等于100%。极小扇区使用外置标注，不人为放大。\n4. 原报告样本包括在校学生、毕业生、教师及用人单位代表。第7题按全部作答者汇总，不能作为毕业生就业率；第9题虽询问未就业障碍，报告仍列5033为分母，未提供未就业子样本数据。\n5. 第3题专业分类沿用问卷，存在类别范围交叉，不自行合并。\n6. 第16、17题为开放题，报告未给出回答内容，故未绘图。\n7. 仅展示汇总描述统计，未补造交叉分析、误差线、显著性或个体数据。\n\n数据来源：高质量做好湖南大学生充分就业服务和管理工作调查问卷默认报告。\n',encoding='utf-8-sig')
(OUT/'图表目录.json').write_text(json.dumps(manifest,ensure_ascii=False,indent=2),encoding='utf-8')

thumbs=[]
for m in manifest:
    im=Image.open(OUT/'预览'/f'{m["file"]}.png').convert('RGB')
    im.thumbnail((780,600))
    tile=Image.new('RGB',(800,620),'white'); tile.paste(im,((800-im.width)//2,(620-im.height)//2))
    thumbs.append(tile)
for page in range(3):
    sheet=Image.new('RGB',(1600,1860),'white')
    for j,im in enumerate(thumbs[page*6:(page+1)*6]): sheet.paste(im,((j%2)*800,(j//2)*620))
    sheet.save(OUT/'预览'/f'检查页{page+1}.png')
overview=Image.new('RGB',(2400,3100),'white')
for j,im in enumerate(thumbs): overview.paste(im,((j%3)*800,(j//3)*620))
overview.save(OUT/'全部图表预览.png')
print('All charts verified numerically and exported.',flush=True)
