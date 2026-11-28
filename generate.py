from pathlib import Path
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE, MSO_CONNECTOR
import html

ROOT = Path(__file__).resolve().parent
OUT = ROOT / 'deliverables'
OUT.mkdir(exist_ok=True)
BG='F7F8F5'; INK='20312E'; GREEN='176B5B'; LIME='D6E85B'; MUTED='66736F'; WHITE='FFFFFF'; LINE='D8DFD9'; RED='A84C45'; GOLD='B77A27'
FONT='Microsoft YaHei'
slides = [
('把空间经营成连接机会','招商顾问入职训练｜约 100 分钟 · 虚构业务演练','今天练习一条完整链路：从识别线索到确认房态。所有界面与示例均为虚构。','封面开场，说明课程使用虚构案例，不代表任何实际客户或经营价格。', '封面'),
('今天的 100 分钟','30 页 · 8 个章节 · 一条招商链路','流程总览 8′｜线索分级 12′｜官网处理 10′｜接待挖需 15′｜报价合同 20′｜房态预留 12′｜业绩口径 10′｜Agent 13′','介绍节奏；说明章节练习会沿用同一虚构企业线索，以便贯穿全流程。', '课程地图'),
('工作台：五个页签，一条记录','线索 → 漏斗 → 报价合同 → 房态 → 业绩','业务员工作台的五个页签围绕同一线索协作。每次切换前先确认线索 ID 与当前负责人。','让学员从线索页签开始，沿流程讲清每个页签的输入和输出。强调本页是线框，不是真实系统截图。','工作台'),
('流程不是“带看结束”','获线索 → 判断 → 联系 → 参观 → 方案 → 谈判 → 签约 / 流失','每一步有下一动作、责任人与到期时间；没有下一动作的记录，等于没有跟进计划。','用箭头复述阶段转换；问学员“参观之后最容易漏掉什么”，引出方案及回访计划。','招商流程总览'),
('线索卡片先看三件事','来源｜需求｜下一步','来源决定响应方式；需求决定匹配空间；下一步决定跟进是否可执行。备注写事实和待确认项，不写推断当结论。','展示虚构线索卡。请学员指出三个必读字段，并区分客户原话与顾问判断。','练习'),
('8 种状态：让进度可接力','新线索 · 已联系 · 已预约参观 · 已到访','方案中 · 谈判中 · 已签约 · 已流失','状态描述当前进度，不代替下一步动作。已流失要记录原因；重新激活时按团队规则新建或恢复。','逐一朗读八种状态，解释相邻阶段进入条件。特别说明已预约参观与已到访不能混用。','状态'),
('6 种来源：决定首轮话术','官网入会申请 · 官网参观预约 · 活动','转介绍 · 伙伴推荐 · 主动拓展','来源原样记录，后续才能比较渠道质量。官网入会与参观预约的处理时限一致。','逐项核对六种来源。让学员给每类来源各说一句首轮联系切入点。','来源'),
('A / B / C：分层看事实','A：意向明确且 3 个月内入驻','B：需求真实，时间或决策信息待确认｜C：暂未形成近期需求','A 的规则是虚构训练口径。B、C 是操作分组，不是客户价值标签；新证据出现时及时重评。','强调 A 的两个条件需同时满足；只满足一个不能判 A。说明 B/C 是训练口径，实际部署以正式制度为准。','线索分级'),
('A 级判断：双条件同时成立','意向明确 ＋ 3 个月内入驻 → A','任一条件不确定 → 补问并暂列 B/C','示例均为虚构：计划 2 个月入驻但无明确空间需求，不足以直接判 A。','带学员按两个条件逐项判断；避免把入驻时间单独当成 A 级。此处无价格金额示例。','判断'),
('跟进时限：写到日历里','新线索：按来源时限首次响应','官网入会申请 / 官网参观预约：入池后 1 个工作日内首次联系','其他渠道的团队 SLA 按正式制度配置；本课不虚构统一数字。每次沟通后记下下一动作与时间。','区分工单明确的官网时限与由团队制度配置的其他渠道 SLA，不把训练建议冒充正式承诺。','时限'),
('官网线索：先核对再联系','入会申请 → 核验诉求 → 首次联系','参观预约 → 确认人数 / 时间 → 首次联系','两类线索进入线索池后 1 个工作日内完成首次联系；失败要记录原因并安排重试。','演示从线索池查看创建时间、来源和联系方式状态，再记录首次联系结果。','官网'),
('首次联系：一个清楚的邀约','确认对方诉求 → 给出可选下一步 → 约定回复时间','话术只承诺已确认的信息；空间、价格、档期未确认时说明稍后核实。','请一位学员现场演练 30 秒首电。反馈是否确认需求、提出明确下一步、记录回访时间。','练习时间为课堂安排，不是经营承诺或金额示例。','角色扮演'),
('参观前：把准备做在路上','确认到访时间｜参与人｜关注空间｜无障碍或设备需求','提前核对当日房态；展示空间必须与当前状态一致。','用清单快速检查接待准备，提醒不要把“看起来空着”当作可售状态。','从预约记录模拟准备工作，突出房态实时确认和隐私边界。','接待准备'),
('参观中：问需求，不急着推房','团队规模｜到岗节奏｜协作方式｜预算流程｜决策人','先开放提问，再复述确认；未经确认的需求写为“待确认”。','演示需求挖掘的开放问题和复述确认。预算是客户提供的信息时按授权范围记录，不在课件编造实际客户数据。','说明预算记录遵从组织权限及数据最小化要求。','需求挖掘'),
('参观后：把体验变成方案','到访结论 → 匹配空间 → 缺口问题 → 下一次沟通','24 小时回访作为课堂建议；正式时限以团队制度为准。','提醒学员这条回访时间是训练建议，不属于工单承诺的正式 SLA。为客户发送内容前再次核对房态。','此处明确区分课堂建议和正式规则。','复盘'),
('报价：价格从价目表来','报价单按价目表自动计算','先选空间与计价周期，再核对适用价目表、数量、优惠规则及有效期。','解释顾问不能自行手算改写系统报价；发现数据异常时暂停发送并找主管核对价目表。','不在课件示范具体价格或金额；强调报价来源和审核责任。','报价'),
('折扣权限：超出就审批','折扣超出本人权限 → 主管审批 → 留痕后再出单','未获批：不承诺、不发送、不拆单规避审批。审批通过后引用有效报价单版本。','这是关键控制点。邀请学员复述“先审批、后发送”；说明不能通过拆分优惠绕开权限。','完整重复工单要求：折扣超出本人权限需主管审批。','审批'),
('报价复核：发送前四看','对象与空间｜价目表版本｜折扣审批｜有效期','报价信息变化时重新生成报价单；旧版标记失效，避免多版本并存。','用虚构报价单线框指出四个复核字段，不显示金额，避免将示意内容误认为经营价格。','本页使用无金额字段线框，不构成价格示例。','报价复核'),
('合同：电子签之前做核对','签约主体｜合同版本｜空间与期限｜审批记录','合同从已确认报价单关联生成；电子签状态回写线索，异常交由合同流程处理。','说明电子签是工单指定的合同路径；本课不假设特定供应商或接口行为。','由正式合同模板和授权流程约束实际签署。','合同'),
('从签约到交付：状态要闭环','已签约不等于已交付','确认合同状态 → 确认付款及入驻流程 → 交接运营 → 更新线索与房态','讲清招商顾问和运营交接边界；遇到未完成条件时明确负责人，不提前把房态标为已交付。','提醒“已签约”只表示 CRM 阶段，不代表其他业务流程均已完成。','交接'),
('房态图：按楼层看资源','工位与独立办公室｜状态：空置 / 已预留 / 已签约 / 维修中','颜色辅助辨识，文字标签必须保留，确保投影与打印也可读。','介绍虚构楼层图：行是楼层，列是空间单元；状态同时用文字呈现，不仅靠颜色。','四种状态逐字核对；本页及附带 SVG 均为线框示意。','房态图'),
('预留规则：最长 7 天','预留必须关联线索、空间、责任人与到期时间','最长 7 天；到期前按正式规则续期或释放，不能无期限占位。','讲解预留创建、到期检查和释放。期限上限来自工单，不自行延长。','所有日期与房态均为示意；没有金额示例。','预留'),
('房态变更：先确认再操作','空置 → 已预留 → 已签约','维修中不可作为可用房源；签约、释放与维修状态变更需留痕。','说明不同状态转换需要的业务依据；遇到冲突先核查记录，避免覆盖其他同事操作。','示意状态不代表真实可租资源。','状态流转'),
('业绩口径：可追溯才可复核','线索归属｜来源｜签约状态｜统计周期','具体业绩计算、归因和冲正规则以正式制度为准；跨人协作按规则留痕。','说明课件没有编造业绩提成或金额口径，实际以组织发布的制度文档为准。','所有业绩字段均为口径示意，不表示已存在的薪酬制度。','业绩'),
('看漏斗：找阻塞，不只看总数','阶段数量 → 停留时长 → 下一步缺失 → 需要支持','按渠道、负责人和时间范围查看；数据不足时先修正记录质量再解释趋势。','示范漏斗诊断思路，不呈现虚构转化率或业绩金额，以免被误读为经营数据。','示意漏斗为无数值概念图。','漏斗'),
('招商助理 Agent：起草与复核','AI 起草跟进话术 → 进入复核队列 → 人工确认后发送','不得让 AI 直接对外发送。顾问核对事实、语气、收件对象与授权信息。','逐字强调 AI 话术必须进复核队列，不允许直接对外发送。让学员标出需要人工核验的事实。','演示内容为虚构，不包含真实个人信息。','Agent'),
('AI 不算金额；报价只来自报价单','AI 不计算金额','报价金额只能来自报价单；发现不一致时停止发送并核对价目表。','以一个无数值的错误示例说明 AI 生成内容不能作为报价依据。所有实际金额由报价单系统生成。','再次强调系统边界，避免模型输出被当作价格来源。','Agent边界'),
('综合演练：接住一条官网预约','分级 → 1 个工作日内首次联系 → 参观 → 需求 → 报价审批 → 房态 → 跟进','每一步说出状态、记录字段和下一负责人。','分组演练完整链路；观察时限、审批、房态核验、AI 复核要求是否被执行。','使用虚构角色和无金额数据；不构造真实企业名称。','演练'),
('离场检查：五条工作习惯','记录事实｜明确下一步｜按时联系｜先审批｜人审 AI','线索完整，团队才能接力；任何价格都回到报价单。','请学员选出本周要实践的一条。复习八章关键控制点，收集仍不清楚的制度问题转交主管。','结束并说明正式制度更新时以组织发布版本为准。','结课'),
('承诺清单：回到团队制度','虚构训练规则与正式制度分开','官网首次联系 1 个工作日｜预留最长 7 天｜超权限折扣先审批。其他 SLA、业绩算法与签约细节以正式发布制度为准。','请学员指出哪些规则来自本单范围，哪些具体口径要向主管确认。','制度边界'),
]
slides = [row if len(row)==5 else (row[0],row[1],row[2]+'｜'+row[3],row[4],row[5]) for row in slides]
assert len(slides)==30
prs=Presentation(); prs.slide_width=Inches(13.333); prs.slide_height=Inches(7.5)
blank=prs.slide_layouts[6]
def color(h): return RGBColor.from_string(h)
def textbox(slide, text, x,y,w,h, size=18, col=INK, bold=False, align=PP_ALIGN.LEFT):
    shape=slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h)); tf=shape.text_frame; tf.clear(); tf.word_wrap=True
    tf.margin_left=Inches(.02); tf.margin_right=Inches(.02); tf.margin_top=Inches(.02); tf.margin_bottom=Inches(.02); tf.vertical_anchor=MSO_ANCHOR.MIDDLE
    p=tf.paragraphs[0]; p.alignment=align; r=p.add_run(); r.text=text; r.font.name=FONT; r.font.size=Pt(size); r.font.bold=bold; r.font.color.rgb=color(col)
    return shape
def rect(slide,x,y,w,h,fill,outline=None,rounding=False):
    shp=slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE if rounding else MSO_SHAPE.RECTANGLE, Inches(x),Inches(y),Inches(w),Inches(h)); shp.fill.solid(); shp.fill.fore_color.rgb=color(fill)
    shp.line.color.rgb=color(outline or fill); shp.line.width=Pt(1); return shp
def line(slide,x1,y1,x2,y2,c=LINE,width=1):
    sh=slide.shapes.add_connector(MSO_CONNECTOR.STRAIGHT, Inches(x1), Inches(y1), Inches(x2), Inches(y2)); sh.line.color.rgb=color(c); sh.line.width=Pt(width)
def add_visual(slide,idx,title,callout,chapter):
    # A consistent, content-driven motif: numbered stepping stones and a restrained green/lime palette.
    if idx in (3,4,30,31):
        labels=['线索','漏斗','报价合同','房态','业绩']; x0=.8; gap=.2; ww=2.25
        for i,label in enumerate(labels):
            x=x0+i*(ww+gap); rect(slide,x,2.45,ww,1.15, GREEN if i==idx%5 else WHITE, outline=GREEN, rounding=True); textbox(slide,label,x+.08,2.68,ww-.16,.55,18,WHITE if i==idx%5 else GREEN,True,PP_ALIGN.CENTER)
            if i<4: line(slide,x+ww,3.02,x+ww+gap,3.02,LIME,2)
        textbox(slide,'同一线索 · 前后衔接',.9,4.0,11.4,.5,17,MUTED,False,PP_ALIGN.CENTER)
    elif idx in (6,7):
        vals=['新线索','已联系','已预约参观','已到访','方案中','谈判中','已签约','已流失'] if idx==6 else ['官网入会申请','官网参观预约','活动','转介绍','伙伴推荐','主动拓展']
        cols=4 if len(vals)==8 else 3
        for j,v in enumerate(vals):
            x=.85+(j%cols)*3.08; y=2.0+(j//cols)*1.15; rect(slide,x,y,2.78,.78,WHITE,LINE,True); textbox(slide,v,x+.1,y+.1,2.58,.56,15,GREEN,True,PP_ALIGN.CENTER)
    elif idx in (23,24):
        labels=['空置','已预留','已签约','维修中']; fills=['EEF4E5','E7F0D8','D7E4DF','F3E6E2']
        textbox(slide,'L3',.85,2.02,.6,.45,16,GREEN,True)
        for j in range(6):
            x=1.65+j*1.75; rect(slide,x,1.95,1.48,.48,'E8ECE8',LINE); textbox(slide,'工位 '+str(j+1),x+.04,2.0,1.4,.34,11,MUTED,False,PP_ALIGN.CENTER)
        for j in range(4):
            x=1.65+j*2.65; rect(slide,x,2.65,2.35,1.03,fills[j],LINE,True); textbox(slide,'独立办公室',x+.08,2.74,2.19,.36,12,INK,True,PP_ALIGN.CENTER); textbox(slide,labels[j],x+.08,3.12,2.19,.35,13,GREEN,True,PP_ALIGN.CENTER)
        textbox(slide,'楼层平面线框 · 状态同时使用文字标识',1.2,4.0,10.8,.45,14,MUTED,False,PP_ALIGN.CENTER)
    elif idx in (17,18,19,20,21):
        steps=[('01','价目表'),('02','报价单'),('03','权限核对'),('04','主管审批'),('05','电子签')]
        for j,(n,lbl) in enumerate(steps):
            x=.8+j*2.5; rect(slide,x,2.4,2.1,1.2,GREEN if j==idx%5 else WHITE,GREEN,True); textbox(slide,n,x+.12,2.47,.55,.42,16,LIME if j==idx%5 else GREEN,True); textbox(slide,lbl,x+.12,2.92,1.85,.48,15,WHITE if j==idx%5 else INK,True)
            if j<4: line(slide,x+2.1,3.0,x+2.5,3.0,LIME,2)
    elif idx in (29,):
        labels=['分级','联系','参观','方案','报价审批','房态','复核跟进']
        for j,lbl in enumerate(labels):
            x=.65+j*1.82; rect(slide,x,2.55,1.55,.9,GREEN if j==4 else WHITE,GREEN,True); textbox(slide,str(j+1),x+.08,2.61,.3,.3,12,LIME if j==4 else GREEN,True); textbox(slide,lbl,x+.06,2.94,1.43,.37,12,WHITE if j==4 else INK,True,PP_ALIGN.CENTER)
            if j<6: line(slide,x+1.55,3.0,x+1.82,3.0,LIME,2)
    else:
        # Large numbered focus with an actionable statement and related micro-labels.
        textbox(slide,f'{idx:02d}',.85,1.95,2.15,1.45,54,GREEN,True)
        rect(slide,3.05,2.15,.07,2.05,LIME)
        textbox(slide,title,3.45,2.08,8.6,.82,25,INK,True)
        textbox(slide,callout,3.45,3.0,8.6,1.15,16,MUTED)
    textbox(slide,chapter.upper(),.72,6.72,4.2,.3,10,GREEN,True)
    textbox(slide,f'{idx:02d} / 30',11.15,6.72,1.45,.3,10,MUTED,False,PP_ALIGN.RIGHT)

for idx,(title,sub,body,note,chapter) in enumerate(slides,1):
    sl=prs.slides.add_slide(blank); sl.background.fill.solid(); sl.background.fill.fore_color.rgb=color(INK if idx in (1,30) else BG)
    fg=WHITE if idx in (1,30) else INK; soft='DCE8E1' if idx in (1,30) else MUTED
    if idx in (1,30):
        rect(sl,.78,.82,.1,5.6,LIME)
        textbox(sl,f'{idx:02d}',1.2,1.2,2.1,1.05,54,LIME,True)
        textbox(sl,title,1.2,2.35,10.7,1.35,34,fg,True)
        textbox(sl,sub,1.25,4.0,10.5,.7,18,soft)
        textbox(sl,body,1.25,5.2,10.5,.7,14,soft)
        textbox(sl,'会员空间平台 · 虚构培训材料',1.25,6.55,8,.3,11,soft)
    else:
        textbox(sl,f'{idx:02d}',.68,.42,.64,.52,21,GREEN,True)
        textbox(sl,title,1.45,.4,11.2,.58,26,INK,True)
        line(sl,.75,1.2,12.55,1.2,LINE,1)
        textbox(sl,sub,.85,1.38,11.6,.6,15,GREEN,True)
        add_visual(sl,idx,title,body,chapter)
        # Footer sentence is concise and separate from the visual anchor.
        textbox(sl,body,.86,5.15,11.6,.92,14,INK)
        textbox(sl,'虚构业务演练 · 界面为线框示意',.86,6.25,7,.28,10,MUTED)
    sl.notes_slide.notes_text_frame.text=note
prs.save(OUT/'advisor-training-deck.pptx')
# Editable wireframe source; simple SVG makes all UI labels and geometry directly editable.
svg=['<svg xmlns="http://www.w3.org/2000/svg" width="1440" height="900" viewBox="0 0 1440 900">','<rect width="1440" height="900" fill="#F7F8F5"/>','<text x="56" y="70" font-family="Microsoft YaHei,sans-serif" font-size="30" fill="#20312E">业务员工作台 · 虚构界面线框</text>']
svg.append('<rect x="55" y="105" width="1330" height="68" rx="10" fill="#176B5B"/>')
for i,t in enumerate(['线索','漏斗','报价合同','房态','业绩']):
    x=80+i*250
    svg.append(f'<text x="{x}" y="150" font-family="Microsoft YaHei,sans-serif" font-size="23" fill="#FFFFFF">{html.escape(t)}</text>')
svg += ['<rect x="55" y="205" width="1330" height="620" rx="12" fill="#FFFFFF" stroke="#D8DFD9" stroke-width="2"/>','<text x="90" y="258" font-family="Microsoft YaHei,sans-serif" font-size="22" fill="#20312E">线索列表 / 楼层房态示意</text>']
for i,(a,b) in enumerate([('线索编号','虚构记录'),('来源','官网参观预约'),('状态','已预约参观'),('负责人','顾问 A（虚构）'),('下一步','确认参观时间')]):
    y=310+i*82
    svg.append(f'<rect x="90" y="{y}" width="1250" height="62" fill="#F7F8F5" stroke="#D8DFD9"/>')
    svg.append(f'<text x="115" y="{y+39}" font-family="Microsoft YaHei,sans-serif" font-size="19" fill="#66736F">{html.escape(a)}</text>')
    svg.append(f'<text x="470" y="{y+39}" font-family="Microsoft YaHei,sans-serif" font-size="19" fill="#20312E">{html.escape(b)}</text>')
svg.append('<text x="90" y="775" font-family="Microsoft YaHei,sans-serif" font-size="16" fill="#66736F">线框不连接真实系统；无真实客户或经营数据</text></svg>')
(OUT/'wireframe.svg').write_text('\n'.join(svg),encoding='utf-8')
print(f'Generated {len(prs.slides)} slides, speaker notes, SVG wireframe.')
