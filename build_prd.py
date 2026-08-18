from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.section import WD_SECTION
from docx.enum.table import WD_TABLE_ALIGNMENT, WD_CELL_VERTICAL_ALIGNMENT
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from pathlib import Path

OUT = Path(__file__).with_name('鞍钢外来人员安全管理_PRD_V1.0.docx')
RED = 'B42318'; ORANGE = 'E56B2F'; INK = '263238'; STEEL = '526168'; MIST = 'EEF1F2'; GREEN = '237A57'; WHITE = 'FFFFFF'

def font(run, name='Microsoft YaHei', size=10.5, bold=False, color=INK):
    run.font.name = name; run.font.size = Pt(size); run.bold = bold; run.font.color.rgb = RGBColor.from_string(color)
    run._element.get_or_add_rPr().rFonts.set(qn('w:eastAsia'), name)

def shade(cell, fill):
    tcPr = cell._tc.get_or_add_tcPr(); shd = tcPr.find(qn('w:shd'))
    if shd is None: shd = OxmlElement('w:shd'); tcPr.append(shd)
    shd.set(qn('w:fill'), fill)

def set_cell_margins(cell, top=90, start=120, bottom=90, end=120):
    tc = cell._tc; tcPr = tc.get_or_add_tcPr(); tcMar = tcPr.first_child_found_in('w:tcMar')
    if tcMar is None: tcMar = OxmlElement('w:tcMar'); tcPr.append(tcMar)
    for m, v in [('top',top),('start',start),('bottom',bottom),('end',end)]:
        node = tcMar.find(qn(f'w:{m}'))
        if node is None: node=OxmlElement(f'w:{m}'); tcMar.append(node)
        node.set(qn('w:w'), str(v)); node.set(qn('w:type'),'dxa')

def set_repeat_table_header(row):
    trPr = row._tr.get_or_add_trPr(); tblHeader = OxmlElement('w:tblHeader'); tblHeader.set(qn('w:val'),'true'); trPr.append(tblHeader)

def table(headers, rows, widths=None):
    t=doc.add_table(rows=1, cols=len(headers)); t.alignment=WD_TABLE_ALIGNMENT.CENTER; t.autofit=False
    for i,h in enumerate(headers):
        c=t.rows[0].cells[i]; c.text=h; shade(c, INK); set_cell_margins(c)
        for r in c.paragraphs[0].runs: font(r,size=9,bold=True,color=WHITE)
    set_repeat_table_header(t.rows[0])
    for ri,row in enumerate(rows):
        cells=t.add_row().cells
        for i,val in enumerate(row):
            cells[i].text=str(val); set_cell_margins(cells[i]); cells[i].vertical_alignment=WD_CELL_VERTICAL_ALIGNMENT.CENTER
            if ri%2: shade(cells[i],'F7F8F8')
            for p in cells[i].paragraphs:
                p.paragraph_format.space_after=Pt(0); p.paragraph_format.line_spacing=1.12
                for r in p.runs: font(r,size=8.5,color=INK)
    if widths:
        for row in t.rows:
            for i,w in enumerate(widths): row.cells[i].width=Inches(w)
    doc.add_paragraph().paragraph_format.space_after=Pt(2)
    return t

def title(text, level=1):
    p=doc.add_paragraph(style=f'Heading {level}'); p.add_run(text); return p

def para(text='', bold_lead=None):
    p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(6); p.paragraph_format.line_spacing=1.25
    if bold_lead and text.startswith(bold_lead):
        font(p.add_run(bold_lead),bold=True); font(p.add_run(text[len(bold_lead):]))
    else: font(p.add_run(text))
    return p

def bullets(items, numbered=False):
    for i,item in enumerate(items,1):
        p=doc.add_paragraph(style='List Number' if numbered else 'List Bullet'); p.paragraph_format.space_after=Pt(4); p.paragraph_format.line_spacing=1.2
        font(p.add_run(item))

def callout(label, text, fill='FFF4EE'):
    t=doc.add_table(rows=1,cols=1); t.alignment=WD_TABLE_ALIGNMENT.CENTER; c=t.cell(0,0); shade(c,fill); set_cell_margins(c,160,180,160,180)
    p=c.paragraphs[0]; font(p.add_run(label+'  '),bold=True,color=RED); font(p.add_run(text),size=10)
    doc.add_paragraph().paragraph_format.space_after=Pt(1)

doc=Document(); sec=doc.sections[0]; sec.page_width=Inches(8.27); sec.page_height=Inches(11.69); sec.top_margin=Inches(.72); sec.bottom_margin=Inches(.68); sec.left_margin=Inches(.78); sec.right_margin=Inches(.78); sec.header_distance=Inches(.28); sec.footer_distance=Inches(.3)
styles=doc.styles
normal=styles['Normal']; normal.font.name='Microsoft YaHei'; normal.font.size=Pt(10.5); normal._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); normal.paragraph_format.space_after=Pt(6); normal.paragraph_format.line_spacing=1.25
for i,(sz,bef,aft,col) in enumerate([(16,16,8,RED),(13,12,6,INK),(11.5,9,4,STEEL)],1):
    s=styles[f'Heading {i}']; s.font.name='Microsoft YaHei'; s.font.size=Pt(sz); s.font.bold=True; s.font.color.rgb=RGBColor.from_string(col); s._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); s.paragraph_format.space_before=Pt(bef); s.paragraph_format.space_after=Pt(aft); s.paragraph_format.keep_with_next=True
for name in ['List Bullet','List Number']:
    s=styles[name]; s.font.name='Microsoft YaHei'; s.font.size=Pt(10); s._element.rPr.rFonts.set(qn('w:eastAsia'),'Microsoft YaHei'); s.paragraph_format.left_indent=Inches(.42); s.paragraph_format.first_line_indent=Inches(-.2)

header=sec.header.paragraphs[0]; font(header.add_run('鞍钢集团｜外来人员安全管理'),size=8.5,bold=True,color=STEEL); header.alignment=WD_ALIGN_PARAGRAPH.RIGHT
footer=sec.footer.paragraphs[0]; footer.alignment=WD_ALIGN_PARAGRAPH.CENTER; font(footer.add_run('内部产品需求文档 · V1.0 · 2026-08-18'),size=8,color=STEEL)

p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(36); font(p.add_run('PRODUCT REQUIREMENTS DOCUMENT'),size=9,bold=True,color=ORANGE)
p=doc.add_paragraph(); p.paragraph_format.space_before=Pt(6); p.paragraph_format.space_after=Pt(4); font(p.add_run('鞍钢外来人员安全管理'),size=27,bold=True,color=INK)
p=doc.add_paragraph(); p.paragraph_format.space_after=Pt(20); font(p.add_run('电脑 Web · 员工 H5 · 访客 H5｜产品需求文档 V1.0'),size=13,color=STEEL)
table(['文档属性','内容'],[['产品目标','实现外来人员安全确认、风险告知、电子签署与双向留存的全流程闭环'],['适用范围','鞍钢接待单位、现场安全负责人、外来单位安全负责人及普通来访人员'],['文档状态','可进入原型评审与技术方案设计'],['编制日期','2026年8月18日'],['依据文件','附件7《外来人员安全确认卡》、附件8《外来人员安全风险告知卡》']],[1.45,5.4])
callout('核心原则','一项活动一份附件7；一名访客一份附件8；附件7是附件8安全信息的唯一来源；发布后的附件7不可修改。')

title('1. 背景与目标')
para('现有纸质确认卡需要多人线下填写、签字和留存，难以实时掌握完成进度，也容易出现内容重复录入、版本不一致和个人告知卡遗失。系统将两份表单转化为同一活动下的电子证据链。')
title('1.1 产品目标',2)
bullets(['支持员工在电脑 Web 和移动 H5 创建同一类来访活动，数据与权限完全同步。','内部两名责任人签署后生成活动二维码；外来单位负责人先签附件7，普通访客再逐人签附件8。','自动回显安全信息并固化签署快照，避免附件7与附件8内容不一致。','实现人数上限、有效期、重复手机号、作废和归档控制，满足一年留存要求。'])
title('1.2 非本期范围',2)
bullets(['安全管理部门审批、短信验证码、短信发送、人脸识别。','门禁闸机、车辆管理、访客证打印和第三方电子签章平台集成。','发布后修改附件7；如需变更必须作废并重新创建。'])

title('2. 用户与权限')
table(['角色','主要职责','数据权限','关键操作'],[
['接待单位发起人','创建活动并填写附件7','本部门创建及接待的活动','保存草稿、签名、发布、作废、结束、下载全部档案'],
['现场安全负责人','核对现场风险并签署','本人待办及相关活动','查看附件7、填写手机号、手写签名'],
['外来单位安全负责人','代表外来单位确认安全责任','对应活动及本人附件8','签附件7，并以个人身份签附件8'],
['普通来访人员','接受风险告知','对应活动公开信息及本人附件8','登记、阅读、确认、手写签名、下载本人PDF'],
['系统管理员','组织、权限与审计管理','授权范围内全部记录','配置、查询、导出审计日志，不代替业务签名']],[1.05,1.45,1.75,2.6])

title('3. 端与信息架构')
table(['端','一级页面','核心能力'],[
['电脑 Web','工作台、活动列表、创建活动、活动详情、归档中心','批量管理、进度追踪、二维码展示、档案下载'],
['员工 H5','工作台、创建、待办、活动详情、归档','移动创建、内部签署、现场进度查看'],
['访客 H5','扫码校验、身份登记、附件7负责人签署、附件8阅读签署、完成页','免登录办理、手写签名、查看和下载个人副本']],[1.05,2.25,3.55])

title('4. 核心业务流程')
callout('主流程','创建草稿 → 发起人签署 → 现场安全负责人签署 → 生成二维码 → 外来单位负责人签附件7 → 普通访客逐人签附件8 → 活动结束 → 归档一年','EAF2F0')
table(['步骤','操作人','系统行为','完成条件'],[
['1 创建','接待单位发起人','保存附件7字段、预录名单和负责人','必填字段校验通过'],['2 内部签署','发起人、现场安全负责人','分别保存签名、手机号和时间','两人均完成签署'],['3 发布','系统','生成不可猜测二维码令牌并开放预登记','二维码处于有效期'],['4 负责人确认','外来单位安全负责人','核验手机号/身份并签附件7','指定负责人全部完成'],['5 访客告知','普通访客','回显附件7内容并生成个人附件8快照','勾选承诺且完成签名'],['6 结束归档','发起人/系统','关闭新增、生成PDF与人员清单','到期或人工结束']],[.55,1.15,3.25,1.9])

title('5. 状态机')
table(['当前状态','触发动作','下一状态','限制/说明'],[
['草稿','发起人完成签署并提交','待现场负责人签署','草稿可编辑'],['待现场负责人签署','现场负责人签署','待发布','缺任一内部签名不得生成有效二维码'],['待发布','系统发布二维码','待外来负责人签署','发布后附件7锁定'],['待外来负责人签署','所有指定负责人签附件7','访客签署中','普通访客此前只能查看等待提示'],['访客签署中','签署人数达到上限','已满员','停止新增登记'],['访客签署中/已满员','到期或人工结束','已结束','生成归档材料'],['除已结束外','发起人作废','已作废','二维码立即失效；已有证据保留']],[1.25,1.65,1.25,2.7])

title('6. 功能需求')
title('6.1 创建与附件7',2)
table(['需求编号','需求','规则'],[
['FR-01','双端创建','电脑 Web 与员工 H5 使用统一组织账号和同一数据源。'],['FR-02','草稿','草稿可反复编辑；提交后进入签署链。'],['FR-03','人员预录','姓名、手机号、人员类型可预录；普通访客也可现场补录。'],['FR-04','人数控制','预计人数为附件8有效卡数量上限，外来负责人本人也占用一个名额。'],['FR-05','发布锁定','二维码发布后附件7所有业务字段只读，变更必须作废重建。'],['FR-06','附件7归档','活动维度只生成一份附件7 PDF，由接待单位保存一年。']],[.75,1.25,4.85])
title('6.2 扫码与附件8',2)
table(['需求编号','需求','规则'],[
['FR-07','扫码校验','校验令牌、活动状态、有效期、人数上限。二维码不携带个人明文信息。'],['FR-08','身份匹配','以活动ID+手机号匹配预录记录；未预录人员默认为普通访客。'],['FR-09','负责人门槛','所有指定外来负责人未完成附件7前，普通访客不可签附件8。'],['FR-10','自动回显','单位、业务内容、安全路线、风险提示均来自已锁定附件7。'],['FR-11','一人一卡','活动ID+手机号唯一；重复扫码回到原记录，不重复占用名额。'],['FR-12','双向留存','签署完成页可查看/下载本人PDF，接待单位同步获得归档副本。']],[.75,1.25,4.85])
title('6.3 签名、结束与审计',2)
bullets(['手写签名必须绑定业务单号、签署角色、姓名、手机号、签署时间和签名图片；签名为空不得提交。','附件8保存签署时的内容快照与版本号，任何后续状态变化不得改写已签文件。','到达活动结束时间自动关闭二维码；接待单位可提前结束或作废。','创建、编辑草稿、提交、签署、扫码、下载、结束和作废均写入不可覆盖的审计日志。'])

title('7. 字段字典')
table(['对象','字段','类型/约束','来源/说明'],[
['VisitActivity','activityNo','字符串，唯一','规则建议：AG-WL-YYYYMMDD-NNN'],['VisitActivity','company / matter','文本，必填','外来人员单位、活动事项'],['VisitActivity','startAt / endAt','日期时间，必填','结束时间必须晚于开始时间'],['VisitActivity','visitorLimit','正整数，必填','附件8完成数量上限'],['VisitActivity','duty / route / risk / forbidden','长文本，必填','附件7安全内容；发布后锁定'],['VisitActivity','qrToken','高熵字符串，唯一','仅服务端保存映射，不含业务明文'],['ResponsibleSigner','type','枚举','HOST、SITE_SAFETY、EXTERNAL_SAFETY'],['ResponsibleSigner','name / mobile / signature','必填','签署完成后不可修改'],['Visitor','name / mobile / preRegistered','手机号唯一约束','同活动手机号不得重复'],['RiskNoticeCard','snapshot / version / pdfUrl','不可变快照','每位访客一份'],['AuditLog','action / actor / at / metadata','追加写','记录完整操作证据']],[1.15,1.45,1.55,2.7])

title('8. 页面与交互说明')
table(['页面','关键区域','关键交互/反馈'],[
['工作台','待办、进行中活动、完成率、到访人数','点击活动进入详情；逾期和待签署任务突出提醒'],['创建活动','四步进度、附件7字段、人员名单、签名','实时必填校验、草稿自动保存、提交前总览'],['活动详情','状态轨道、安全信息、二维码、人员进度','展示每一节点签署人和时间；支持结束、作废、下载'],['访客身份登记','姓名、手机号、单位、角色识别','预录信息回显；手机号重复时恢复原进度'],['安全告知与签名','路线、风险提示、承诺勾选、手写板','风险信息重点显示；未阅读确认或未签名不能提交'],['完成页','卡片编号、留存说明、PDF入口','仅本人可查看下载；提示接待单位已归档']],[1.05,2.2,3.8])

title('9. 异常与提示规则')
table(['场景','阻断提示','处理方式'],[
['二维码过期','本次来访活动已结束，无法继续登记','联系接待单位重新安排'],['活动已满员','登记人数已达上限','不创建访客记录'],['活动已作废','该二维码已失效','旧签署证据只在后台保留'],['负责人未签完','安全确认尚未完成，请稍后重试','普通访客停留在等待页'],['手机号重复','检测到已有办理记录','跳转至原进度或完成页'],['签名为空','请完成手写签名','保持当前页面和已填内容'],['网络中断','提交失败，内容已暂存','恢复后允许幂等重试'],['PDF生成失败','告知卡正在生成','后台重试，不影响签署成功状态']],[1.4,2.45,3.2])

title('10. PDF与数据权限')
bullets(['附件7 PDF：活动编号、日期、全部附件7字段、三类负责人签名及时间；只对接待单位授权人员开放。','附件8 PDF：个人姓名/手机号、单位、业务内容、安全路线、风险提示、承诺文本、接受告知人签名及时间；接待单位与本人各留一份。','PDF文件名建议为“活动编号_附件7_安全确认卡.pdf”和“活动编号_姓名_附件8_风险告知卡.pdf”。','访客下载链接必须绑定本人会话并设置有效期；不得通过递增编号访问他人文件。','业务数据、签名原图、PDF和审计日志保存一年；到期处置策略由企业档案制度进一步确认。'])

title('11. 接口边界建议')
table(['能力','建议接口','关键要求'],[
['活动','POST/GET /visit-activities','创建幂等；列表按组织权限过滤'],['内部签署','POST /visit-activities/{id}/internal-signatures','校验签署角色和当前状态'],['发布/作废/结束','POST /visit-activities/{id}/{action}','状态机校验并写审计日志'],['扫码解析','GET /public/visits/{token}','只返回办理所需最小信息'],['访客登记','POST /public/visits/{token}/visitors','活动ID+手机号唯一；并发校验人数上限'],['风险告知签署','POST /public/visitors/{id}/notice-signature','保存快照、签名并异步生成PDF'],['文件下载','GET /files/{fileId}','鉴权、限时地址、访问审计']],[1.25,2.7,3.1])

title('12. 验收标准')
tests=[
'电脑端创建草稿后，员工H5可看到相同字段、名单和状态；反向操作亦同步。','缺少发起人或现场安全负责人任一签名时，系统不生成有效二维码。','外来单位安全负责人未全部签署附件7时，普通访客扫码只能看到等待提示。','预录人员扫码自动回显；未预录人员可现场填写，但总完成数不得超过上限。','同一手机号重复扫码恢复原办理记录，人数计数不增加。','附件8中的单位、业务内容、安全路线、风险提示与附件7锁定版本完全一致。','每位访客仅能访问自己的附件8，接待单位可访问本活动全部附件8。','二维码过期、满员和作废均禁止新增，并显示对应原因。','发布后的附件7不可编辑；作废重建后旧二维码立即失效，旧记录仍可审计。','PDF字段、签名、日期、编号与数据库记录一致，附件7及附件8均进入一年归档。']
table(['编号','验收场景','预期结果'],[[f'AC-{i:02}',t,'通过'] for i,t in enumerate(tests,1)],[.65,5.55,.65])

title('13. 原型说明与后续实施')
para('随本PRD交付的原型为零依赖静态前端，可直接打开 index.html 演示。原型覆盖工作台、创建活动、活动详情、二维码、访客H5、手写签名和个人副本入口；演示数据仅保存在本地浏览器。')
title('13.1 建议实施顺序',2)
bullets(['第一阶段：数据模型、组织账号、活动创建、内部签署与状态机。','第二阶段：公开扫码端、人员匹配、人数并发控制、附件7/附件8签署。','第三阶段：PDF生成、档案下载、审计日志、安全测试和试点上线。'],numbered=True)
callout('上线门槛','试点前必须完成手机号唯一性并发测试、越权下载测试、二维码猜测与重放测试、签署幂等测试及PDF内容一致性抽检。','FDECEC')

for paragraph in doc.paragraphs:
    for run in paragraph.runs:
        run.text = run.text.replace('活动', '来访登记')
for tbl in doc.tables:
    for row in tbl.rows:
        for cell in row.cells:
            for paragraph in cell.paragraphs:
                for run in paragraph.runs:
                    run.text = run.text.replace('活动', '来访登记')
doc.core_properties.title='鞍钢外来人员安全管理产品需求文档'; doc.core_properties.subject='外来人员安全确认与风险告知数字化'; doc.core_properties.author='项目产品组'
doc.save(OUT)
print(OUT)
