from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT
from docx.enum.table import WD_ALIGN_VERTICAL, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor


ROOT = Path("/Users/chaochao/AiCoding/unstructured-data-governance")
OUTPUT = ROOT / "knowledge-governance-dmp-reference/【2026S5】知识治理中心需求PRD_正式版.docx"


ACCENT = "1F4E79"
HEADER_FILL = "D9EAF7"
LIGHT_FILL = "F4F8FB"
BORDER = "A6B7C8"
MUTED = "666666"


def set_font(run, name="微软雅黑", size=10.5, bold=False, color=None):
    run.font.name = name
    run._element.get_or_add_rPr().rFonts.set(qn("w:eastAsia"), name)
    run.font.size = Pt(size)
    run.bold = bold
    if color:
        run.font.color.rgb = RGBColor.from_string(color)


def set_cell_text(cell, text, bold=False, fill=None, align=WD_ALIGN_PARAGRAPH.LEFT, size=9.5):
    cell.text = ""
    p = cell.paragraphs[0]
    p.alignment = align
    p.paragraph_format.space_after = Pt(0)
    p.paragraph_format.line_spacing = 1.12
    run = p.add_run(str(text))
    set_font(run, size=size, bold=bold, color=ACCENT if bold else None)
    cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
    tc_pr = cell._tc.get_or_add_tcPr()
    tc_mar = tc_pr.first_child_found_in("w:tcMar")
    if tc_mar is None:
        tc_mar = OxmlElement("w:tcMar")
        tc_pr.append(tc_mar)
    for edge, value in (("top", "80"), ("bottom", "80"), ("start", "120"), ("end", "120")):
        node = tc_mar.find(qn(f"w:{edge}"))
        if node is None:
            node = OxmlElement(f"w:{edge}")
            tc_mar.append(node)
        node.set(qn("w:w"), value)
        node.set(qn("w:type"), "dxa")
    if fill:
        shd = tc_pr.find(qn("w:shd"))
        if shd is None:
            shd = OxmlElement("w:shd")
            tc_pr.append(shd)
        shd.set(qn("w:fill"), fill)


def set_table_borders(table, color=BORDER):
    tbl_pr = table._tbl.tblPr
    borders = tbl_pr.first_child_found_in("w:tblBorders")
    if borders is None:
        borders = OxmlElement("w:tblBorders")
        tbl_pr.append(borders)
    for edge in ("top", "left", "bottom", "right", "insideH", "insideV"):
        tag = f"w:{edge}"
        element = borders.find(qn(tag))
        if element is None:
            element = OxmlElement(tag)
            borders.append(element)
        element.set(qn("w:val"), "single")
        element.set(qn("w:sz"), "4")
        element.set(qn("w:space"), "0")
        element.set(qn("w:color"), color)


def set_table_widths(table, widths_cm):
    table.autofit = False
    table.alignment = WD_TABLE_ALIGNMENT.CENTER
    for row in table.rows:
        for idx, width in enumerate(widths_cm):
            cell = row.cells[idx]
            cell.width = Cm(width)
            tc_pr = cell._tc.get_or_add_tcPr()
            tc_w = tc_pr.find(qn("w:tcW"))
            if tc_w is None:
                tc_w = OxmlElement("w:tcW")
                tc_pr.append(tc_w)
            tc_w.set(qn("w:w"), str(int(Cm(width).twips)))
            tc_w.set(qn("w:type"), "dxa")


def add_numbering(doc):
    numbering = doc.part.numbering_part.element
    existing_abs = [
        int(x.get(qn("w:abstractNumId")))
        for x in numbering.findall(qn("w:abstractNum"))
        if x.get(qn("w:abstractNumId")) is not None
    ]
    existing_num = [
        int(x.get(qn("w:numId")))
        for x in numbering.findall(qn("w:num"))
        if x.get(qn("w:numId")) is not None
    ]
    abs_id = max(existing_abs or [0]) + 1
    num_id = max(existing_num or [0]) + 1

    def make_abstract(abstract_id, num_fmt, lvl_text):
        abs_num = OxmlElement("w:abstractNum")
        abs_num.set(qn("w:abstractNumId"), str(abstract_id))
        multi = OxmlElement("w:multiLevelType")
        multi.set(qn("w:val"), "singleLevel")
        abs_num.append(multi)
        lvl = OxmlElement("w:lvl")
        lvl.set(qn("w:ilvl"), "0")
        start = OxmlElement("w:start")
        start.set(qn("w:val"), "1")
        fmt = OxmlElement("w:numFmt")
        fmt.set(qn("w:val"), num_fmt)
        text = OxmlElement("w:lvlText")
        text.set(qn("w:val"), lvl_text)
        jc = OxmlElement("w:lvlJc")
        jc.set(qn("w:val"), "left")
        ppr = OxmlElement("w:pPr")
        ind = OxmlElement("w:ind")
        ind.set(qn("w:left"), "420")
        ind.set(qn("w:hanging"), "240")
        ppr.append(ind)
        lvl.extend([start, fmt, text, jc, ppr])
        abs_num.append(lvl)
        numbering.append(abs_num)

    make_abstract(abs_id, "bullet", "•")
    make_abstract(abs_id + 1, "decimal", "%1.")

    def make_num(nid, aid):
        num = OxmlElement("w:num")
        num.set(qn("w:numId"), str(nid))
        abstract = OxmlElement("w:abstractNumId")
        abstract.set(qn("w:val"), str(aid))
        num.append(abstract)
        numbering.append(num)

    make_num(num_id, abs_id)
    make_num(num_id + 1, abs_id + 1)
    return num_id, num_id + 1


def apply_num(paragraph, num_id):
    ppr = paragraph._p.get_or_add_pPr()
    num_pr = ppr.find(qn("w:numPr"))
    if num_pr is None:
        num_pr = OxmlElement("w:numPr")
        ppr.append(num_pr)
    ilvl = OxmlElement("w:ilvl")
    ilvl.set(qn("w:val"), "0")
    nid = OxmlElement("w:numId")
    nid.set(qn("w:val"), str(num_id))
    num_pr.append(ilvl)
    num_pr.append(nid)


def clear_document(doc):
    body = doc._body._element
    for child in list(body):
        if child.tag != qn("w:sectPr"):
            body.remove(child)


def configure_document(doc):
    section = doc.sections[0]
    section.orientation = WD_ORIENT.LANDSCAPE
    section.page_width = Cm(42)
    section.page_height = Cm(29.7)
    section.top_margin = Cm(1.5)
    section.bottom_margin = Cm(1.5)
    section.left_margin = Cm(2.2)
    section.right_margin = Cm(2.2)

    styles = doc.styles
    normal = styles["Normal"]
    normal.font.name = "微软雅黑"
    normal._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
    normal.font.size = Pt(10.5)
    normal.paragraph_format.space_after = Pt(5)
    normal.paragraph_format.line_spacing = 1.12

    for name, size, color, before, after in [
        ("Heading 1", 16, ACCENT, 14, 8),
        ("Heading 2", 13, ACCENT, 10, 6),
        ("Heading 3", 11.5, "1F4D78", 7, 4),
    ]:
        style = styles[name]
        style.font.name = "微软雅黑"
        style._element.rPr.rFonts.set(qn("w:eastAsia"), "微软雅黑")
        style.font.size = Pt(size)
        style.font.bold = True
        style.font.color.rgb = RGBColor.from_string(color)
        style.paragraph_format.space_before = Pt(before)
        style.paragraph_format.space_after = Pt(after)


def para(doc, text="", size=10.5, bold=False, color=None, align=None, before=0, after=5):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(before)
    p.paragraph_format.space_after = Pt(after)
    p.paragraph_format.line_spacing = 1.12
    if align is not None:
        p.alignment = align
    if text:
        r = p.add_run(text)
        set_font(r, size=size, bold=bold, color=color)
    return p


def bullet(doc, text, bullet_num_id):
    p = para(doc, after=3)
    p.paragraph_format.left_indent = Cm(0.55)
    p.paragraph_format.first_line_indent = Cm(-0.32)
    apply_num(p, bullet_num_id)
    r = p.add_run(text)
    set_font(r, size=10)
    return p


def heading(doc, text, level=1):
    p = doc.add_paragraph(text, style=f"Heading {level}")
    for run in p.runs:
        set_font(run, size={1: 16, 2: 13, 3: 11.5}[level], bold=True, color=ACCENT if level < 3 else "1F4D78")
    return p


def add_simple_table(doc, headers, rows, widths):
    table = doc.add_table(rows=1, cols=len(headers))
    set_table_borders(table)
    set_table_widths(table, widths)
    table.rows[0].repeat_table_header = True
    for idx, header in enumerate(headers):
        set_cell_text(table.rows[0].cells[idx], header, bold=True, fill=HEADER_FILL, align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5)
    for row in rows:
        cells = table.add_row().cells
        for idx, val in enumerate(row):
            align = WD_ALIGN_PARAGRAPH.CENTER if idx == 0 or len(str(val)) <= 12 else WD_ALIGN_PARAGRAPH.LEFT
            set_cell_text(cells[idx], val, align=align, size=9.2)
    para(doc, after=4)
    return table


def add_key_value_table(doc, rows, widths=(5.0, 29.5)):
    table = doc.add_table(rows=0, cols=2)
    set_table_borders(table)
    set_table_widths(table, widths)
    for key, value in rows:
        cells = table.add_row().cells
        set_cell_text(cells[0], key, bold=True, fill=LIGHT_FILL, align=WD_ALIGN_PARAGRAPH.CENTER, size=9.5)
        set_cell_text(cells[1], value, size=9.4)
    para(doc, after=4)
    return table


def add_feature_detail(doc, title, summary, prototype, ui, rules, boundary, pre, post, bullet_num_id):
    heading(doc, title, 2)
    heading(doc, "简要说明", 3)
    para(doc, summary)
    heading(doc, "界面原型", 3)
    bullet(doc, prototype, bullet_num_id)
    heading(doc, "需求说明（必含界面原型/业务规则及功能边界）", 3)
    para(doc, "【界面原型】", bold=True, color=ACCENT)
    for item in ui:
        bullet(doc, item, bullet_num_id)
    para(doc, "【业务规则】", bold=True, color=ACCENT)
    for item in rules:
        bullet(doc, item, bullet_num_id)
    para(doc, "【功能边界】", bold=True, color=ACCENT)
    for item in boundary:
        bullet(doc, item, bullet_num_id)
    heading(doc, "前置条件", 3)
    para(doc, pre)
    heading(doc, "后置条件", 3)
    para(doc, post)


def add_cover(doc):
    p = para(doc, "知识治理中心", size=18, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=14)
    p.paragraph_format.space_before = Pt(36)
    para(doc, "PRD-需求说明书", size=24, bold=True, color=ACCENT, align=WD_ALIGN_PARAGRAPH.CENTER, after=10)
    para(doc, "版本：1.4", size=12, align=WD_ALIGN_PARAGRAPH.CENTER)
    para(doc, "鼎捷数智股份有限公司", size=13, bold=True, align=WD_ALIGN_PARAGRAPH.CENTER, after=42)
    add_key_value_table(
        doc,
        [
            ("文件状态", "[  ] 草稿    [√] 正式发布    [  ] 正在修改"),
            ("文件标识", "PRD-需求说明书"),
            ("当前版本", "V2.5.0"),
            ("作    者", "@高雅"),
            ("完成日期", "2026-07-01"),
        ],
        widths=(5.0, 18.0),
    )
    doc.add_page_break()


def build():
    # Start from a clean document instead of the sample template package.
    # The provided template carries hidden media/background objects in headers;
    # recreating the same PRD structure avoids leaking those artifacts.
    doc = Document()
    configure_document(doc)
    bullet_num_id, decimal_num_id = add_numbering(doc)

    add_cover(doc)

    heading(doc, "PRD修订记录", 1)
    add_simple_table(
        doc,
        ["迭代", "需求单号", "简要描述", "修改人", "修改日期", "评审人", "评审日期"],
        [[
            "2026_S5",
            "KG-S5-001",
            "2026年7月迭代：1.知识治理基本成型；2.应用模组权限合并完成；3.AI图纸识别有方案论述；4.ChatFile和知识库融合一版本；5.与indepthAI融合及旧数据转移；6.应用打包和产品包出货标准化。",
            "@祝朋(祝大朋)\n@王卫超",
            "2026-07-01",
            "",
            "",
        ]],
        [2.5, 3.0, 16.5, 4.0, 3.2, 2.6, 3.0],
    )

    heading(doc, "关于本文档", 1)
    para(doc, "本文档用于描述 2026_S5 迭代中“知识治理中心”的产品需求、功能边界、页面交互、业务规则和开发验收标准，供产品、研发、测试、UX、UE 和交付团队使用。")
    para(doc, "本文档基于当前知识治理原型、交互说明和页面标注整理，重点覆盖资料标注、切片质检、信息抽取、知识图谱、知识体系、标签体系、QA沉淀、权限合规、质量评估和链路追踪等模块。")
    heading(doc, "术语", 2)
    add_simple_table(
        doc,
        ["词汇名称", "词汇含义", "备注"],
        [
            ["知识治理中心", "面向非结构化知识资产的治理工作台，覆盖采集、解析、切片、抽取、图谱、权限、评测、追踪和反馈修复。", "本需求主体"],
            ["知识资产", "文件、目录、知识库、切片、字段、图谱节点、QA、问答引用等可被治理的对象。", "非结构化知识统一资产化"],
            ["切片", "文档解析后可进入向量、检索、问答引用的文本或结构化片段。", "需具备来源、页码、标题路径等信息"],
            ["QA沉淀", "从文件、目录或知识模型生成问答对，并经过审核后沉淀为问答资产或评测基准。", "本期重点"],
            ["解析追踪", "查看文件解析记录、解析用时、成功失败状态和阶段日志。", "链路监控模块"],
        ],
        [4.2, 22.0, 8.3],
    )

    heading(doc, "通用功能", 1)
    heading(doc, "需求收集checklist", 2)
    add_key_value_table(
        doc,
        [
            ("文档链接", "Sprint/2026_07_01_【2026S5】需求PRD/【2026S5】需求PRD.url"),
            ("交互说明链接", "Sprint/2026_07_01_知识治理交互与样式说明/知识治理交互与样式说明.url"),
            ("本地原型", "knowledge-governance-dmp-reference/index_hyper_extract.html"),
            ("本地交互说明", "knowledge-governance-dmp-reference/index_hyper_extract_交互与样式说明.md"),
        ],
    )
    heading(doc, "用户痛点（必填）", 2)
    para(doc, "当前知识能力分散在上传、解析、问答、知识库运营等多个模块中，缺少统一治理闭环；问题定位依赖人工经验，解析失败、切片异常、字段抽取不准、QA未审核、权限和密级风险难以在同一视角处理。")
    heading(doc, "产品概述", 2)
    para(doc, "知识治理中心是知识智能产品中的治理控制台，目标是将非结构化知识从“可上传、可问答”升级为“可治理、可追踪、可修复、可运营”的知识资产。系统提供统一入口管理资料标注、切片质检、信息抽取、知识图谱、知识体系、标签体系、QA沉淀、权限密级、脱敏、质量评估和链路追踪。")
    heading(doc, "影响范围（必填）", 2)
    add_simple_table(
        doc,
        ["影响项", "是否影响", "解决方案概述"],
        [
            ["对现有用户使用上的影响", "有", "新增知识治理中心统一入口；原有知识构建、质量监控、链路追踪能力按治理导航重新组织。"],
            ["对知识智能解析模块的影响", "有", "增加解析追踪、切片质检、元数据维护、解析日志详情等治理入口。"],
            ["对KBS知识库模块的影响", "有", "知识体系、标签体系、权限、密级、目录、文件资产需与治理中心打通。"],
            ["对ChatFile/问答模块的影响", "有", "QA沉淀、问答追踪、低分反馈、RAG评测需与问答资产和问答链路对接。"],
            ["对权限和安全模块的影响", "有", "权限管理、密级管理、脱敏策略统一到治理中心，敏感数据详情和导出需校验权限。"],
            ["对历史数据的影响", "有", "indepthAI旧数据、KMO相关智能文档数据需迁移或映射到KBS/知识治理资产模型。"],
            ["对打包出货的影响", "有", "知识治理中心需纳入标准应用包，按应用模组权限、菜单、路由、接口清单进行标准化。"],
        ],
        [6.0, 2.8, 25.7],
    )
    heading(doc, "产品使用对象", 2)
    add_simple_table(
        doc,
        ["用户角色", "职责描述", "使用功能"],
        [
            ["知识运营", "维护知识库、目录、标签、QA资产和治理任务。", "知识体系、标签体系、QA沉淀、资产地图"],
            ["文档治理人员", "检查解析结果、元数据、切片质量和字段抽取结果。", "资料标注、切片质检、信息抽取、解析追踪"],
            ["问答运营", "追踪问答质量、评测结果和低分反馈。", "QA沉淀、问答追踪、搜索追踪、RAG评测"],
            ["平台运维", "监控上传、解析、容量和链路状态。", "上传记录、解析追踪、容量管控、容量统计"],
            ["安全合规负责人", "管理知识权限、密级、脱敏和审计。", "权限管理、密级管理、脱敏策略"],
            ["管理者", "查看治理质量、风险、趋势和投入产出。", "总览、治理报告、质量概览"],
        ],
        [5.0, 17.0, 12.5],
    )
    heading(doc, "需求价值（必填）", 2)
    for item in [
        "提升非结构化知识资产治理效率，减少人工跨系统排查。",
        "提升解析成功率、切片质量、抽取准确性和问答引用可信度。",
        "建立从低质资料、无答案、错引用、低评分到治理修复和回归评测的闭环。",
        "支撑 ChatFile 与知识库融合版本、indepthAI 知识库融合、应用权限合并和产品包标准化。",
    ]:
        bullet(doc, item, bullet_num_id)
    heading(doc, "产品期望效果/目标", 2)
    for item in [
        "知识治理中心成为知识智能产品的统一治理入口。",
        "资料标注、切片质检、信息抽取、QA沉淀等核心链路具备完整可操作页面。",
        "QA审核、解析追踪、标签维护、知识体系维护等功能可被开发、测试直接验收。",
        "前端形成统一控制台组件规范：顶部栏、侧栏、筛选、表格、抽屉、弹窗、Toast、状态标签。",
    ]:
        bullet(doc, item, bullet_num_id)

    heading(doc, "功能需求", 1)
    heading(doc, "整体规划（必填）", 2)
    para(doc, "本期按“知识资产生命周期”规划功能地图。")
    add_simple_table(
        doc,
        ["生命周期阶段", "对应模块", "目标"],
        [
            ["采集与上传", "资料标注、知识采集、上传记录", "接入文件，记录来源和上传状态"],
            ["解析与结构标注", "资料标注、解析追踪", "校验标题、段落、表格、图片、印章等结构"],
            ["元数据与切片治理", "切片质检、元数据、管理切片", "修复异常切片，补齐元数据，形成可入库知识"],
            ["字段抽取", "信息抽取", "基于模板、提示词或自定义字段抽取结构化结果"],
            ["图谱与标签沉淀", "知识图谱、标签体系", "形成实体关系、标签类别和标签项"],
            ["知识资产运营", "知识体系、资产地图", "维护知识库、目录、文件、资产画像"],
            ["权限与安全", "权限管理、密级管理、脱敏策略", "保证知识访问、密级和脱敏合规"],
            ["QA与评测", "QA沉淀、RAG评测", "生成可审核QA，沉淀评测基准"],
            ["链路追踪", "搜索追踪、问答追踪、解析追踪", "定位检索、问答、解析链路问题"],
        ],
        [7.0, 13.0, 14.5],
    )
    heading(doc, "流程图", 2)
    heading(doc, "业务流程图", 3)
    para(doc, "上传/选择知识资产 → 解析与结构标注 → 元数据维护 → 切片质检与修复 → 字段抽取/图谱/标签沉淀 → 入库与问答使用 → QA沉淀/RAG评测/问答反馈 → 治理任务回流。")
    heading(doc, "系统流程图", 3)
    para(doc, "用户操作 → 知识治理中心前端 → KBS知识库/目录/权限服务、知识智能解析服务、信息抽取服务、RAG评测与问答链路服务、链路追踪/日志服务 → 统一知识资产数据。")
    heading(doc, "功能列表（必填）", 2)
    add_simple_table(
        doc,
        ["序号", "主功能", "子功能", "功能描述"],
        [
            ["1", "知识治理中心框架", "顶部导航、左侧导航、页面头、基础组件", "搭建统一控制台框架，支持知识治理各模块入口和通用交互"],
            ["2", "资料标注", "上传、结构块标注、导出", "上传非结构化文件，校验标题、段落、表格、图片、印章等解析结果"],
            ["3", "切片质检", "文档列表、元数据、切片质检、管理切片", "围绕单文档进行元数据维护、异常切片定位和修复"],
            ["4", "信息抽取", "来源选择、字段模板、提示词、自定义字段、API调用", "从知识资产或本地文件抽取结构化字段"],
            ["5", "知识图谱", "图谱总览、图谱视图、节点详情", "查看实体、关系、证据覆盖和节点来源"],
            ["6", "资产运营", "资产地图、知识体系、标签体系、知识采集", "管理知识库、目录、标签、采集任务和资产健康度"],
            ["7", "QA沉淀", "三类生成入口、生成配置、记录审核", "从文件、目录或模型生成QA，并进行审核"],
            ["8", "权限与安全", "权限管理、密级管理、脱敏策略", "管理知识访问、密级和脱敏规则"],
            ["9", "质量评估", "质量概览、规则、监测、RAG评测", "建立治理质量指标和评测回归机制"],
            ["10", "链路监控", "搜索追踪、问答追踪、解析追踪、容量、上传记录", "查询链路状态和问题详情"],
            ["11", "标准模板", "提示词库、行业模板", "管理提示词和行业样本模板"],
        ],
        [2.0, 5.0, 13.5, 14.0],
    )

    heading(doc, "功能详情", 1)
    feature_details = [
        (
            "功能1：知识治理中心框架",
            "提供知识治理中心统一入口，包含顶部产品导航、左侧治理导航、主内容区、页面头、抽屉、弹窗和Toast。",
            "原型：index_hyper_extract.html；关键路由：guide、docAnnotation、docParsing、docExtraction、qaGeneration、parseTrace。",
            ["顶部导航高亮“知识治理中心”。", "左侧导航按治理总览、知识构建、资产运营、安全合规、质量评估、链路监控、标准模板分组。", "主内容区采用企业控制台布局，页面头展示标题、说明和主按钮。"],
            ["点击左侧菜单后，主内容区刷新对应页面。", "当前路由需支持 URL 参数恢复。", "抽屉用于详情、日志、API调用；弹窗用于新建、上传、权限配置等强表单。"],
            ["本期不做导航分组折叠。", "原型中的 Toast 演示操作，开发需按接口结果展示成功或失败。"],
            "用户已登录并具备知识治理中心访问权限。",
            "用户可进入各治理模块并进行后续操作。",
        ),
        (
            "功能2：资料标注",
            "支持上传非结构化文件，并对解析后的标题、段落、表格、图片、印章等结构块进行人工校验。",
            "路由：docAnnotation；详情路由：annotationDetail。",
            ["列表页包含筛选区、资料列表和操作栏。", "点击“新建上传”打开上传弹窗。", "点击“查看详情”进入标注详情页。"],
            ["支持文件类型：PDF、PPT、PPTX、DOC、DOCX、TXT、Markdown。", "上传弹窗包含文件、解析后端、输出格式和高级选项。", "标注详情页包含左侧目录、中间原文预览、右侧结构块列表。", "结构块支持编辑、删除。", "导出菜单包含原文档、解析JSON、解析Markdown、所有表格。"],
            ["本期只要求前端完成交互和接口对接，不要求实现解析算法。", "删除结构块需预留二次确认。"],
            "用户有资料上传或标注权限。",
            "标注结果保存后，文件可进入切片质检和后续入库流程。",
        ),
        (
            "功能3：切片质检",
            "围绕单文档完成文档概览、元数据、切片质检、管理切片和异常修复。",
            "列表路由：docParsing；详情路由：docParsingDetail；管理切片模式：mode=chunkManage。",
            ["列表筛选项包含：搜索文件名、搜索库/目录名、搜索创建者、时间筛选。", "列表字段中“负责人”统一为“创建者”。", "详情页包含文档概览、元数据、切片质检。", "“定位切片”改为“管理切片”。", "管理切片页展示原文预览和切片编辑区。"],
            ["切片质检页融合切片概览和质检列表。", "切片质检页不展示“重新切片”“新增切片”“保存”三个按钮。", "管理切片页展示“重新切片”“新增切片”“保存”按钮。", "元数据页移除“元数据状态”卡片。", "知识图谱相关页签移除“实体关系”“Schema配置”“图谱构建”“图谱治理”入口。"],
            ["本期修复、忽略、保存可先对接任务状态接口。", "原文预览只放在管理切片子页面。"],
            "文档已完成解析，存在切片或质检结果。",
            "切片修复后状态更新，可进入向量入库和问答引用。",
        ),
        (
            "功能4：信息抽取",
            "从最近解析文件、知识库资产或本地上传文件中抽取结构化字段。",
            "路由：docExtraction。",
            ["左侧为资产来源、字段模板、抽取模式和抽取指令。", "右侧为文件选择、抽取结果和API调用入口。", "知识库选取后右侧展示树形下拉选择库、目录、文件，支持搜索文件名称。"],
            ["来源包含最近解析、知识库选取、本地上传。", "知识库选取不展示刷新按钮。", "本地上传只展示一个上传完成文件。", "字段模板可下拉选择；不选择模板时支持提示词或自定义字段。", "提示词模式下“抽取指令”为必填。", "自定义字段至少保留一个字段，字段名称必填。", "结果区展示字段值、证据、页码、置信度和裁决理由。"],
            ["API调用抽屉展示接口配置、请求示例和返回预览。", "保存模板只保存字段配置，不自动触发抽取。"],
            "用户具备目标文件访问权限。",
            "抽取结果可保存为字段结果或沉淀为字段模板。",
        ),
        (
            "功能5：知识图谱",
            "查看图谱总览、图谱视图、节点详情和关联来源。",
            "路由：docGraph。",
            ["图谱总览展示实体、关系、证据覆盖、待处理指标。", "图谱视图展示节点网络和右侧节点详情。"],
            ["仅保留图谱总览和图谱视图。", "移除实体关系、Schema配置、图谱构建、图谱治理独立页签。", "节点详情展示基础信息、所属社区、参考来源、关联切片。"],
            ["本期不实现复杂图谱编辑。", "新建图谱可先走抽屉表单。"],
            "已有图谱数据或构建任务。",
            "用户可定位图谱节点来源和关联切片。",
        ),
        (
            "功能6：资产运营",
            "资产运营包括资产地图、知识体系、标签体系、知识采集。",
            "资产地图：assetMap；知识体系：knowledgeSystem；标签体系：tagGovernance；知识采集：collection。",
            ["知识体系左侧为目录树，右侧为资产清单。", "标签体系左侧为标签类别，右侧为标签列表。", "资产地图展示资产分布、健康度和AI待办。"],
            ["知识体系支持展开/收起目录，点击目录刷新右侧列表。", "知识体系新增菜单包含新建知识库、新建目录、上传本地文件、从模板快速新建。", "标签体系支持新增标签、新增类别、编辑、停用。", "标签体系移除“类别作业概况”和“自动打标记录”模块。"],
            ["知识采集现有功能搬运，本期不新增采集引擎能力。"],
            "用户具备知识资产管理权限。",
            "目录、标签、资产维护结果可被后续抽取、问答和评测引用。",
        ),
        (
            "功能7：QA沉淀",
            "支持从文件、知识库目录或知识模型生成QA，并进行审核后沉淀为问答资产或评测基准。",
            "路由：qaGeneration。",
            ["三类生成入口：上传文件生成、知识库/目录/文件生成、目录+知识模型生成。", "配置区包含每文件生成数量、答案长度、标准答案。", "生成记录列表包含编号、问题、来源文档、生成状态、负责人、操作。", "审核/查看打开QA审核详情抽屉。"],
            ["移除“引用证据”和“页码/切片ID”勾选项。", "生成后结果预览从等待态切换为问题和标准答案。", "操作栏规则：已审核只显示查看；待审核显示审核、查看、删除；未通过显示审核、查看、删除。", "审核详情字段：问题、答案、来源文档、审核状态、审核理由。", "驳回时审核理由必填。"],
            ["删除操作需二次确认。", "通过或驳回后需刷新列表状态。"],
            "文件已上传或知识库文件可选，用户具备QA生成权限。",
            "审核通过的QA可进入问答资产；未通过QA保留审核理由。",
        ),
        (
            "功能8：权限、密级与脱敏",
            "统一管理知识权限、密级和脱敏策略。",
            "权限管理：kbPermissions；密级管理：grades；脱敏策略：answerMask。",
            ["权限管理左侧为知识库目录树，右侧为权限配置。", "脱敏策略包含词表配置和命中日志Tab。"],
            ["权限设置弹窗支持权限类型、候选搜索、成员勾选、右侧已选列表。", "密级聚焦S1-S4分级、混放风险和安全策略。", "脱敏词表支持新增、导入、模板下载、删除。", "命中日志行操作打开脱敏日志详情抽屉。"],
            ["密级和权限需接入真实权限校验。", "敏感数据导出需记录审计日志。"],
            "用户具备安全合规管理权限。",
            "权限、密级、脱敏配置生效于知识检索和问答链路。",
        ),
        (
            "功能9：质量评估",
            "建立质量概览、质量规则、质量监测和RAG评测能力。",
            "质量概览：overview；质量监测：monitor；质量规则：rules；RAG评测：ragEvaluation。",
            ["质量概览展示知识资产总量、平均质量分、问答可引用率、待治理项。", "RAG评测支持配置评估对象和基准。"],
            ["质量规则对象包括责任人缺失、OCR置信度、切片合理性、引用可追溯、版本唯一性、制度有效期。", "质量监测任务可绑定知识库、目录、资料类型或入库批次。", "RAG评测指标包含Recall@1、Recall@5、F1@K、答案准确性。", "评测失败样本支持治理回流。"],
            ["指标计算由后端提供，前端负责展示和筛选。", "删除评测记录需二次确认。"],
            "存在质量规则、监测任务或评测基准。",
            "评测失败和质量异常可进入治理待办。",
        ),
        (
            "功能10：链路监控",
            "覆盖搜索追踪、问答追踪、解析追踪、上传记录、容量管控和容量统计。",
            "搜索追踪：searchTrace；问答追踪：qaTrace；解析追踪：parseTrace。",
            ["搜索追踪点击查看打开宽抽屉，展示返回分片、权限过滤、Top Score。", "问答追踪按问题、创建人、时间过滤，点击链路打开宽抽屉。", "解析追踪列表按文件解析记录展示。"],
            ["解析追踪筛选项：请输入名称、类型、创建者、状态、高级筛选、重置。", "解析追踪列表字段：选择框、名称、大小、创建者、创建时间、解析用时、状态、操作。", "解析状态：成功为绿色圆点，失败为红色圆点，均带帮助问号。", "每行操作栏展示详情。", "点击详情打开解析日志抽屉，带入文件名、大小、创建时间、解析用时、状态。", "表头不再出现任务编号。"],
            ["解析日志详情展示标准解析和增强解析阶段日志。", "帮助问号可先Toast，后续可扩展为失败原因Popover。"],
            "存在上传、搜索、问答或解析链路日志。",
            "用户可定位链路异常并进入治理处理。",
        ),
        (
            "功能11：标准模板",
            "管理提示词库和行业模板。",
            "提示词库：prompts；行业模板：templates。",
            ["提示词库支持平台提示词和租户提示词。", "行业模板支持样本上传、智能审核、导出识别结果。"],
            ["提示词支持查看、编辑、更多操作、启停。", "行业模板支持新增分类、上传样本、智能审核、导出。"],
            ["行业模板算法识别能力由后端提供。", "本期前端重点完成页面和交互。"],
            "用户具备模板管理权限。",
            "模板可被信息抽取、QA生成或行业识别流程引用。",
        ),
    ]
    for args in feature_details:
        add_feature_detail(doc, *args, bullet_num_id=bullet_num_id)

    heading(doc, "非功能要求（必填）", 1)
    add_simple_table(
        doc,
        ["非功能要求", "需求值", "备注"],
        [
            ["支持业务活动高峰同时使用用户数", "100/人", "参考当前用户体量；需支持多人同时查看列表、打开详情和提交审核"],
            ["业务活动高峰处理数据量", "1000/条", "需求场景请求/查询数据大小极限值，列表需支持分页和筛选"],
            ["高峰期间可接受最大响应时间", "2秒", "一般情况下操作响应时间不超过3秒；查询和详情打开优先控制在2秒内"],
            ["页面首屏可交互时间", "2秒", "主内容区和导航需优先渲染"],
            ["列表分页", "10/20/50条每页", "默认10条/页，后续按接口支持扩展"],
            ["浏览器兼容", "Chrome最新版、Edge最新版", "企业内网主流浏览器优先"],
            ["权限控制", "角色和知识库范围双重校验", "S3/S4、脱敏日志、导出操作需校验权限"],
            ["审计日志", "必须支持", "导出、删除、停用、权限变更、审核提交需记录操作日志"],
            ["异常提示", "必须支持", "接口失败、权限不足、必填缺失、解析失败均需提示"],
        ],
        [11.0, 8.0, 15.5],
    )
    heading(doc, "评审记录（必填）", 1)
    add_simple_table(doc, ["评审日期", "评审人", "评审状态（通过、未通过）", "评审意见"], [["2026-07-01", "", "", ""]], [5.0, 7.0, 9.0, 13.5])
    heading(doc, "待办列表", 1)
    for item in [
        "确认后端接口清单和字段命名。",
        "确认QA审核、解析追踪、切片质检的状态枚举。",
        "确认删除、停用、丢弃类操作的二次确认样式。",
        "确认权限、密级、脱敏的接口鉴权边界。",
        "确认indepthAI旧数据迁移和KBS资产模型映射。",
        "确认应用打包、菜单权限和产品包出货标准。",
    ]:
        bullet(doc, item, bullet_num_id)

    doc.core_properties.title = "【2026S5】知识治理中心需求PRD"
    doc.core_properties.author = "@高雅"
    doc.core_properties.comments = "Generated from knowledge governance prototype and interaction notes."
    doc.save(str(OUTPUT))
    print(OUTPUT)


if __name__ == "__main__":
    build()
