#!/usr/bin/env python3
# PPT深挖第十六轮：抽卡定风格+记忆顺序+配图清单
# 主题：疫苗研发/直播电商/资产配置/领导力/绿色转型，各9页16:9
# 本轮新增（来自第60-64篇学习）：
#   记忆顺序排版：观点按听众记忆顺序排，页面消失后结论还在才算排对（第3页四拍）
#   全流程交付：文案→资料核实→排版→配图→演讲稿同步生成（检查表+备注）
#   图片转可编辑：生图定稿→OCR识别→重建元素，复杂页先试一页验准确率（检查表）
#   提示词不是方法：结构/素材/风格锚点齐了提示词才有效
#   麦肯锡风边界：咨询汇报可高密度逻辑图，演讲大屏降密度放大字
# 延续系统：12栏栅格、结论标题、每页≤3行、镂空位、原生图表纵轴从0、
#   落到人、第8页检查表、备注含口径/未知/示例标注
import os, copy
from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.dml import MSO_LINE_DASH_STYLE
from pptx.oxml.ns import qn
from pptx.chart.data import CategoryChartData
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_MARK

OUT = os.path.dirname(os.path.abspath(__file__))
WHITE = RGBColor(0xFF,0xFF,0xFF)
FONT = "Noto Sans CJK SC"; MONO = "DejaVu Sans Mono"
def C(h): return RGBColor.from_string(h)

MARGIN, GUTTER, COLS = 0.7, 0.24, 12
COL_W = (13.333 - 2*MARGIN - (COLS-1)*GUTTER) / COLS
def col_x(i):  return MARGIN + i*(COL_W+GUTTER)
def span_w(n): return n*COL_W + (n-1)*GUTTER
T_TITLE, T_SUB, T_BODY = 40, 24, 20

def font(run, size, bold=False, color=None, name=FONT):
    f = run.font; f.name = name; f.size = Pt(size); f.bold = bold
    if color is not None: f.color.rgb = color
    rPr = run._r.get_or_add_rPr()
    for tag in ("a:ea","a:cs"):
        e = rPr.find(qn(tag))
        if e is None:
            e = rPr.makeelement(qn(tag), {}); rPr.append(e)
        e.set("typeface", name)

def tb(s,x,y,w,h,text,size=T_BODY,bold=False,color=None,align=PP_ALIGN.LEFT,leading=1.3,name=FONT):
    box = s.shapes.add_textbox(Inches(x),Inches(y),Inches(w),Inches(h))
    tf = box.text_frame; tf.word_wrap = True
    for i,ln in enumerate(text.split("\n")):
        p = tf.paragraphs[0] if i==0 else tf.add_paragraph()
        p.alignment = align; p.line_spacing = leading; p.space_after = Pt(2)
        r = p.add_run(); r.text = ln; font(r,size,bold,color,name)
    return box

def rect(s,x,y,w,h,fill):
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE,Inches(x),Inches(y),Inches(w),Inches(h))
    sh.fill.solid(); sh.fill.fore_color.rgb = fill; sh.line.fill.background(); sh.shadow.inherit=False
    return sh

def hairline(s,deck,x,y,w): return rect(s,x,y,w,0.014,deck["gray"])
def notes(s,t): s.notes_slide.notes_text_frame.text = t + " 口径与未知项见本页标注，示例数据正式使用前换真。"

def apply_master(prs, deck):
    master = prs.slide_masters[0]
    master.background.fill.solid(); master.background.fill.fore_color.rgb = deck["bg"]
    tmp = prs.slides.add_slide(prs.slide_layouts[6])
    for i in range(COLS):
        rect(tmp, col_x(i), 0.16, COL_W, 0.035, deck["accent"] if i == 0 else deck["gray"])
    rect(tmp, 0, 7.42, 13.333, 0.08, deck["accent"])
    tb(tmp, col_x(0), 7.08, span_w(10), 0.3, deck["footer"], 10.5, False, deck["gray"], name=deck.get("mono",FONT))
    spTree = master.shapes._spTree
    for shp in list(tmp.shapes):
        spTree.append(copy.deepcopy(shp._element))
    sldId = prs.slides._sldIdLst[-1]
    prs.part.drop_rel(sldId.rId); del prs.slides._sldIdLst[-1]

def blank(prs): return prs.slides.add_slide(prs.slide_layouts[6])

def header(s, deck, title, page):
    tb(s, col_x(0), 0.34, span_w(9), 0.35, deck["kicker"], 12, True, deck["gray"], name=deck.get("mono",FONT))
    tb(s, col_x(0), 0.78, span_w(12), 0.95, title, T_TITLE, True, deck["ink"], leading=1.15)
    tb(s, col_x(10), 7.08, span_w(2), 0.3, f"{page:02d} / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)

def slot(s, deck, col, y, ncols, h, label, hint):
    x, w = col_x(col), span_w(ncols)
    sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
    sh.fill.background()
    sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2)
    sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH; sh.shadow.inherit = False
    for (x1,y1,x2,y2) in [(x,y,x+w,y+h),(x+w,y,x,y+h)]:
        ln = s.shapes.add_connector(1, Inches(x1), Inches(y1), Inches(x2), Inches(y2))
        ln.line.color.rgb = deck["gray"]; ln.line.width = Pt(0.75); ln.shadow.inherit = False
    tb(s, x+0.3, y+h/2-0.55, w-0.6, 0.55, label, T_SUB, True, deck["accent"], PP_ALIGN.CENTER)
    tb(s, x+0.3, y+h/2+0.1, w-0.6, 0.7, hint, 13, False, deck["gray"], PP_ALIGN.CENTER)
    return sh

def cover(prs, deck):
    s = blank(prs); a = deck["accent"]; big = deck.get("cover_size", T_TITLE)
    if deck.get("dark"): rect(s, 0, 0, 13.333, 0.14, a)
    tb(s, col_x(0), 0.95, span_w(8), 0.4, deck["kicker"], 14, True, a, name=deck.get("mono",FONT))
    tb(s, col_x(0), 1.55, span_w(8), 2.2, deck["title"], big, True, deck["ink"], leading=1.18)
    tb(s, col_x(0), 3.95, span_w(8), 0.6, deck["subtitle"], T_BODY, False, deck["gray"])
    hairline(s, deck, col_x(0), 5.3, span_w(8))
    tb(s, col_x(0), 5.55, span_w(8), 0.4, deck["meta"], 13, False, deck["gray"], name=deck.get("mono",FONT))
    slot(s, deck, 8, 0.95, 4, 5.45, deck["cover_slot_label"], deck["cover_slot"])
    tb(s, col_x(10), 7.08, span_w(2), 0.3, "01 / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)
    notes(s, deck["cover_note"] + f" 本轮方法：{deck['grade']}。版式12栏8+4，配色≤3。")

def conclusion(prs, deck, page=2):
    spec = deck["conclusion"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["items"]) == 3
    for i,(label,desc) in enumerate(spec["items"]):
        y = 2.25 + i*1.5
        tb(s, col_x(0), y, span_w(1), 0.6, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(6), 0.55, label, T_SUB, True, deck["ink"])
        tb(s, col_x(1), y+0.58, span_w(6), 0.5, desc, T_BODY, False, deck["gray"])
        if i < 2: hairline(s, deck, col_x(0), y+1.24, span_w(7))
    slot(s, deck, 7, 2.25, 5, 4.3, spec["slot_label"], spec["slot"])
    notes(s, spec["note"])

def story(prs, deck, page=3):
    spec = deck["story"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["beats"]) == 4
    hairline(s, deck, col_x(0), 3.1, span_w(12))
    for i,(label,desc) in enumerate(spec["beats"]):
        x = col_x(i*3)
        sh = s.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(2.8), Inches(0.62), Inches(0.62))
        sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background(); sh.shadow.inherit=False
        tb(s, x, 2.94, 0.62, 0.35, str(i+1), 18, True, deck["on_accent"], PP_ALIGN.CENTER)
        if i < 3: tb(s, col_x(i*3+2)+COL_W-0.1, 2.9, 0.6, 0.4, "›", T_SUB, True, deck["gray"], PP_ALIGN.CENTER)
        tb(s, x, 3.75, span_w(3), 0.55, label, T_SUB, True, deck["ink"])
        tb(s, x, 4.4, span_w(3), 1.1, desc, T_BODY, False, deck["gray"])
    tb(s, col_x(0), 6.05, span_w(12), 0.5, spec["line"], T_BODY, True, deck["accent"])
    notes(s, spec["note"])

def chart_page(prs, deck, page=4):
    spec = deck["chart"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0, 2.15, 7, 4.25, spec["slot_label"], spec["slot"])
    tb(s, col_x(0), 6.52, span_w(7), 0.3, spec["unit"], 11, False, deck["gray"])
    cd = CategoryChartData(); cd.categories = spec["cats"]
    for name, vals in spec["series"]: cd.add_series(name, vals)
    gf = s.shapes.add_chart(spec["type"], Inches(col_x(7)), Inches(2.15), Inches(span_w(5)), Inches(3.0), cd)
    ch = gf.chart; ch.has_title = False; ch.has_legend = False
    va = ch.value_axis; va.minimum_scale = 0
    va.has_major_gridlines = True; va.major_gridlines.format.line.color.rgb = deck["gray"]
    va.tick_labels.font.size = Pt(11); va.tick_labels.font.name = FONT
    va.tick_labels.font.color.rgb = deck["ink"]
    va.major_tick_mark = XL_TICK_MARK.OUTSIDE
    ca = ch.category_axis; ca.tick_labels.font.size = Pt(12); ca.tick_labels.font.name = FONT
    ca.tick_labels.font.color.rgb = deck["ink"]
    for ser in ch.series:
        try:
            fill = ser.format.fill; fill.solid(); fill.fore_color.rgb = deck["accent"]
        except Exception: pass
        try:
            ser.format.line.color.rgb = deck["accent"]; ser.format.line.width = Pt(2.75)
        except Exception: pass
        ser.has_data_labels = True; dl = ser.data_labels; dl.show_value = True
        dl.position = XL_LABEL_POSITION.OUTSIDE_END; dl.font.size = Pt(11); dl.font.name = FONT
        dl.font.color.rgb = deck["ink"]; dl.number_format = '0'
    tb(s, col_x(7), 5.3, span_w(5), 0.35, "原生占位图 · 双击改数", 12, True, deck["gray"])
    tb(s, col_x(7), 5.72, span_w(5), 0.95, spec["read"], T_BODY, True, deck["ink"])
    notes(s, spec["note"] + " 镂空图表位贴外部图，右侧原生图保留可编辑口径；纵轴从0起，数字页不用生图。")

def photo_page(prs, deck, page=5):
    spec = deck["photo"]; s = blank(prs); header(s, deck, spec["title"], page)
    slot(s, deck, 0, 2.15, 8, 4.4, spec["slot_label"], spec["slot"])
    tb(s, col_x(0), 6.65, span_w(8), 0.3, spec["caption"], 11, False, deck["gray"])
    for i, row in enumerate(spec["rows"]):
        y = 2.5 + i*1.55
        tb(s, col_x(8), y, span_w(1), 0.55, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(9), y+0.02, span_w(3), 1.15, row, T_BODY, True, deck["ink"])
        if i < 2: hairline(s, deck, col_x(8), y+1.22, span_w(4))
    notes(s, spec["note"] + " 照片替换后检查：不拉伸、不遮脸、图注写明时间地点来源。")

def compare(prs, deck, page=6):
    spec = deck["compare"]; s = blank(prs); header(s, deck, spec["title"], page)
    hairline(s, deck, col_x(0), 2.35, span_w(6))
    tb(s, col_x(0), 2.52, span_w(6), 0.35, spec.get("left_tag","避开"), 13, True, deck["gray"])
    tb(s, col_x(0), 2.98, span_w(6), 0.85, spec["left"], T_SUB, True, deck["gray"], leading=1.2)
    rect(s, col_x(6), 2.35, span_w(6), 1.55, deck["accent"])
    tb(s, col_x(6)+0.3, 2.52, span_w(6)-0.6, 0.35, spec.get("right_tag","选它"), 13, True, deck["on_accent"])
    tb(s, col_x(6)+0.3, 2.98, span_w(6)-0.6, 0.85, spec["right"], T_SUB, True, deck["on_accent"], leading=1.2)
    for i, row in enumerate(spec["rows"]):
        y = 4.45 + i*1.18
        tb(s, col_x(0), y, span_w(1), 0.55, f"0{i+2}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(11), 0.8, row, T_SUB, True, deck["ink"], leading=1.2)
        if i == 0: hairline(s, deck, col_x(0), y+0.92, span_w(12))
    notes(s, spec["note"])

def next_page(prs, deck, page=7):
    rows, note = deck["next"]; s = blank(prs); header(s, deck, "落到人：下一步谁做、何时交", page)
    tb(s, col_x(1), 2.0, span_w(6), 0.35, "下一步", 12, True, deck["gray"])
    tb(s, col_x(7), 2.0, span_w(2), 0.35, "责任人", 12, True, deck["gray"])
    tb(s, col_x(9), 2.0, span_w(3), 0.35, "期限", 12, True, deck["gray"], PP_ALIGN.RIGHT)
    for i,(act,owner,when) in enumerate(rows):
        y = 2.6 + i*1.35
        tb(s, col_x(0), y, span_w(1), 0.55, f"0{i+1}", T_SUB, True, deck["accent"], name=deck.get("mono",FONT))
        tb(s, col_x(1), y-0.04, span_w(6), 0.85, act, T_SUB, True, deck["ink"], leading=1.2)
        tb(s, col_x(7), y, span_w(2), 0.6, owner, T_BODY, True, deck["accent"])
        tb(s, col_x(9), y, span_w(3), 0.6, when, T_BODY, False, deck["gray"], PP_ALIGN.RIGHT)
        if i < 2: hairline(s, deck, col_x(0), y+1.05, span_w(12))
    notes(s, note)

def checklist8(prs, deck, page=8):
    s = blank(prs); header(s, deck, deck["check_title"], page)
    tb(s, col_x(9), 0.34, span_w(3), 0.35, "导出前必查", 12, True, deck["accent"], PP_ALIGN.RIGHT)
    assert len(deck["check"]) == 6
    for i, item in enumerate(deck["check"]):
        col, row = (0 if i % 2 == 0 else 6), i // 2
        x, y = col_x(col), 2.55 + row*1.42
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(y+0.05), Inches(0.34), Inches(0.34))
        sh.fill.background(); sh.line.color.rgb = deck["accent"]; sh.line.width = Pt(2.25); sh.shadow.inherit=False
        tb(s, x+0.62, y-0.04, span_w(6)-0.62, 0.7, item, T_SUB, True, deck["ink"])
        if row < 2 and col == 0: hairline(s, deck, col_x(0), y+1.1, span_w(12))
    notes(s, deck["check_note"])

def closing(prs, deck, page=9):
    spec = deck["closing"]; s = blank(prs); a = deck["accent"]
    rect(s, 0, 0, 0.28, 7.42, a)
    tb(s, col_x(0), 1.2, span_w(11), 0.4, deck["kicker"], 14, True, a, name=deck.get("mono",FONT))
    tb(s, col_x(0), 1.95, span_w(11), 1.9, spec["title"], deck.get("cover_size",T_TITLE), True, deck["ink"], leading=1.2)
    tb(s, col_x(0), 4.2, span_w(11), 0.6, spec["line"], T_BODY, False, deck["gray"])
    hairline(s, deck, col_x(0), 5.35, span_w(11))
    tb(s, col_x(0), 5.62, span_w(11), 0.45, spec["cta"], 16, True, a)
    tb(s, col_x(10), 7.08, span_w(2), 0.3, "09 / 09", 10.5, False, deck["gray"], PP_ALIGN.RIGHT)
    notes(s, spec["note"])


# ---- 第十五轮新增三页型（来自第55-59篇学习）----
def style_pick(prs, deck, page=2):
    spec = deck["style"]; s = blank(prs); header(s, deck, spec["title"], page)
    assert len(spec["samples"]) == 4
    for i,(name,desc) in enumerate(spec["samples"]):
        x = col_x(i*3); chosen = (i == spec["chosen"])
        sh = s.shapes.add_shape(MSO_SHAPE.RECTANGLE, Inches(x), Inches(2.15), Inches(span_w(3)), Inches(3.1))
        if chosen:
            sh.fill.solid(); sh.fill.fore_color.rgb = deck["accent"]; sh.line.fill.background()
        else:
            sh.fill.background(); sh.line.color.rgb = deck["gray"]; sh.line.width = Pt(1.5)
            sh.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        sh.shadow.inherit = False
        fg = deck["on_accent"] if chosen else deck["ink"]
        sub = deck["on_accent"] if chosen else deck["gray"]
        tb(s, x+0.25, 2.4, span_w(3)-0.5, 0.5, chr(65+i), T_SUB, True, fg)
        tb(s, x+0.25, 3.05, span_w(3)-0.5, 0.9, name, T_SUB, True, fg, leading=1.2)
        tb(s, x+0.25, 4.05, span_w(3)-0.5, 0.9, desc, 14, False, sub, leading=1.25)
        tb(s, x+0.25, 4.78, span_w(3)-0.5, 0.35, "★ 定版锚点" if chosen else "落选留档", 13, True, fg)
    tb(s, col_x(0), 5.6, span_w(12), 0.55, spec["line"], T_BODY, True, deck["accent"])
    tb(s, col_x(0), 6.25, span_w(12), 0.4, "抽卡定风格：先出4张样张挑1张作锚点，再延伸整套，不用形容词定风格。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：4张样张同内容不同风格，挑1张定版，落选留档可回退；整套以锚点延伸保一致。")

def quote_sort(prs, deck, page=3):
    spec = deck["quote"]; s = blank(prs); header(s, deck, spec["title"], page)
    tb(s, col_x(0), 1.95, span_w(6), 0.35, "口述原话（不编新词）", 12, True, deck["gray"])
    tb(s, col_x(7), 1.95, span_w(5), 0.35, "归类后的标题（从原话挑）", 12, True, deck["accent"])
    assert len(spec["rows"]) == 3
    for i,(raw,title) in enumerate(spec["rows"]):
        y = 2.55 + i*1.35
        tb(s, col_x(0), y, span_w(6), 0.95, "“" + raw + "”", T_BODY, False, deck["ink"], leading=1.25)
        tb(s, col_x(6), y+0.05, span_w(1), 0.5, "→", T_SUB, True, deck["accent"], PP_ALIGN.CENTER)
        tb(s, col_x(7), y-0.02, span_w(5), 0.95, title, T_SUB, True, deck["accent"], leading=1.2)
        if i < 2: hairline(s, deck, col_x(0), y+1.08, span_w(12))
    tb(s, col_x(0), 6.7, span_w(12), 0.35, "只归类、挑标题、排序——内容是自己的话，就不像AI写的。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：口述原话喂入，要求不编新词、只归类挑标题排序；设计系统挂载一次全套复用，小改自己动手。")

def image_list(prs, deck, page=4):
    spec = deck["imglist"]; s = blank(prs); header(s, deck, spec["title"], page)
    heads = [(0,1,"页"),(1,5,"每页标题"),(6,4,"配哪张图"),(10,2,"状态")]
    for col,n,label in heads:
        tb(s, col_x(col), 1.95, span_w(n), 0.35, label, 12, True, deck["gray"],
           PP_ALIGN.RIGHT if col==10 else PP_ALIGN.LEFT)
    hairline(s, deck, col_x(0), 2.38, span_w(12))
    assert len(spec["rows"]) == 4
    for i,(pg,title,img,st) in enumerate(spec["rows"]):
        y = 2.65 + i*0.98
        tb(s, col_x(0), y, span_w(1), 0.5, pg, T_BODY, True, deck["accent"])
        tb(s, col_x(1), y-0.03, span_w(5), 0.7, title, T_SUB, True, deck["ink"], leading=1.15)
        tb(s, col_x(6), y, span_w(4), 0.7, img, T_BODY, False, deck["gray"], leading=1.2)
        tb(s, col_x(10), y, span_w(2), 0.5, st, T_BODY, True, deck["accent"], PP_ALIGN.RIGHT)
        if i < 3: hairline(s, deck, col_x(0), y+0.78, span_w(12))
    tb(s, col_x(0), 6.75, span_w(12), 0.35, "先列清单确认再生成，图不对题当场拦；原文图提取不重画，不要底部小字提前说。", 13, False, deck["gray"])
    notes(s, spec["note"] + " 方法：生成前列每页标题+配图清单并确认；论文/研报原图定位引用不让AI重画图表。")

def deck_base(**kw):
    d = dict(bg=WHITE, ink=C("141414"), gray=C("6B7280"), on_accent=WHITE)
    d.update(kw); return d

DECKS = [
 deck_base(file="01-疫苗研发.pptx", accent=C("0369A1"),
  grade="抽卡定风格+记忆顺序+配图清单；疫苗研发先讲保护效力再讲进度",
  kicker="疫苗研发 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲效力\n再讲进度", subtitle="抗原、免疫原性、保护效力、安全性，一页讲清",
  meta="候选株：＿＿＿　｜　阶段：临床前/临床　｜　数据为示例",
  cover_slot_label="电镜图位", cover_slot="替换为病毒电镜示意\n竖版裁切 · 标注来源",
  cover_note="证据：数据为示例结构，正式汇报换真实研究数据并注明出处；不构成诊疗建议，效力表述以注册研究为准。",
  style=dict(title="抽卡定风格：学术克制版胜出", chosen=1,
   samples=[("深色震撼","大面积深底\n发布会感强"),("学术克制","白底细线\n图表优先"),("杂志编辑","大标题留白\n故事感强"),("商务蓝图","色块分区\n汇报感强")],
   line="选B：评审场合数据是主角，风格退后一步。",
   note="样张同内容四风格对比；疫苗评审选克制版，震撼版留给发布会场合。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("病原威胁","先说清防什么\n流行株在变"),("抗原设计","选哪段抗原\n为什么选它"),
          ("保护效力","中和抗体多高\n动物攻毒结果"),("安全边界","不良反应清单\n未完成项摊开")],
   line="页面消失后，效力与安全边界还在——这才算排对。",
   note="记忆顺序示例：威胁→设计→效力→安全；演讲稿与页面同步生成，口径放备注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","中和抗体逐针爬升","原文滴度曲线图","已确认"),("P6","安全性不藏短板","不良反应原表","待补数"),
         ("封面","先讲效力再讲进度","电镜示意图","已确认"),("附录","方法可复现","免疫程序原图","已确认")],
   note="配图清单示例；原文图提取不重画，缺图待补不让AI编造。"),
  chart=dict(title="看清效力：中和抗体逐针爬升", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["针1","针2","针3","对照"], series=[("中和抗体指数（示例）",(28,54,79,12))],
   slot_label="原文图位（镂空）", slot="贴入原文滴度曲线\n标注检测方法",
   unit="镂空位 · 中和抗体指数（示例，口径见备注）", read="三针爬升\n对照组拉开差距",
   note="证据（示例）：检测方法、样本量、时间点放备注；示例数据不可引用，不构成诊疗建议。"),
  compare=dict(title="砍掉进度焦虑：换成效力门槛", left="先报时间表，效力后补", right="效力过门槛，再谈进度",
   rows=["进度快不等于能上市","门槛对应评审标准"],
   note="证据（示例）：效力门槛与未完成研究清单放备注。"),
  next=([("补安全性数据：随访收尾","研究负责人","本季度"),("核原文图：逐张对出处","汇报人","上会前"),("演讲稿同步：逐页对齐","项目支持","本月内")],
   "证据：未完成研究与缺图清单放备注；未补齐不对外宣称。"),
  check_title="第8页检查表：疫苗篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","原文图未重画","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、原文图、演讲稿、换真六项；图片版转可编辑先试一页验OCR准确率。",
  closing=dict(title="效力过关\n进度才算数", line="风格已定版，配图清单在备注，缺项不编造。",
   cta="下一步：补安全随访 → 核原文图 → 对齐演讲稿",
   note="结尾：重申效力门槛与安全边界，不新增承诺。")),
 deck_base(file="02-直播电商.pptx", accent=C("EA580C"),
  grade="抽卡定风格+记忆顺序+配图清单；直播电商先讲转化再讲场观",
  kicker="直播电商 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲转化\n再讲场观", subtitle="选品、脚本、转化、复购，一页讲清",
  meta="直播间：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="直播截图位", cover_slot="替换为直播间截图\n竖版裁切 · 9:16",
  cover_note="证据：数据为示例结构，正式复盘换后台真实数据并注明统计周期；不承诺销量与收益。",
  style=dict(title="抽卡定风格：杂志编辑版胜出", chosen=2,
   samples=[("深色震撼","霓虹大字\n夜店感强"),("学术克制","白底细线\n太素"),("杂志编辑","大标题留白\n封面感强"),("商务蓝图","色块分区\n太正经")],
   line="选C：封面感对齐直播语境，数据页仍克制。",
   note="样张同内容四风格；直播复盘选杂志版，数据页回到克制保可读。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("谁在看","人群画像先行\n不是所有人"),("为什么买","痛点一句话\n价格锚点"),
          ("转化多少","点击到下单\n逐段漏斗"),("复购如何","老客占比\n售后口碑")],
   line="页面消失后，转化与复购还在——这才算排对。",
   note="记忆顺序示例：人群→理由→转化→复购；演讲稿同步，口径放备注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","转化率逐场爬升","后台漏斗截图","已确认"),("P6","场观不等于成交","成交结构原图","已确认"),
         ("封面","先讲转化再讲场观","直播间截图","已确认"),("附录","选品表可复用","选品表截图","待更新")],
   note="配图清单示例；后台截图脱敏，缺图待补不编造。"),
  chart=dict(title="看清转化：转化率逐场爬升", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["第1场","第2场","第3场","第4场"], series=[("转化率%（示例）",(1,2,3,4))],
   slot_label="后台图位（镂空）", slot="贴入后台漏斗截图\n注明统计周期",
   unit="镂空位 · 转化率 %（示例，口径见备注）", read="转化4%\n脚本改版后爬升",
   note="证据（示例）：场次、口径、改版节点放备注；示例数据不可引用。"),
  compare=dict(title="砍掉场观崇拜：换成转化复购", left="场观高就报喜", right="转化复购一起看",
   rows=["场观高不等于卖得动","复购对应真实口碑"],
   note="证据（示例）：转化定义与归因窗口放备注。"),
  next=([("脚本库沉淀：开场模板","主播负责人","本月内"),("复盘低转化：逐场拆","运营支持","每周"),("更新选品表：标转化","选品运营","下周一")],
   "证据：低转化清单与脚本模板放备注。"),
  check_title="第8页检查表：直播篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","后台截图已脱敏","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、脱敏、演讲稿、换真六项；图片版转可编辑先试一页。",
  closing=dict(title="转化先行\n复购收口", line="风格已定版，选品表在备注，场观不报喜。",
   cta="下一步：沉淀脚本 → 拆低转化 → 更新选品表",
   note="结尾：重申转化与复购双指标，不承诺销量。")),
 deck_base(file="03-资产配置.pptx", accent=C("0F4C81"),
  grade="抽卡定风格+记忆顺序+配图清单；资产配置先讲回撤再讲收益",
  kicker="资产配置 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲回撤\n再讲收益", subtitle="目标、股债配比、再平衡、纪律，一页讲清",
  meta="组合：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="净值图位", cover_slot="替换为组合净值图\n竖版裁切 · 标注区间",
  cover_note="证据：数据为示例结构，不构成投资建议；正式方案换真实持仓与行情并注明来源与日期。",
  style=dict(title="抽卡定风格：商务蓝图版胜出", chosen=3,
   samples=[("深色震撼","红橙大字\n煽动感强"),("学术克制","白底细线\n偏论文"),("杂志编辑","大标题留白\n偏故事"),("商务蓝图","色块分区\n决策感强")],
   line="选D：配置决策要分区清楚，煽动风先排除。",
   note="样张同内容四风格；资产配置选蓝图版，麦肯锡高密度只用于咨询汇报不用于大屏。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("钱要干嘛","目标与期限\n先于产品"),("能亏多少","回撤上限\n写死再配"),
          ("怎么配比","股债现金\n各占多少"),("何时再平衡","偏离阈值\n纪律执行")],
   line="页面消失后，回撤上限与纪律还在——这才算排对。",
   note="记忆顺序示例：目标→回撤→配比→纪律；演讲稿同步，假设放备注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","回撤逐年收窄","净值回撤原图","已确认"),("P6","收益不承诺","情景测算原表","已确认"),
         ("封面","先讲回撤再讲收益","净值图截图","待更新"),("附录","假设可追溯","配置假设表","已确认")],
   note="配图清单示例；行情图注明区间与来源，缺图不编造。"),
  chart=dict(title="看清回撤：最大回撤逐年收窄", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["2022","2023","2024","2025"], series=[("最大回撤%（示例）",(18,14,11,8))],
   slot_label="原文图位（镂空）", slot="贴入净值回撤原图\n注明数据源",
   unit="镂空位 · 最大回撤 %（示例，口径见备注）", read="回撤8%\n再平衡纪律生效",
   note="证据（示例）：回撤口径、样本区间、数据源放备注；示例不可引用，不构成投资建议。"),
  compare=dict(title="砍掉收益承诺：换成回撤纪律", left="只讲年化能到多少", right="先讲最坏回撤多少",
   rows=["收益承诺不可信","回撤对应仓位纪律"],
   note="证据（示例）：最坏情景测算与再平衡规则放备注。"),
  next=([("复核目标期限：逐项对","配置负责人","本季度"),("再平衡检查：偏离阈值","运营支持","每月"),("纪律写死：回撤上限","决策人","调仓前")],
   "证据：假设表与再平衡规则放备注；未复核不调仓。"),
  check_title="第8页检查表：配置篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","数据源已注明","无收益承诺表述","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、来源、无承诺、换真六项；演讲稿同步生成。",
  closing=dict(title="回撤先行\n收益后置", line="假设与纪律在备注，配置等复核。",
   cta="下一步：复核目标 → 查偏离 → 守回撤上限",
   note="结尾：重申回撤与纪律，不构成投资建议。")),
 deck_base(file="04-领导力.pptx", accent=C("7C3AED"),
  grade="抽卡定风格+记忆顺序+配图清单；领导力先讲决策质量再讲气场",
  kicker="领导力 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲决策\n再讲气场", subtitle="判断、授权、复盘、梯队，一页讲清",
  meta="团队：＿＿＿　｜　周期：＿＿＿　｜　数据为示例",
  cover_slot_label="现场照片位", cover_slot="替换为团队工作照\n竖版裁切 · 人物授权",
  cover_note="证据：数据为示例结构，正式分享换真实案例并脱敏到团队层级，不点名个人评价。",
  style=dict(title="抽卡定风格：学术克制版胜出", chosen=1,
   samples=[("深色震撼","大字压场\n压迫感强"),("学术克制","白底细线\n讨论感强"),("杂志编辑","大标题留白\n偏宣传"),("商务蓝图","色块分区\n偏汇报")],
   line="选B：领导力议题要能讨论，克制版留白给发言。",
   note="样张同内容四风格；领导力讨论选克制版，避免压迫感。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("判断从哪来","信息与框架\n先于直觉"),("授权到哪层","谁能拍板\n边界写清"),
          ("复盘怎么开","对事不对人\n结论落台账"),("梯队谁接班","关键岗备份\n提前培养")],
   line="页面消失后，授权边界与复盘还在——这才算排对。",
   note="记忆顺序示例：判断→授权→复盘→梯队；演讲稿同步，案例脱敏。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","决策周期逐季缩短","决策台账原图","已脱敏"),("P6","气场不等于领导力","授权矩阵原表","已确认"),
         ("封面","先讲决策再讲气场","团队工作照","已授权"),("附录","复盘模板可查","复盘文档截图","已确认")],
   note="配图清单示例；台账与照片脱敏授权逐项标注。"),
  chart=dict(title="看清决策：决策周期逐季缩短", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["Q1","Q2","Q3","Q4"], series=[("决策周期天（示例）",(12,9,7,5))],
   slot_label="台账图位（镂空）", slot="贴入决策台账原图\n注明统计口径",
   unit="镂空位 · 决策周期天（示例，口径见备注）", read="周期5天\n授权下放后缩短",
   note="证据（示例）：决策定义、样本量、授权节点放备注；示例不可引用。"),
  compare=dict(title="砍掉气场表演：换成决策台账", left="气场拉满，决策没人跟", right="台账可查，授权清楚",
   rows=["气场强不等于判断准","台账对应可复盘"],
   note="证据（示例）：决策台账与授权矩阵放备注，脱敏。"),
  next=([("授权矩阵落地：逐岗确认","团队负责人","本月内"),("复盘会固定：结论入台账","部门负责人","每周"),("关键岗备份：名单培养","组织支持","本季度")],
   "证据：授权矩阵与备份名单放备注，脱敏。"),
  check_title="第8页检查表：领导力篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","个人评价已脱敏","演讲稿已同步","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、脱敏、演讲稿、换真六项。",
  closing=dict(title="决策先行\n气场后置", line="台账与授权矩阵在备注，气场不报喜。",
   cta="下一步：落授权 → 固定复盘 → 培养备份",
   note="结尾：重申决策与授权，不点名个人。")),
 deck_base(file="05-绿色转型.pptx", accent=C("15803D"),
  grade="抽卡定风格+记忆顺序+配图清单；绿色转型先讲减碳实绩再讲口号",
  kicker="绿色转型 · 示例", footer="抽卡定风格 · 记忆顺序 · 配图清单 · 数据为示例",
  title="先讲减碳\n再讲口号", subtitle="能耗、工艺、供应链、核查，一页讲清",
  meta="主体：＿＿＿　｜　年度：＿＿＿　｜　数据为示例",
  cover_slot_label="厂区照片位", cover_slot="替换为厂区现场照\n竖版裁切 · 人物授权",
  cover_note="证据：数据为示例结构，未经第三方核查不宣称达标；正式披露换核查数据并注明标准与范围。",
  style=dict(title="抽卡定风格：杂志编辑版胜出", chosen=2,
   samples=[("深色震撼","大字口号\n宣传感强"),("学术克制","白底细线\n偏报告"),("杂志编辑","大标题留白\n纪实感强"),("商务蓝图","色块分区\n偏汇报")],
   line="选C：纪实感压过口号感，实绩页仍克制。",
   note="样张同内容四风格；绿色转型选纪实版，口号版易显漂绿先排除。"),
  story=dict(title="记忆顺序：听众只记住四件事",
   beats=[("碳从哪来","能耗盘点\n先摸家底"),("工艺怎么改","改造清单\n投入产出"),
          ("供应链管住没","上游排放\n审计覆盖"),("核查过没过","第三方结论\n未过不宣称")],
   line="页面消失后，减碳实绩与核查还在——这才算排对。",
   note="记忆顺序示例：盘点→改造→供应链→核查；演讲稿同步，口径放备注。"),
  imglist=dict(title="配图清单：生成前先确认",
   rows=[("P5","碳强度逐年下降","核查报告原图","待核查"),("P6","供应链短板摊开","审计结果原表","已确认"),
         ("封面","先讲减碳再讲口号","厂区现场照片","已授权"),("附录","披露口径可查","标准对照表","已确认")],
   note="配图清单示例；照片授权、核查状态逐项标注，缺项不编造。"),
  chart=dict(title="看清减碳：碳强度逐年下降", type=XL_CHART_TYPE.COLUMN_CLUSTERED,
   cats=["2022","2023","2024","2025"], series=[("碳强度指数（示例）",(100,91,83,74))],
   slot_label="核查图位（镂空）", slot="贴入核查报告原图\n注明标准与范围",
   unit="镂空位 · 碳强度指数（示例，口径见备注）", read="强度74\n待第三方核查",
   note="证据（示例）：核算标准、范围、核查状态放备注；未核查不宣称达标，示例不可引用。"),
  compare=dict(title="砍掉口号漂绿：换成核查实绩", left="口号拉满，数字没核查", right="核查到哪，披露到哪",
   rows=["形象好不等于真减碳","核查对应可信度"],
   note="证据（示例）：核查机构、标准、未覆盖范围放备注。"),
  next=([("送第三方核查：碳数据","转型负责人","本年度"),("补供应链审计：短板销账","采购支持","本季度"),("披露口径统一：标准对照","运营支持","报告前")],
   "证据：核查计划与审计台账放备注；未核查不宣称。"),
  check_title="第8页检查表：转型篇逐项打勾",
  check=["风格锚点已定版","记忆顺序四拍齐","配图清单已确认","照片授权已确认","核查状态已标注","示例数据已换真"],
  check_note="检查：锚点、记忆顺序、清单、授权、核查、换真六项；演讲稿同步生成。",
  closing=dict(title="减碳先行\n口号后置", line="核查状态在备注，未核查不宣称达标。",
   cta="下一步：送核查 → 补审计 → 统一口径",
   note="结尾：重申减碳实绩与核查，不新增口号承诺。")),
]

def build(deck):
    prs = Presentation(); prs.slide_width = Inches(13.333); prs.slide_height = Inches(7.5)
    apply_master(prs, deck)
    cover(prs, deck); style_pick(prs, deck); story(prs, deck); image_list(prs, deck)
    chart_page(prs, deck, page=5); compare(prs, deck, page=6); next_page(prs, deck, page=7)
    checklist8(prs, deck, page=8); closing(prs, deck, page=9)
    assert len(prs.slides._sldIdLst) == 9
    path = os.path.join(OUT, deck["file"]); prs.save(path); print("saved", path)

if __name__ == "__main__":
    for d in DECKS: build(d)
