"""
小児血液検査基準値 報告書生成スクリプト

reference_values.js の元データ (国立成育医療研究センター / 田中敏章ら 2008,
Uemura O et al. 2011) を Word 文書化する。
出典確認・院内資料配布・第三者レビュー用。
"""

from pathlib import Path
from datetime import date

from docx import Document
from docx.shared import Pt, Cm, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.enum.table import WD_ALIGN_VERTICAL
from docx.oxml.ns import qn
from docx.oxml import OxmlElement


# ============================================================
# データ（reference_values.js と完全に同じ値）
# ============================================================

AGE_LABELS = [
    ("0ヵ月", 0), ("1ヵ月", 1), ("3ヵ月", 3), ("6ヵ月", 6),
    ("1歳", 12), ("2歳", 24), ("3歳", 36), ("6歳", 72),
    ("12歳", 144), ("15歳", 180),
]

# Cre 用の年齢 (PDF にある区分)
CRE_AGE_LABELS = [
    ("3〜5ヵ月", 3), ("6〜8ヵ月", 6), ("9〜11ヵ月", 9),
    ("1歳", 12), ("2歳", 24), ("3歳", 36),
    ("4歳", 48), ("5歳", 60), ("6歳", 72),
    ("7歳", 84), ("8歳", 96), ("9歳", 108),
    ("10歳", 120), ("11歳", 132),
    ("12歳", 144), ("13歳", 156), ("14歳", 168), ("15歳", 180),
]

TESTS = [
    # ===== 血液一般検査 =====
    {
        "id": "WBC", "name": "白血球数 (WBC)", "unit": "×10³/μL",
        "category": "血液一般",
        "gender_specific": True,
        "male": {0:(4.8,18.5),1:(4.7,18.6),3:(4.6,18.9),6:(4.4,19.1),
                 12:(4.3,19.6),24:(4.2,19.5),36:(4.2,19.0),72:(4.1,16.3),
                 144:(4.0,10.7),180:(3.9,9.8)},
        "female": {0:(4.8,18.5),1:(4.7,18.6),3:(4.6,18.9),6:(4.4,19.1),
                   12:(4.3,19.1),24:(4.2,18.8),36:(4.2,18.3),72:(4.1,15.0),
                   144:(3.8,10.1),180:(3.8,9.4)},
    },
    {
        "id": "RBC", "name": "赤血球数 (RBC)", "unit": "×10⁴/μL",
        "category": "血液一般",
        "gender_specific": True,
        "male": {0:(290,410),1:(298,440),3:(340,500),6:(380,523),
                 12:(393,538),24:(400,540),36:(405,535),72:(410,529),
                 144:(415,540),180:(425,560)},
        "female": {0:(290,410),1:(298,440),3:(340,500),6:(380,523),
                   12:(393,538),24:(400,535),36:(405,530),72:(410,520),
                   144:(407,510),180:(400,510)},
    },
    {
        "id": "Hb", "name": "ヘモグロビン (Hb)", "unit": "g/dL",
        "category": "血液一般",
        "gender_specific": True,
        "male": {0:(8.7,13.5),1:(9.0,13.5),3:(9.5,13.7),6:(10.0,14.2),
                 12:(10.5,14.1),24:(10.7,14.2),36:(11.0,14.2),72:(11.5,14.4),
                 144:(12.2,15.7),180:(12.6,16.5)},
        "female": {0:(8.7,13.5),1:(9.0,13.5),3:(9.5,13.7),6:(10.0,14.2),
                   12:(10.7,14.1),24:(10.9,14.2),36:(11.1,14.2),72:(11.5,14.4),
                   144:(11.9,14.9),180:(11.8,14.9)},
    },
    {
        "id": "Ht", "name": "ヘマトクリット (Ht)", "unit": "%",
        "category": "血液一般",
        "gender_specific": True,
        "male": {0:(25.5,39.0),1:(26.6,40.0),3:(28.5,41.1),6:(30.0,41.6),
                 12:(32.0,42.4),24:(33.0,43.0),36:(33.5,43.0),72:(34.8,43.0),
                 144:(35.8,45.0),180:(36.4,48.0)},
        "female": {0:(25.5,39.0),1:(26.6,40.0),3:(28.5,41.1),6:(30.0,41.6),
                   12:(31.7,42.4),24:(32.5,43.0),36:(33.0,43.0),72:(34.5,43.0),
                   144:(35.0,43.0),180:(35.0,43.6)},
    },
    {
        "id": "MCV", "name": "MCV", "unit": "fL",
        "category": "血液一般",
        "gender_specific": True,
        "male": {0:(88.8,104.0),1:(81.5,96.0),3:(74.0,89.0),6:(72.2,87.2),
                 12:(71.3,86.9),24:(71.5,86.0),36:(73.0,86.0),72:(75.5,87.0),
                 144:(78.0,92.0),180:(79.5,94.5)},
        "female": {0:(88.8,104.0),1:(81.5,96.0),3:(74.0,89.0),6:(72.2,87.2),
                   12:(71.3,87.4),24:(71.7,87.0),36:(73.0,87.0),72:(75.5,88.0),
                   144:(78.0,93.0),180:(79.5,96.5)},
    },
    {
        "id": "MCH", "name": "MCH", "unit": "pg",
        "category": "血液一般",
        "gender_specific": True,
        "male": {0:(30.5,34.2),1:(27.0,32.5),3:(24.0,30.0),6:(23.3,29.5),
                 12:(23.0,30.0),24:(23.5,30.0),36:(24.0,30.0),72:(25.3,30.0),
                 144:(26.1,31.5),180:(26.8,32.3)},
        "female": {0:(30.5,34.2),1:(27.0,32.5),3:(24.0,30.0),6:(23.3,29.5),
                   12:(23.0,30.0),24:(24.0,30.0),36:(24.7,30.0),72:(25.7,30.5),
                   144:(26.0,32.3),180:(26.0,33.0)},
    },
    {
        "id": "MCHC", "name": "MCHC", "unit": "%",
        "category": "血液一般",
        "gender_specific": False,
        "common": {0:(32.2,36.4),1:(32.0,36.3),3:(31.8,35.9),6:(31.6,35.6),
                   12:(31.6,35.7),24:(31.7,35.8),36:(32.0,35.9),72:(32.5,36.0),
                   144:(32.5,36.0),180:(32.4,35.9)},
    },
    {
        "id": "PLT", "name": "血小板数 (PLT)", "unit": "×10⁴/μL",
        "category": "血液一般",
        "gender_specific": False,
        "common": {0:(28.0,91.0),1:(27.0,88.0),3:(25.0,82.0),6:(22.0,76.0),
                   12:(16.8,65.0),24:(18.0,62.0),36:(18.0,58.0),72:(18.0,51.0),
                   144:(18.0,44.0),180:(17.0,41.0)},
    },

    # ===== 生化学 =====
    {
        "id": "TP", "name": "総蛋白 (TP)", "unit": "g/dL",
        "category": "生化学（蛋白）",
        "gender_specific": False,
        "common": {0:(4.7,6.4),1:(4.9,6.6),3:(5.1,6.8),6:(5.3,7.2),
                   12:(5.7,7.5),24:(5.9,7.7),36:(6.0,7.7),72:(6.2,7.7),
                   144:(6.3,7.8),180:(6.3,7.8)},
    },
    {
        "id": "ALB", "name": "アルブミン (ALB)", "unit": "g/dL",
        "category": "生化学（蛋白）",
        "gender_specific": False,
        "common": {0:(3.0,4.1),1:(3.1,4.3),3:(3.1,4.6),6:(3.2,4.8),
                   12:(3.4,4.7),24:(3.4,4.8),36:(3.5,4.7),72:(3.6,4.7),
                   144:(3.8,4.7),180:(3.8,4.8)},
    },
    {
        "id": "AST", "name": "AST (GOT)", "unit": "IU/L",
        "category": "生化学（肝胆道）",
        "gender_specific": True,
        "male": {0:(20,62),1:(21,64),3:(22,66),6:(25,68),
                 12:(23,57),24:(24,49),36:(24,43),72:(24,38),
                 144:(15,31),180:(14,30)},
        "female": {0:(20,62),1:(21,64),3:(22,66),6:(25,68),
                   12:(24,57),24:(24,50),36:(24,44),72:(24,38),
                   144:(15,30),180:(13,28)},
    },
    {
        "id": "ALT", "name": "ALT (GPT)", "unit": "IU/L",
        "category": "生化学（肝胆道）",
        "gender_specific": True,
        "male": {0:(11,45),1:(12,50),3:(13,56),6:(13,55),
                 12:(9,38),24:(9,34),36:(9,30),72:(9,28),
                 144:(9,32),180:(9,35)},
        "female": {0:(11,45),1:(12,50),3:(13,56),6:(13,55),
                   12:(9,38),24:(9,34),36:(9,30),72:(9,27),
                   144:(9,28),180:(9,29)},
    },
    {
        "id": "LDH", "name": "LD (LDH)", "unit": "IU/L",
        "category": "生化学（肝胆道）",
        "gender_specific": False,
        "common": {0:(198,404),1:(201,405),3:(205,418),6:(211,428),
                   12:(202,437),24:(195,400),36:(190,365),72:(175,320),
                   144:(145,270),180:(130,250)},
    },
    {
        "id": "ALP", "name": "ALP", "unit": "IU/L",
        "category": "生化学（肝胆道）",
        "gender_specific": True,
        "male": {0:(530,1610),1:(510,1620),3:(480,1620),6:(420,1580),
                 12:(395,1339),24:(410,1250),36:(420,1200),72:(440,1230),
                 144:(455,1500),180:(270,1200)},
        "female": {0:(530,1610),1:(510,1620),3:(480,1620),6:(420,1580),
                   12:(395,1289),24:(410,1150),36:(420,1130),72:(460,1250),
                   144:(300,1380),180:(155,900)},
    },
    {
        "id": "GGT", "name": "γ-GT (γ-GTP)", "unit": "IU/L",
        "category": "生化学（肝胆道）",
        "gender_specific": True,
        "male": {0:(50,350),1:(30,250),3:(15,150),6:(8,90),
                 12:(6,45),24:(6,34),36:(6,20),72:(7,20),
                 144:(8,37),180:(9,48)},
        "female": {0:(50,350),1:(30,250),3:(15,150),6:(8,90),
                   12:(6,45),24:(6,34),36:(6,20),72:(7,20),
                   144:(8,34),180:(9,41)},
    },
    {
        "id": "ChE", "name": "コリンエステラーゼ (ChE)", "unit": "IU/L",
        "category": "生化学（肝胆道）",
        "gender_specific": False,
        "common": {0:(200,442),1:(205,457),3:(219,460),6:(230,468),
                   12:(250,485),24:(250,490),36:(250,485),72:(250,480),
                   144:(235,460),180:(220,445)},
    },
    {
        "id": "TBIL", "name": "総ビリルビン (T-Bil)", "unit": "mg/dL",
        "category": "生化学（肝胆道）",
        "gender_specific": False,
        "common": {0:(0.4,3.2),1:(0.3,2.3),3:(0.1,0.8),6:(0.1,0.6),
                   12:(0.2,0.7),24:(0.2,0.8),36:(0.3,0.9),72:(0.3,0.9),
                   144:(0.3,1.1),180:(0.3,1.3)},
    },
    {
        "id": "CK", "name": "CK (CPK)", "unit": "IU/L",
        "category": "生化学（筋）",
        "gender_specific": True,
        "male": {0:(44,310),1:(44,315),3:(43,321),6:(42,321),
                 12:(39,299),24:(43,293),36:(43,270),72:(46,230),
                 144:(51,270),180:(50,275)},
        "female": {0:(44,310),1:(44,315),3:(43,321),6:(42,321),
                   12:(39,295),24:(43,290),36:(43,270),72:(46,230),
                   144:(45,210),180:(41,180)},
    },
    {
        "id": "BUN", "name": "尿素窒素 (BUN)", "unit": "mg/dL",
        "category": "生化学（腎）",
        "gender_specific": False,
        "common": {0:(3.7,15.5),1:(2.8,14.5),3:(2.2,14.1),6:(2.3,15.0),
                   12:(3.7,18.6),24:(4.5,19.0),36:(5.5,19.3),72:(6.6,19.6),
                   144:(6.8,19.2),180:(6.8,18.8)},
    },
    {
        "id": "UA", "name": "尿酸 (UA)", "unit": "mg/dL",
        "category": "生化学（腎）",
        "gender_specific": True,
        "male": {0:(1.8,5.3),1:(2.0,5.6),3:(2.3,5.9),6:(2.5,6.2),
                 12:(2.6,6.5),24:(2.6,6.4),36:(2.6,6.4),72:(2.6,6.5),
                 144:(3.0,7.0),180:(3.6,7.6)},
        "female": {0:(1.8,5.3),1:(2.0,5.6),3:(2.3,5.9),6:(2.5,6.2),
                   12:(2.6,6.4),24:(2.6,6.3),36:(2.6,6.3),72:(2.6,6.1),
                   144:(2.9,6.3),180:(2.9,6.4)},
    },
    {
        "id": "Na", "name": "ナトリウム (Na)", "unit": "mEq/L",
        "category": "生化学（電解質）",
        "gender_specific": False,
        "common": {0:(135,143),1:(135,143),3:(135,143),6:(135,143),
                   12:(135,143),24:(135,143),36:(136,144),72:(137,144),
                   144:(138,144),180:(138,144)},
    },
    {
        "id": "K", "name": "カリウム (K)", "unit": "mEq/L",
        "category": "生化学（電解質）",
        "gender_specific": False,
        "common": {0:(4.1,6.0),1:(4.2,5.9),3:(4.1,5.6),6:(4.0,5.4),
                   12:(3.6,5.1),24:(3.6,4.9),36:(3.6,4.8),72:(3.6,4.7),
                   144:(3.6,4.7),180:(3.7,4.7)},
    },
    {
        "id": "Cl", "name": "クロール (Cl)", "unit": "mEq/L",
        "category": "生化学（電解質）",
        "gender_specific": False,
        "common": {0:(101,111),1:(101,111),3:(101,111),6:(101,110),
                   12:(101,110),24:(101,110),36:(101,110),72:(101,110),
                   144:(102,109),180:(102,109)},
    },
    {
        "id": "Ca", "name": "カルシウム (Ca)", "unit": "mg/dL",
        "category": "生化学（電解質）",
        "gender_specific": False,
        "common": {0:(9.0,11.0),1:(9.0,11.0),3:(9.0,11.0),6:(9.0,11.0),
                   12:(8.8,10.6),24:(8.8,10.5),36:(8.8,10.3),72:(8.7,10.2),
                   144:(8.7,10.1),180:(8.7,10.0)},
    },
    {
        "id": "IP", "name": "無機リン (IP)", "unit": "mg/dL",
        "category": "生化学（電解質）",
        "gender_specific": False,
        "common": {0:(5.0,7.7),1:(4.8,7.5),3:(4.5,7.1),6:(4.2,6.7),
                   12:(3.9,6.2),24:(3.8,6.0),36:(3.8,5.9),72:(3.9,5.8),
                   144:(3.6,5.8),180:(3.2,5.5)},
    },
    {
        "id": "TCHO", "name": "総コレステロール (T-Cho)", "unit": "mg/dL",
        "category": "生化学（脂質）",
        "gender_specific": False,
        "common": {0:(109,218),1:(113,225),3:(118,230),6:(124,238),
                   12:(126,247),24:(125,247),36:(125,240),72:(125,230),
                   144:(125,230),180:(127,230)},
    },
]


CRE_DATA = {
    "common_under12": {  # 12歳未満は男女共通
        3:(0.12,0.27),6:(0.13,0.33),9:(0.14,0.35),
        12:(0.14,0.35),24:(0.17,0.45),36:(0.20,0.39),
        48:(0.20,0.41),60:(0.25,0.45),72:(0.25,0.48),
        84:(0.28,0.50),96:(0.27,0.53),108:(0.30,0.55),
        120:(0.30,0.61),132:(0.34,0.61),
    },
    "male_12plus": {144:(0.39,0.62),156:(0.40,0.81),168:(0.54,1.05),180:(0.47,0.93)},
    "female_12plus": {144:(0.39,0.69),156:(0.40,0.70),168:(0.46,0.72),180:(0.47,0.72)},
}


# ============================================================
# Word 文書生成
# ============================================================

def set_cell_bg(cell, color_hex):
    tc_pr = cell._tc.get_or_add_tcPr()
    shd = OxmlElement('w:shd')
    shd.set(qn('w:val'), 'clear')
    shd.set(qn('w:color'), 'auto')
    shd.set(qn('w:fill'), color_hex)
    tc_pr.append(shd)


def set_cell_borders(cell):
    tc_pr = cell._tc.get_or_add_tcPr()
    borders = OxmlElement('w:tcBorders')
    for edge in ('top', 'left', 'bottom', 'right'):
        border = OxmlElement(f'w:{edge}')
        border.set(qn('w:val'), 'single')
        border.set(qn('w:sz'), '4')
        border.set(qn('w:color'), 'B0B0B0')
        borders.append(border)
    tc_pr.append(borders)


def set_jp_font(run, size_pt=10.5, bold=False, color=None):
    run.font.name = 'Yu Gothic'
    run.font.size = Pt(size_pt)
    run.bold = bold
    if color:
        run.font.color.rgb = color
    rPr = run._element.get_or_add_rPr()
    rFonts = rPr.find(qn('w:rFonts'))
    if rFonts is None:
        rFonts = OxmlElement('w:rFonts')
        rPr.append(rFonts)
    rFonts.set(qn('w:eastAsia'), 'Yu Gothic')


def add_heading(doc, text, level=1):
    p = doc.add_paragraph()
    run = p.add_run(text)
    if level == 0:
        set_jp_font(run, 18, bold=True, color=RGBColor(0x1f, 0x4e, 0x79))
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    elif level == 1:
        set_jp_font(run, 14, bold=True, color=RGBColor(0x1f, 0x4e, 0x79))
    elif level == 2:
        set_jp_font(run, 12, bold=True, color=RGBColor(0x2e, 0x75, 0xb6))
    else:
        set_jp_font(run, 10.5, bold=True)
    return p


def add_para(doc, text, size=10.5, bold=False):
    p = doc.add_paragraph()
    run = p.add_run(text)
    set_jp_font(run, size, bold=bold)
    return p


def fmt_value(v):
    if isinstance(v, float):
        if v == int(v):
            return f"{int(v)}"
        return f"{v:g}"
    return str(v)


def add_test_table(doc, test):
    """1検査項目分のテーブルを追加。性差ありなら男女両方を1表に並列で表示。"""
    add_heading(doc, f"■ {test['name']}　単位: {test['unit']}", level=2)

    if test["gender_specific"]:
        # ヘッダー: 年齢 | 男児 下限 | 男児 上限 | 女児 下限 | 女児 上限
        cols = 5
        table = doc.add_table(rows=1 + len(AGE_LABELS), cols=cols)
        table.alignment = WD_ALIGN_PARAGRAPH.CENTER
        headers = ["年齢", "男児 下限", "男児 上限", "女児 下限", "女児 上限"]
        for i, h in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = ""
            run = cell.paragraphs[0].add_run(h)
            set_jp_font(run, 10, bold=True, color=RGBColor(0xff, 0xff, 0xff))
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_bg(cell, "2E75B6")
            set_cell_borders(cell)

        for row_idx, (age_label, months) in enumerate(AGE_LABELS, start=1):
            m_lo, m_hi = test["male"][months]
            f_lo, f_hi = test["female"][months]
            values = [age_label, fmt_value(m_lo), fmt_value(m_hi),
                      fmt_value(f_lo), fmt_value(f_hi)]
            for i, v in enumerate(values):
                cell = table.rows[row_idx].cells[i]
                cell.text = ""
                run = cell.paragraphs[0].add_run(v)
                set_jp_font(run, 10, bold=(i == 0))
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                set_cell_borders(cell)
                if row_idx % 2 == 0:
                    set_cell_bg(cell, "F2F7FC")
    else:
        cols = 3
        table = doc.add_table(rows=1 + len(AGE_LABELS), cols=cols)
        headers = ["年齢", "下限値", "上限値"]
        for i, h in enumerate(headers):
            cell = table.rows[0].cells[i]
            cell.text = ""
            run = cell.paragraphs[0].add_run(h)
            set_jp_font(run, 10, bold=True, color=RGBColor(0xff, 0xff, 0xff))
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_bg(cell, "2E75B6")
            set_cell_borders(cell)
        for row_idx, (age_label, months) in enumerate(AGE_LABELS, start=1):
            lo, hi = test["common"][months]
            values = [age_label, fmt_value(lo), fmt_value(hi)]
            for i, v in enumerate(values):
                cell = table.rows[row_idx].cells[i]
                cell.text = ""
                run = cell.paragraphs[0].add_run(v)
                set_jp_font(run, 10, bold=(i == 0))
                cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
                cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
                set_cell_borders(cell)
                if row_idx % 2 == 0:
                    set_cell_bg(cell, "F2F7FC")

    doc.add_paragraph()


def add_creatinine_table(doc):
    add_heading(doc, "■ クレアチニン (Cre)　単位: mg/dL", level=2)
    add_para(doc, "酵素法。下限値=2.5パーセンタイル、上限値=97.5パーセンタイル。"
                  "11歳以下は男女共通、12歳以上は性別ごと。",
             size=9)
    age_keys = sorted(set(list(CRE_DATA["common_under12"].keys()) + [144,156,168,180]))
    age_label_map = {m: lbl for lbl, m in CRE_AGE_LABELS}

    table = doc.add_table(rows=1 + len(age_keys), cols=5)
    headers = ["年齢", "男児 2.5pct", "男児 97.5pct", "女児 2.5pct", "女児 97.5pct"]
    for i, h in enumerate(headers):
        cell = table.rows[0].cells[i]
        cell.text = ""
        run = cell.paragraphs[0].add_run(h)
        set_jp_font(run, 10, bold=True, color=RGBColor(0xff, 0xff, 0xff))
        cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
        cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
        set_cell_bg(cell, "2E75B6")
        set_cell_borders(cell)

    for row_idx, m in enumerate(age_keys, start=1):
        if m < 144:
            lo, hi = CRE_DATA["common_under12"][m]
            values = [age_label_map[m], fmt_value(lo), fmt_value(hi),
                      fmt_value(lo), fmt_value(hi)]
        else:
            ml, mh = CRE_DATA["male_12plus"][m]
            fl, fh = CRE_DATA["female_12plus"][m]
            values = [age_label_map[m], fmt_value(ml), fmt_value(mh),
                      fmt_value(fl), fmt_value(fh)]
        for i, v in enumerate(values):
            cell = table.rows[row_idx].cells[i]
            cell.text = ""
            run = cell.paragraphs[0].add_run(v)
            set_jp_font(run, 10, bold=(i == 0))
            cell.paragraphs[0].alignment = WD_ALIGN_PARAGRAPH.CENTER
            cell.vertical_alignment = WD_ALIGN_VERTICAL.CENTER
            set_cell_borders(cell)
            if row_idx % 2 == 0:
                set_cell_bg(cell, "F2F7FC")
    doc.add_paragraph()


def build():
    doc = Document()

    # ページ余白
    for section in doc.sections:
        section.top_margin = Cm(2.0)
        section.bottom_margin = Cm(2.0)
        section.left_margin = Cm(2.0)
        section.right_margin = Cm(2.0)

    # タイトル
    add_heading(doc, "小児血液検査 基準値レファレンス", level=0)
    add_heading(doc, "アプリケーション搭載データの出典・全項目一覧", level=2)
    add_para(doc, f"作成日: {date.today().isoformat()}", size=10).alignment = WD_ALIGN_PARAGRAPH.RIGHT
    doc.add_paragraph()

    # 出典
    add_heading(doc, "1. データ出典", level=1)
    add_para(doc,
             "本アプリケーションが採用している小児血液検査基準値は、"
             "日本人小児を対象とした下記の論文・解説に基づきます。"
             "値の算出には潜在基準値抽出法 (latent reference value extraction method) "
             "が用いられており、健常児を含む一般診療検体から成人とは異なる小児固有の基準範囲を推定しています。")
    add_para(doc, "【主出典】", bold=True)
    add_para(doc,
             "・田中敏章, 山下　敦, 市原清志: 潜在基準値抽出法による"
             "小児臨床検査基準範囲の設定. 日本小児科学会雑誌 112(7): 1117-1132, 2008.")
    add_para(doc,
             "・奥山虎之 (国立成育医療研究センター 臨床検査部) "
             "「小児臨床検査基準値」 小児科学レクチャー vol.3 no.2 2013, p.531-543.")
    add_para(doc, "【クレアチニン (Cre) のみ】", bold=True)
    add_para(doc,
             "・Uemura O, Honda M, Matsuyama T, et al. "
             "Age, gender, and body length effects on reference serum creatinine "
             "levels determined by an enzymatic method in Japanese children: "
             "a multicenter study. Clin Exp Nephrol 15: 694-699, 2011.")

    # 注意事項
    add_heading(doc, "2. 利用上の注意", level=1)
    notes = [
        "本アプリケーションの基準値は、上記出典に掲載されている代表年齢 "
        "（0/1/3/6ヵ月、1/2/3/6/12/15歳）に基づきます。それ以外の年齢に対しては、"
        "選択された月齢以下で最も近い基準年齢の値を表示します（区分の左閉右開方式）。",
        "新生児期・乳児期早期は値の変動が大きく、特に WBC・Hb・Ht・MCV・MCH・"
        "ALP・γ-GT・総ビリルビンなどは日齢単位で大きく変化します。出生から1ヵ月未満の解釈は慎重に行ってください。",
        "ALP は思春期 (二次性徴) に伴い骨成長が活発になるため、12〜15歳前後で再上昇します。"
        "また、女児のほうが男児より早期にピークを迎えます。",
        "Hb は思春期以降、男児では上昇し女児では横ばいとなり、性差が顕在化します。",
        "クレアチニンは筋量に依存するため、本表は標準的体格を想定した参考値です。"
        "腎機能評価には推算 GFR (eGFR) も併用してください。",
        "本アプリケーションは臨床判断を代替するものではありません。最終的な解釈は"
        "担当医師の判断と施設基準値（採用測定機器・試薬による補正）に基づいてください。",
    ]
    for n in notes:
        p = doc.add_paragraph(style='List Bullet')
        run = p.add_run(n)
        set_jp_font(run, 10.5)

    doc.add_page_break()

    # 全項目データ
    add_heading(doc, "3. 全項目 基準値一覧", level=1)
    add_para(doc, "アプリケーション内蔵データと同一の値を以下に転記します。", size=10)

    categories = []
    seen = set()
    for t in TESTS:
        if t["category"] not in seen:
            seen.add(t["category"])
            categories.append(t["category"])

    for cat in categories:
        add_heading(doc, f"▼ {cat}", level=1)
        for t in TESTS:
            if t["category"] == cat:
                add_test_table(doc, t)
        if cat == "生化学（腎）":
            add_creatinine_table(doc)

    # 末尾
    doc.add_page_break()
    add_heading(doc, "4. 改変・転載について", level=1)
    add_para(doc,
             "本ファイルに掲載した数値は、出典の許可表記に従い「許可を得て改変転載」"
             "された二次資料 (国立成育医療研究センター 小児科学レクチャー vol.3 no.2 2013) "
             "を一次参照として転記したものです。商用配布や原典に対する大幅改変を行う場合は、"
             "原著作者および出版社の許諾を別途得てください。")

    out_path = Path(__file__).resolve().parent.parent / "reports" / "小児血液検査_基準値レファレンス.docx"
    out_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(out_path)
    print(f"Saved: {out_path}")


if __name__ == "__main__":
    build()
