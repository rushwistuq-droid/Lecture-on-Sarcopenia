#!/usr/bin/env python3
"""Generate sarcopenia lecture PowerPoint slides."""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.enum.shapes import MSO_SHAPE

# Brand colors
PRIMARY = RGBColor(0x1A, 0x5F, 0x7A)      # Deep teal
SECONDARY = RGBColor(0x57, 0xA3, 0xBD)    # Light teal
ACCENT = RGBColor(0xE8, 0x6C, 0x4A)       # Coral accent
DARK = RGBColor(0x2C, 0x3E, 0x50)
WHITE = RGBColor(0xFF, 0xFF, 0xFF)
LIGHT_BG = RGBColor(0xF0, 0xF4, 0xF7)


def set_slide_bg(slide, color):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = color


def add_title_bar(slide, title_text, subtitle_text=None):
    """Add colored title bar at top."""
    bar = slide.shapes.add_shape(
        MSO_SHAPE.RECTANGLE, Inches(0), Inches(0), Inches(10), Inches(1.2)
    )
    bar.fill.solid()
    bar.fill.fore_color.rgb = PRIMARY
    bar.line.fill.background()

    txBox = slide.shapes.add_textbox(Inches(0.5), Inches(0.15), Inches(9), Inches(0.7))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = WHITE

    if subtitle_text:
        txBox2 = slide.shapes.add_textbox(Inches(0.5), Inches(0.75), Inches(9), Inches(0.4))
        tf2 = txBox2.text_frame
        p2 = tf2.paragraphs[0]
        p2.text = subtitle_text
        p2.font.size = Pt(14)
        p2.font.color.rgb = SECONDARY


def add_bullet_slide(prs, title, bullets, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, title, subtitle)

    txBox = slide.shapes.add_textbox(Inches(0.6), Inches(1.5), Inches(8.8), Inches(5.5))
    tf = txBox.text_frame
    tf.word_wrap = True

    for i, bullet in enumerate(bullets):
        if i == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        p.text = bullet
        p.font.size = Pt(20)
        p.font.color.rgb = DARK
        p.space_after = Pt(12)
        p.level = 0

    return slide


def add_table_slide(prs, title, headers, rows, subtitle=None):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, WHITE)
    add_title_bar(slide, title, subtitle)

    cols = len(headers)
    table_rows = len(rows) + 1
    table = slide.shapes.add_table(
        table_rows, cols, Inches(0.5), Inches(1.6), Inches(9), Inches(0.5 * table_rows)
    ).table

    for j, h in enumerate(headers):
        cell = table.cell(0, j)
        cell.text = h
        cell.fill.solid()
        cell.fill.fore_color.rgb = PRIMARY
        for p in cell.text_frame.paragraphs:
            p.font.bold = True
            p.font.size = Pt(14)
            p.font.color.rgb = WHITE
            p.alignment = PP_ALIGN.CENTER

    for i, row in enumerate(rows):
        for j, val in enumerate(row):
            cell = table.cell(i + 1, j)
            cell.text = val
            for p in cell.text_frame.paragraphs:
                p.font.size = Pt(13)
                p.font.color.rgb = DARK
                p.alignment = PP_ALIGN.CENTER
            if i % 2 == 0:
                cell.fill.solid()
                cell.fill.fore_color.rgb = LIGHT_BG

    return slide


def add_section_slide(prs, section_num, section_title, section_subtitle=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PRIMARY)

    txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = f"Part {section_num}"
    p.font.size = Pt(18)
    p.font.color.rgb = SECONDARY

    txBox2 = slide.shapes.add_textbox(Inches(1), Inches(2.8), Inches(8), Inches(1.5))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = section_title
    p2.font.size = Pt(36)
    p2.font.bold = True
    p2.font.color.rgb = WHITE

    if section_subtitle:
        txBox3 = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(8), Inches(1))
        tf3 = txBox3.text_frame
        p3 = tf3.paragraphs[0]
        p3.text = section_subtitle
        p3.font.size = Pt(18)
        p3.font.color.rgb = SECONDARY

    return slide


def add_quote_slide(prs, quote, attribution=""):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, LIGHT_BG)

    txBox = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(3))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = f"「{quote}」"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = PRIMARY
    p.alignment = PP_ALIGN.CENTER

    if attribution:
        txBox2 = slide.shapes.add_textbox(Inches(1), Inches(5), Inches(8), Inches(0.8))
        tf2 = txBox2.text_frame
        p2 = tf2.paragraphs[0]
        p2.text = f"— {attribution}"
        p2.font.size = Pt(16)
        p2.font.color.rgb = DARK
        p2.alignment = PP_ALIGN.CENTER

    return slide


def create_presentation():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # ===== SLIDE 1: Title =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PRIMARY)

    txBox = slide.shapes.add_textbox(Inches(0.8), Inches(1.5), Inches(8.4), Inches(1.2))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = "2025年 新基準で考える"
    p.font.size = Pt(24)
    p.font.color.rgb = SECONDARY
    p.alignment = PP_ALIGN.CENTER

    txBox2 = slide.shapes.add_textbox(Inches(0.8), Inches(2.5), Inches(8.4), Inches(1.5))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = "サルコペニアと\nMuscle Health"
    p2.font.size = Pt(44)
    p2.font.bold = True
    p2.font.color.rgb = WHITE
    p2.alignment = PP_ALIGN.CENTER

    txBox3 = slide.shapes.add_textbox(Inches(0.8), Inches(4.5), Inches(8.4), Inches(1.5))
    tf3 = txBox3.text_frame
    p3 = tf3.paragraphs[0]
    p3.text = "〜 在宅で暮らし続ける力を、地域で守る 〜"
    p3.font.size = Pt(20)
    p3.font.color.rgb = SECONDARY
    p3.alignment = PP_ALIGN.CENTER

    txBox4 = slide.shapes.add_textbox(Inches(0.8), Inches(5.8), Inches(8.4), Inches(1))
    tf4 = txBox4.text_frame
    p4 = tf4.paragraphs[0]
    p4.text = "【院名を記載】在宅医療クリニック\n対象：ケアマネジャー・訪問看護師・病院連携室スタッフ"
    p4.font.size = Pt(16)
    p4.font.color.rgb = WHITE
    p4.alignment = PP_ALIGN.CENTER

    # ===== SLIDE 2: Agenda (30 min) =====
    add_bullet_slide(prs, "本日の内容（30分）", [
        "1. 2025年基準改定 — なぜ今サルコペニアか（5分）",
        "2. 在宅利用者のリスクと現場のサイン（5分）",
        "3. 見つける・診断する — スクリーニングとAWGS 2025（7分）",
        "4. 介入と在宅チーム医療（5分）",
        "5. ケーススタディ・ご紹介のお願い（8分）",
    ], subtitle="【院名】在宅医療クリニック")

    # ===== Part 1: AWGS 2025 =====
    add_bullet_slide(prs, "サルコペニアとは？ — 2025年の転換", [
        "加齢・不活動・栄養不足・疾患により筋肉量と筋力が低下",
        "2025年：「サルコペニア」→「Muscle Health（筋肉の健康）」へ",
        "",
        "■ 2025年11月 AWGS 2025 発表（Nature Aging）",
        "■ 2025年4月 国内初「栄養管理ガイドライン2025」刊行",
    ])

    add_table_slide(prs, "AWGS 2019 → 2025 主要変更点",
        ["項目", "AWGS 2019", "AWGS 2025"],
        [
            ["確定診断", "低筋肉量＋(低筋力 or 低身体機能)", "低筋肉量＋低筋力"],
            ["身体機能", "診断基準", "アウトカム（治療目標）"],
            ["対象年齢", "主に65歳以上", "50〜64歳の基準も新設"],
            ["筋肉量評価", "身長²補正のみ", "BMI補正を追加"],
        ],
        subtitle="→ 歩けるうちに、握力低下の段階で介入できる"
    )

    # ===== Part 2: Data & signs =====
    add_table_slide(prs, "在宅利用者のリスク — データ",
        ["", "数値", "出典・注"],
        [
            ["地域在住高齢者の有病率", "8.1%", "ROAD study 2024"],
            ["要介護・通所利用者", "51.6〜60.2%", "AWGS2019基準"],
            ["要介護化リスク", "男1.6倍 / 女1.7倍", "vs 非サルコペニア"],
            ["死亡リスク", "男2.0倍 / 女2.3倍", "5.8年追跡研究"],
        ],
        subtitle="在宅利用者の半数以上が該当しうる — 見逃すと予後に直結"
    )

    add_bullet_slide(prs, "現場で気づくサイン → 早期紹介のチャンス", [
        "■ 栄養：「肉が重い」、6ヶ月で体重5%以上（目安3kg）減少",
        "■ 機能：歩行速度低下、椅子立ち困難、年2回以上の転倒",
        "■ その他：握力低下、介護度上昇の原因不明",
        "",
        "→ 介護サービス追加だけでは根本原因に届かない",
        "→ しかし早期の栄養＋運動介入で改善の余地がある（後述）",
    ])

    # ===== Part 3: Screening & diagnosis =====
    add_bullet_slide(prs, "スクリーニング — 日常業務でできること", [
        "■ KCL（基本チェックリスト）",
        "  介護予防事業で使用中 → 追加コストなし",
        "  特定5項目＋年齢でAUC 0.922（AWGS2019基準・地域在住者）",
        "  注目：低栄養・運動器・日常生活関連動作",
        "",
        "■ SARC-F（AWGS2025も推奨）合計≥4点 → 疑い",
        "■ 握力：65歳以上 男<28kg / 女<18kg（訪看で測定可）",
        "■ 指輪っかテスト・下腿周囲径（男<34cm / 女<33cm）",
    ])

    add_bullet_slide(prs, "AWGS 2025 診断フロー", [
        "① スクリーニング（KCL / SARC-F / 危険因子）",
        "② 握力測定 → 低下で「可能性あり（低筋力）」※確定診断ではない",
        "③ 筋肉量（BIA or DXA）→ 低筋力＋低筋肉量で「サルコペニア」確定",
        "④ 身体機能（歩行速度等）→ 介入効果のアウトカム",
        "",
        "地域（ケアマネ・訪看）：①② ／ 在宅医療クリニック：③④＋介入",
    ])

    add_table_slide(prs, "握力カットオフ（AWGS 2025）",
        ["年齢", "男性", "女性"],
        [
            ["65歳以上", "< 28 kg", "< 18 kg"],
            ["50〜64歳", "< 34 kg", "< 20 kg"],
        ],
    )

    # ===== Part 4: Intervention =====
    add_bullet_slide(prs, "リスクは高い — しかし在宅医療で改善の余地がある", [
        "■ 2025栄養ガイドライン【Grade A】",
        "  タンパク質＋運動療法の併用（どちらか一方では不十分）",
        "  1食25g または 1.2 g/kg/日、朝昼晩バランス良く",
        "",
        "■ 75歳以上でも「可逆的な可能性が高い」（ガイドライン2025）",
        "  ※すべての症例で改善が保証されるわけではない",
        "",
        "■ 在宅医療クリニックだからできる介入",
        "  医師（診断・BIA）＋管理栄養士（食事）＋訪看（運動）",
        "  → 当院が多職種カンファのハブとなり、地域で継続支援",
    ])

    # ===== Part 5: Case & referral =====
    add_bullet_slide(prs, "ケーススタディ：Aさん（82歳・要支援1・独居）", [
        "■ きっかけ：3ヶ月で体重3kg減、「肉が重い」、先月転倒",
        "  ケアプランは介護時間延長のみ → 根本原因に届かず",
        "",
        "■ 紹介後の介入",
        "  管理栄養士：1食25gタンパク質の具体メニュー",
        "  訪看：椅子立ち等のレジスタンス運動",
        "  医師：BIA・握力モニタリング",
        "",
        "■ 3ヶ月後：握力改善、転倒なし、食事量回復、要支援1維持",
        "  ※モデルケース（数値は講演用の例）",
    ], subtitle="こんな方がいませんか？")

    add_bullet_slide(prs, "こんな方は、ぜひご紹介ください", [
        "□ 6ヶ月で体重3kg以上（5%以上）減少",
        "□ 食事量・食欲の減少",
        "□ 握力低下 / 歩行速度の低下",
        "□ 過去1年に2回以上の転倒",
        "□ KCLで低栄養・運動器項目に複数「はい」",
        "□ 退院後の機能低下 / 介護度上昇の原因不明",
        "",
        "※ 2項目以上該当 → 紹介を推奨（チェックリストを配布）",
    ])

    add_bullet_slide(prs, "紹介の流れ・当院の体制", [
        "① ケアマネ / 訪看 / 連携室 → 当院へ連絡（FAX・電話）",
        "② 訪問診療・初回評価（握力・BIA・栄養アセスメント）",
        "③ 多職種カンファ → ケアプランに反映",
        "④ 3ヶ月後に再評価（身体機能の改善確認）",
        "",
        "■ 連絡先：TEL【電話番号】 FAX【FAX番号】 担当【担当者名】",
    ])

    # ===== Closing =====
    add_bullet_slide(prs, "まとめ", [
        "① サルコペニアは死亡・要介護リスクを高める — データが示す深刻さ",
        "② しかし早期の栄養＋運動介入で改善の余地がある",
        "③ 在宅医療チームが自宅で評価・介入・再評価まで一貫して実施",
        "",
        "KCL・握力・転倒歴 — 日常業務で気づいたら、ぜひ当院へご紹介ください。",
    ])

    # ===== Thank you =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PRIMARY)

    txBox = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = "ご清聴ありがとうございました"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    txBox2 = slide.shapes.add_textbox(Inches(1), Inches(4.2), Inches(8), Inches(2))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = "【院名】在宅医療クリニック\nTEL: 【電話番号】  FAX: 【FAX番号】\n【住所】"
    p2.font.size = Pt(18)
    p2.font.color.rgb = SECONDARY
    p2.alignment = PP_ALIGN.CENTER

    return prs


if __name__ == "__main__":
    prs = create_presentation()
    output_path = "/workspace/slides/sarcopenia_lecture_2025.pptx"
    import os
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    print(f"Generated {len(prs.slides)} slides -> {output_path}")
