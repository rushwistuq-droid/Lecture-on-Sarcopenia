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

    # ===== SLIDE 2: Agenda =====
    add_bullet_slide(prs, "本日の内容", [
        "1. なぜ今、サルコペニアなのか（2025年基準改定）",
        "2. 在宅高齢者の現状とデータ",
        "3. 現場で見つける — スクリーニングの方法",
        "4. AWGS 2025 診断基準のポイント",
        "5. 介入のエビデンス — 2025栄養ガイドライン",
        "6. 在宅チーム医療でできること",
        "7. ご紹介のタイミングと連携の流れ",
        "8. ケーススタディ・Q&A",
    ])

    # ===== SLIDE 3: Self intro =====
    add_bullet_slide(prs, "当院について", [
        "【院名・所在地・連絡先を記載】",
        "",
        "■ 提供サービス",
        "  ・訪問診療（医師による在宅医療）",
        "  ・訪問看護連携 / 訪問管理栄養士",
        "  ・多職種カンファレンス",
        "  ・握力・BIA（体組成）による筋肉評価",
        "",
        "■ 本講演の目的",
        "  サルコペニアの早期発見・介入を地域で共有し、",
        "  利用者の在宅生活を支える連携を深める",
    ])

    # ===== PART 1 =====
    add_section_slide(prs, 1, "なぜ今、サルコペニアなのか", "2025年 診断基準改定の意味")

    add_bullet_slide(prs, "サルコペニアとは？", [
        "加齢・不活動・栄養不足・疾患により",
        "筋肉量と筋力が低下した状態",
        "",
        "2016年：ICD-10-CM で正式な疾病コード登録",
        "2019年：日本の介護予防マニュアルに明記",
        "",
        "2025年：概念が「サルコペニア」→「Muscle Health（筋肉の健康）」へ",
        "         生涯を通じた筋肉管理の時代へ",
    ])

    add_table_slide(prs, "AWGS 2019 → 2025 主要変更点",
        ["項目", "AWGS 2019", "AWGS 2025"],
        [
            ["確定診断", "低筋肉量＋(低筋力 or 低身体機能)", "低筋肉量＋低筋力"],
            ["身体機能", "診断基準", "アウトカム指標（治療目標）"],
            ["対象年齢", "主に65歳以上", "50〜64歳の基準も新設"],
            ["筋肉量評価", "身長²補正のみ", "BMI補正を追加"],
            ["フレームワーク", "—", "WHO ICOPE統合ケア"],
        ],
        subtitle="2025年11月 Nature Aging 掲載"
    )

    add_bullet_slide(prs, "2025年改定のポイント", [
        "■ 身体機能は「診断基準」→「治療の目標」に",
        "  → 歩けるうちに、握力低下の段階で介入できる",
        "",
        "■ 50代からの評価対象拡大",
        "  → 早期発見・予防の時代へ",
        "",
        "■ WHO ICOPE（統合ケア）との統合",
        "  基本評価→詳細評価→ケアプラン→実施→再評価",
        "",
        "■ 2025年4月：国内初「栄養管理ガイドライン2025」刊行",
    ])

    add_quote_slide(prs,
        "75歳以上の高齢者では、体重減少やサルコペニアの診断時点では\nまだ可逆的な状況である可能性が高い",
        "サルコペニア・フレイル栄養管理ガイドライン2025"
    )

    # ===== PART 2 =====
    add_section_slide(prs, 2, "在宅高齢者の現状", "データが示す「見えないリスク」")

    add_table_slide(prs, "サルコペニア有病率",
        ["対象", "有病率", "出典"],
        [
            ["地域在住高齢者", "8.1%", "ROAD study 2024"],
            ["75-79歳", "22%", "東京都健康長寿医療センター"],
            ["80歳以上", "男32% / 女48%", "同上"],
            ["要介護・通所利用者", "51.6〜60.2%", "複数研究"],
        ],
        subtitle="在宅・要介護の利用者の半数以上が該当"
    )

    add_table_slide(prs, "サルコペニアと予後",
        ["アウトカム", "男性", "女性"],
        [
            ["総死亡リスク", "2.0倍", "2.3倍"],
            ["要介護発生リスク", "1.6倍", "1.7倍"],
            ["転倒・骨折", "リスク増加", "リスク増加"],
            ["ADL制限", "関連", "関連"],
        ],
        subtitle="5.8年追跡研究（東京都健康長寿医療センター, 2021）"
    )

    add_bullet_slide(prs, "在宅現場で見られるサイン", [
        "■ 栄養面",
        "  ・「最近、肉が重い」「食べられない」",
        "  ・6ヶ月で体重3kg（5%）以上の減少",
        "",
        "■ 身体機能",
        "  ・歩行速度の低下、階段がつらい",
        "  ・椅子から立ち上がりにくい",
        "  ・過去1年に2回以上の転倒",
        "",
        "■ その他",
        "  ・握力の低下、服がゆるくなった",
        "  ・介護度が上がり続けるが原因不明",
    ])

    # ===== PART 3 =====
    add_section_slide(prs, 3, "現場で見つける", "スクリーニングの方法")

    add_bullet_slide(prs, "基本チェックリスト（KCL）の活用", [
        "■ すでに介護予防事業で使用している25項目",
        "  → 追加コストなしでサルコペニアスクリーニング可能",
        "",
        "■ 2025年研究（福井大学, 442名）",
        "  KCL＋年齢でAUC 0.922の高精度",
        "",
        "■ 注目領域",
        "  ・低栄養状態（体重減少・食事量）",
        "  ・運動器の機能（歩行・階段）",
        "  ・日常生活関連動作",
        "",
        "■ SARC-F（5項目質問票）も補助的に使用可能",
        "  合計≥4点でサルコペニア疑い",
    ])

    add_bullet_slide(prs, "SARC-F 5項目", [
        "S — Strength（力）：荷物を持てますか？",
        "A — Assistance in walking（歩行）：部屋を歩けますか？",
        "R — Rise from a chair（椅子立ち）：立ち上がれますか？",
        "C — Climb stairs（階段）：10段登れますか？",
        "F — Falls（転倒）：過去1年に転倒しましたか？",
        "",
        "各項目 0〜2点、合計 ≥4点 → サルコペニア疑い",
        "→ 詳細評価（握力・筋肉量）へ",
    ])

    add_bullet_slide(prs, "その他の簡便スクリーニング", [
        "■ 指輪っかテスト",
        "  両手の親指と人差し指でふくらはぎを囲む",
        "  → 指輪ができる = 筋肉量低下の可能性",
        "",
        "■ 下腿周囲径",
        "  男性 < 34cm、女性 < 33cm → 評価へ",
        "",
        "■ 握力（訪問看護で測定可能）",
        "  65歳以上：男性 < 28kg、女性 < 18kg",
        "  50-64歳：男性 < 34kg、女性 < 20kg",
    ])

    # ===== PART 4 =====
    add_section_slide(prs, 4, "AWGS 2025 診断基準", "確定診断のフロー")

    add_bullet_slide(prs, "AWGS 2025 診断フロー", [
        "Step 1：症例発見（スクリーニング）",
        "  KCL / SARC-F / 下腿周囲径 / 危険因子",
        "",
        "Step 2：握力測定",
        "  低下 →「サルコペニアの可能性あり（低筋力）」",
        "  正常＋危険因子 →「サルコペニアのリスクあり」",
        "",
        "Step 3：筋肉量測定（DXA or BIA）",
        "  低筋力 ＋ 低筋肉量 →「サルコペニア」確定",
        "",
        "Step 4：身体機能をアウトカムとして評価",
        "  歩行速度・SPPB・TUG等 → 介入効果の判定に",
    ])

    add_table_slide(prs, "握力・筋肉量カットオフ（AWGS 2025）",
        ["", "65歳以上 男性", "65歳以上 女性", "50-64歳 男性", "50-64歳 女性"],
        [
            ["握力", "< 28 kg", "< 18 kg", "< 34 kg", "< 20 kg"],
            ["SMI(DXA)", "< 7.0", "< 5.4", "< 7.2", "< 5.5"],
        ],
        subtitle="SMI: 四肢骨格筋量指数 (kg/m²)"
    )

    add_bullet_slide(prs, "WHO ICOPE 統合ケアフロー", [
        "AWGS 2025はICOPE（Integrated Care for Older People）と統合",
        "",
        "① 基本的評価（地域・プライマリケア）",
        "   ↓ KCL, SARC-F, 危険因子",
        "② 詳細な評価（在宅医療クリニック）",
        "   ↓ 握力, BIA/DXA, 栄養アセスメント",
        "③ 個別化されたケアプラン",
        "   ↓ 多職種カンファ",
        "④ 実施とモニタリング",
        "   ↓ 訪問診療, 栄養指導, リハ",
        "⑤ 再評価（3ヶ月後）",
        "   ↓ 身体機能（アウトカム）の改善確認",
    ])

    # ===== PART 5 =====
    add_section_slide(prs, 5, "介入のエビデンス", "2025栄養管理ガイドライン")

    add_bullet_slide(prs, "2025栄養管理ガイドライン — 強い推奨", [
        "■ タンパク質＋運動療法の併用【Grade A】",
        "  ・1食25g または 1.2 g/kg/日",
        "  ・朝昼晩バランス良く摂取",
        "  ・肉・魚・大豆・乳製品から",
        "",
        "■ ロイシン・HMB含有アミノ酸介入【Grade A】",
        "  ・筋肉量・筋力・身体機能の改善",
        "",
        "■ ビタミンD不足時の複合介入【Grade B】",
        "  ・運動＋タンパク質との併用",
        "",
        "※ 薬物療法で有効性が示されたものは現時点でない",
    ])

    add_bullet_slide(prs, "在宅での介入 — 栄養＋運動の両輪", [
        "■ 栄養介入（管理栄養士）",
        "  ・訪問栄養指導：冷蔵庫の中身を見て具体指導",
        "  ・1食25gタンパク質の具体的メニュー提案",
        "  ・嚥下配慮した食形態調整",
        "",
        "■ 運動介入（PT/OT/看護師）",
        "  ・レジスタンストレーニング（週2-3回）",
        "  ・椅子からの立ち上がり、ステップ運動",
        "  ・転倒予防プログラム",
        "",
        "■ どちらか一方では不十分 → 必ず併用",
    ])

    add_bullet_slide(prs, "多職種連携 — 在宅チーム医療", [
        "■ 医師：診断・治療方針・慢性疾患管理",
        "■ 看護師（訪看）：日常観察・握力測定・運動支援",
        "■ 管理栄養士：栄養評価・食事指導",
        "■ PT/OT：機能評価・リハプログラム",
        "■ ケアマネ：ケアプラン調整・サービス調整",
        "■ 訪問介護：食事介助・見守り・情報共有",
        "",
        "→ 在宅医療クリニックが「ハブ」となり多職種を束ねる",
    ])

    # ===== PART 6: Case studies =====
    add_section_slide(prs, 6, "ケーススタディ", "こんな方がいませんか？")

    add_bullet_slide(prs, "Case 1：Aさん（82歳・要支援1・独居）", [
        "■ きっかけ",
        "  3ヶ月で体重3kg減、「肉が重い」、先月転倒",
        "",
        "■ 紹介元：ケアマネ → 当院",
        "",
        "■ 介入",
        "  ・訪問管理栄養士：1食25gタンパク質の具体メニュー",
        "  ・訪看：レジスタンス運動（椅子立ち）",
        "  ・医師：BIA評価、握力モニタリング",
        "",
        "■ 3ヶ月後",
        "  握力+2kg、転倒なし、食事量回復、要支援1維持",
    ])

    add_bullet_slide(prs, "Case 2：Bさん（75歳・要介護2・心不全）", [
        "■ きっかけ",
        "  退院後ADL低下、食事摂取量50%",
        "",
        "■ 紹介元：病院連携室 → 訪看経由 → 当院",
        "",
        "■ 介入",
        "  ・医師：心不全管理下でのタンパク質強化",
        "  ・管理栄養士：心臓リハ食＋タンパク質強化",
        "  ・PT：座位・立位の筋力強化",
        "",
        "■ 3ヶ月後",
        "  介護度維持、再入院回避、ADL改善",
    ])

    add_bullet_slide(prs, "Case 3：Cさん（68歳・要支援1）", [
        "■ きっかけ",
        "  KCLで低栄養・運動器項目に複数「はい」",
        "",
        "■ 紹介元：地域包括支援センター → 当院",
        "",
        "■ 介入",
        "  ・AWGS 2025の50-64歳基準で評価",
        "  ・早期Muscle Healthプログラム",
        "",
        "■ 3ヶ月後",
        "  サルコペニアリスクから正常範囲へ",
        "  → 早期介入の重要性を実証",
    ])

    # ===== PART 7: Referral =====
    add_section_slide(prs, 7, "ご紹介のお願い", "連携の流れ")

    add_bullet_slide(prs, "こんな方は、ぜひご紹介ください", [
        "□ 6ヶ月で体重3kg以上（5%以上）減少",
        "□ 食事量・食欲の減少",
        "□ 握力低下（男28kg/女18kg未満 ※65歳以上）",
        "□ 歩行速度の低下",
        "□ 過去1年に2回以上の転倒",
        "□ KCLで低栄養・運動器項目に複数「はい」",
        "□ 退院後の機能低下",
        "□ 慢性疾患＋活動量低下",
        "□ 介護度上昇の原因がはっきりしない",
    ])

    add_bullet_slide(prs, "紹介の流れ", [
        "① ケアマネ / 訪看 / 連携室 → 当院へ連絡",
        "   （FAX / 電話 / 紹介シート）",
        "",
        "② 当院が訪問診療・初回評価",
        "   握力・BIA・栄養アセスメント",
        "",
        "③ 多職種カンファレンス",
        "   目標共有 → ケアプランに反映",
        "",
        "④ 3ヶ月後に再評価",
        "   身体機能（アウトカム）の改善を確認",
        "",
        "※ 紹介シートは本日お配りします",
    ])

    add_bullet_slide(prs, "当院の提供体制", [
        "■ 訪問診療（医師）",
        "  ・握力・BIA（体組成）測定",
        "  ・サルコペニア診断・治療方針決定",
        "",
        "■ 訪問管理栄養士",
        "  ・栄養アセスメント・食事指導",
        "",
        "■ 多職種カンファレンス",
        "  ・ケアマネ・訪看・PT/OT・介護事業所と連携",
        "",
        "■ 連絡先",
        "  【電話番号】【FAX】【担当者名】を記載",
    ])

    # ===== Closing =====
    add_quote_slide(prs,
        "サルコペニアは、一人の利用者の問題ではありません。\n地域全体のMuscle Healthを守る、私たちの共通課題です。\n気になる方がいらっしゃいましたら、ぜひ当院へお声がけください。",
    )

    add_bullet_slide(prs, "Q&A", [
        "Q. 診断にCTは必要ですか？",
        "A. BIA（生体インピーダンス）やDXAで可能。当院で訪問BIA測定できます。",
        "",
        "Q. 紹介に追加費用はかかりますか？",
        "A. 診療報酬・介護保険の範囲内です。",
        "",
        "Q. 家族が「食べすぎ」に反対する場合は？",
        "A. 75歳以上では可逆性のデータを共有。管理栄養士が家族説明も行います。",
        "",
        "Q. どのくらいで効果が出ますか？",
        "A. 3ヶ月の介入で握力・歩行速度の改善が報告されています。",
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
