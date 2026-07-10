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

# Speaker notes per slide (presentation version; slide text stays minimal)
SPEAKER_NOTES = [
    # Slide 1: Title
    "【0:00-1:00】テーマ提示。「Muscle Health」「見えない原因」に触れる。\n"
    "聴衆への問い：食事量減・転倒増の利用者はいないか？",
    # Slide 2: Agenda
    "【1:00-2:00】5パート・30分の全体像。後半はケースと紹介があることを強調。",
    # Slide 3: Frailty vs Sarcopenia
    "【2:00-4:00】フレイル＝可逆性あり。サルコペニア＝筋肉・転倒の直接原因。\n"
    "両方の視点が必要と強調。",
    # Slide 4: AWGS table
    "【4:00-6:00】4変更点を順に。50代拡大、診断簡素化、身体機能→アウトカム、BMI補正。\n"
    "「歩けるうちに動ける」の根拠。",
    # Slide 5: AWGS simplified
    "【6:00-8:00】確定診断は握力＋筋量。指輪っかテストを実演すると効果的。\n"
    "身体機能はアウトカムであることを再確認。",
    # Slide 6: Risk data
    "【8:00-10:00】要介護で半数以上。リスク数値の後に必ず「改善の余地」を添える。",
    # Slide 7: Signs
    "【10:00-12:00】4カテゴリ。聴衆への問い：「肉が重い」と言われた利用者は？\n"
    "サービス追加だけでは届かない→在宅医療連携。",
    # Slide 8: Screening
    "【12:00-14:00】KCLは追加コストなし。訪看は握力・体重を毎回記録している点に接続。",
    # Slide 9: Diagnosis flow
    "【14:00-16:00】4ステップと職種分担。握力低下だけでは確定ではないと明言。\n"
    "50-64歳カットオフ（男34/女20）を口頭補足。",
    # Slide 10: Geriatric triangle
    "【16:00-17:30】多疾患・多剤・フレイルの悪循環。サルコペニアはここで加速。",
    # Slide 11: Polypharmacy
    "【17:30-19:00】「食欲不振・ふらつき→まず薬剤を疑う」を覚えて帰ってもらう。\n"
    "減薬判断は医師、連携のきっかけを作るのが訪看・ケアマネの役割。",
    # Slide 12: 3 elements
    "【19:00-20:30】3要素で46%低減。「ちょい足し」は現場で実践しやすいメッセージ。",
    # Slide 13: Intervention
    "【20:30-22:00】Grade Aはタンパク質＋運動。管理栄養士不在を明言し信頼構築。\n"
    "地域栄養専門職との連携を説明。",
    # Slide 14: 2026 nutrition rules
    "【22:00-23:30】2026年6月ルール厳格化。食事・口腔ケア・調理工夫へのシフト。",
    # Slide 15: CGA
    "【23:30-24:30】当院がカンファのハブ。多職種連携の全体像。",
    # Slide 16: Case study
    "【24:30-26:30】Aさんのストーリー。サービス追加だけでは届かない。\n"
    "※モデルケースであることを明言。",
    # Slide 17: Referral checklist
    "【26:30-27:30】2項目以上で紹介推奨。配布チェックリストを手渡し。",
    # Slide 18: Referral flow
    "【27:30-28:30】紹介の流れと連絡先。FAX・電話どちらでも可。",
    # Slide 19: Summary
    "【28:30-29:30】5つのアクションを順に。最後に「ご紹介ください」。",
    # Slide 20: Thank you
    "【29:30-】感謝と質疑へ。連絡先再提示。\n"
    "想定Q：CT不要/BIA可、紹介費用、家族反対時は可逆性データ共有。",
]


def add_speaker_notes(prs):
    """Attach speaker notes to each slide."""
    for i, slide in enumerate(prs.slides):
        if i < len(SPEAKER_NOTES):
            notes_slide = slide.notes_slide
            text_frame = notes_slide.notes_text_frame
            text_frame.text = SPEAKER_NOTES[i]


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

    txBox = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.4), Inches(1.0))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = "マルチモビディティ時代の"
    p.font.size = Pt(22)
    p.font.color.rgb = SECONDARY
    p.alignment = PP_ALIGN.CENTER

    txBox2 = slide.shapes.add_textbox(Inches(0.8), Inches(2.2), Inches(8.4), Inches(1.8))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = "フレイル・サルコペニア\n2026 最新アップデート"
    p2.font.size = Pt(40)
    p2.font.bold = True
    p2.font.color.rgb = WHITE
    p2.alignment = PP_ALIGN.CENTER

    txBox3 = slide.shapes.add_textbox(Inches(0.8), Inches(4.3), Inches(8.4), Inches(1.2))
    tf3 = txBox3.text_frame
    p3 = tf3.paragraphs[0]
    p3.text = "〜 在宅医療で Muscle Health を守る 〜"
    p3.font.size = Pt(20)
    p3.font.color.rgb = SECONDARY
    p3.alignment = PP_ALIGN.CENTER

    txBox4 = slide.shapes.add_textbox(Inches(0.8), Inches(5.6), Inches(8.4), Inches(1.2))
    tf4 = txBox4.text_frame
    p4 = tf4.paragraphs[0]
    p4.text = "【院名】在宅医療クリニック\n対象：ケアマネジャー・訪問看護師・病院連携室スタッフ"
    p4.font.size = Pt(16)
    p4.font.color.rgb = WHITE
    p4.alignment = PP_ALIGN.CENTER

    # ===== SLIDE 2: Agenda =====
    add_bullet_slide(prs, "本日の内容（30分）", [
        "1. フレイルとサルコペニア — 2025/2026年基準改定（5分）",
        "2. 在宅利用者のリスクと現場のサイン（5分）",
        "3. 見つける・診断する — AWGS 2025（6分）",
        "4. 多疾患時代の実践 — ポリファーマシー・栄養・社会参加（7分）",
        "5. 在宅医療での介入・ケーススタディ・ご紹介（7分）",
    ], subtitle="【院名】在宅医療クリニック")

    # ===== SLIDE 3: Frailty vs Sarcopenia =====
    add_bullet_slide(prs, "2つの概念のおさらい", [
        "■ フレイル（虚弱）",
        "  身体的・認知的・社会的な活力が低下した状態",
        "  要介護・寝たきりリスクが高い — しかし適切な介入で「可逆性」がある",
        "",
        "■ サルコペニア",
        "  筋肉量・筋力の低下 → 転倒・骨折の直接原因",
        "  フレイルの中核的要素。両者が連鎖して要介護度を押し上げる",
        "",
        "→ 在宅現場では「どちらか一方」ではなく、両方の視点が必要",
    ])

    # ===== SLIDE 4: AWGS table =====
    add_table_slide(prs, "AWGS 2019 → 2025 診断基準の変遷",
        ["項目", "AWGS 2019", "AWGS 2025"],
        [
            ["対象年齢", "65歳以上", "50〜64歳まで拡大"],
            ["確定診断", "筋量＋(筋力 or 身体機能)", "筋量＋筋力の2点のみ"],
            ["身体機能", "診断の必須項目", "アウトカム指標へ"],
            ["筋肉量評価", "身長²補正", "BMI補正も追加"],
        ],
        subtitle="50代からの Muscle Health 介入が2026年以降の新常識"
    )

    # ===== SLIDE 5: AWGS 2025 simplified =====
    add_bullet_slide(prs, "AWGS 2025：診断の簡素化と早期発見", [
        "■ 確定診断：「低筋力（握力）」＋「低筋量（BIA等）」",
        "  → 歩行速度に関わらず確定。現場の判断スピードが向上",
        "",
        "■ 指輪っかテストが正式なスクリーニングに",
        "  訪問時のふくらはぎ周囲長（男<34cm / 女<33cm）がより重要に",
        "",
        "■ 身体機能（歩行速度等）は介入効果の「アウトカム」",
        "  → 歩けるうちに、握力低下の段階で介入できる",
    ])

    # ===== SLIDE 6: Risk data =====
    add_table_slide(prs, "在宅利用者のリスク — データ",
        ["", "数値", "出典・注"],
        [
            ["地域在住高齢者の有病率", "8.1%", "ROAD study 2024"],
            ["要介護・通所利用者", "51.6〜60.2%", "AWGS2019基準"],
            ["要介護化リスク", "男1.6倍 / 女1.7倍", "vs 非サルコペニア"],
            ["死亡リスク", "男2.0倍 / 女2.3倍", "5.8年追跡研究"],
        ],
        subtitle="リスクは高い — だが早期介入で改善の余地がある"
    )

    # ===== SLIDE 7: Signs =====
    add_bullet_slide(prs, "現場で気づくサイン → 早期紹介のチャンス", [
        "■ 栄養：「肉が重い」、6ヶ月で体重5%以上（目安3kg）減少",
        "■ 機能：歩行速度低下、椅子立ち困難、年2回以上の転倒",
        "■ 心理・社会：意欲低下、孤立、閉じこもり",
        "■ その他：握力低下、介護度上昇の原因不明",
        "",
        "→ サービス追加だけでは届かない。在宅医療への連携が必要",
    ])

    # ===== SLIDE 8: Screening =====
    add_bullet_slide(prs, "スクリーニング — 日常業務でできること", [
        "■ KCL（基本チェックリスト）",
        "  特定5項目＋年齢 AUC 0.922（AWGS2019基準・地域在住者）",
        "  注目：低栄養・運動器・日常生活関連動作",
        "",
        "■ SARC-F（AWGS2025推奨）合計≥4点 → 疑い",
        "■ 指輪っかテスト（AWGS2025正式採用）",
        "■ 握力：65歳以上 男<28kg / 女<18kg（訪看で測定可）",
    ])

    # ===== SLIDE 9: Diagnosis flow + cutoffs =====
    add_bullet_slide(prs, "AWGS 2025 診断フロー", [
        "① スクリーニング（KCL / SARC-F / 指輪っか / 危険因子）",
        "② 握力測定 → 低下で「可能性あり（低筋力）」※確定診断ではない",
        "   65歳以上：男<28kg / 女<18kg ｜ 50-64歳：男<34kg / 女<20kg",
        "③ 筋肉量（BIA or DXA）→ 低筋力＋低筋肉量で「サルコペニア」確定",
        "④ 身体機能（歩行速度等）→ 介入効果のアウトカム",
        "",
        "地域（ケアマネ・訪看）：①② ／ 在宅医療クリニック：③④＋介入",
    ])

    # ===== SLIDE 10: Geriatric triangle =====
    add_bullet_slide(prs, "老年医学の三角形 — 悪循環を断つ", [
        "この3要素が双方向に影響し合う「負のループ」を多職種で監視",
        "",
        "■ マルチモビディティ（多疾患併存）",
        "  併存疾患の増悪が処方を複雑化",
        "■ ポリファーマシー（多剤内服）",
        "  転倒・食欲低下・活動性低下の引き金",
        "■ フレイル",
        "  脆弱性がさらに疾患管理を困難にする",
        "",
        "→ サルコペニアはこの三角形の中で加速する",
    ])

    # ===== SLIDE 11: Polypharmacy =====
    add_bullet_slide(prs, "ポリファーマシー管理 — 現場でできること", [
        "「食欲不振」「ふらつき」を見たら、まず薬剤を疑う",
        "",
        "■ 情報の一元化：お薬手帳の確認、OTC・サプリの把握",
        "■ 優先順位：QOLを下げる薬剤（傾眠・食欲低下）を特定",
        "■ 段階的介入：一度に減らさず、離脱症状をモニタリング",
        "■ 在宅医への相談：減薬・処方見直しは医師と連携",
    ], subtitle="訪問看護・ケアマネの役割")

    # ===== SLIDE 12: 3 elements =====
    add_bullet_slide(prs, "運動・栄養・社会参加 — 3つそろうと効果大", [
        "■ 東京都健康長寿医療センター研究（65-84歳、3.6年追跡）",
        "  3要素すべて実践 → 要介護化リスク 46%低減",
        "  2要素実践 → 35%低減",
        "",
        "■ フレイル予防の「ちょい足し」",
        "  既存のサロン・趣味活動に5〜10分の運動・栄養チェックを追加",
        "",
        "■ 在宅医療＋地域資源の接続が鍵",
    ])

    # ===== SLIDE 13: Intervention =====
    add_bullet_slide(prs, "介入 — 2025栄養ガイドライン【Grade A】", [
        "■ タンパク質＋運動療法の併用（どちらか一方では不十分）",
        "  1食25g または 1.2 g/kg/日、朝昼晩バランス良く",
        "",
        "■ 75歳以上でも「可逆的な可能性が高い」（ガイドライン2025）",
        "  ※すべての症例で改善が保証されるわけではない",
        "",
        "■ 在宅医療クリニックの役割",
        "  医師（診断・BIA・食事方針の設定）＋訪看（運動・食事量の見守り）",
        "  ※当院に管理栄養士は在籍していません",
        "  必要に応じて地域の栄養ケア・ステーション等と連携",
    ])

    # ===== SLIDE 14: 2026 nutrition rules =====
    add_bullet_slide(prs, "重要：2026年6月 栄養剤処方ルールの厳格化", [
        "■ 「とりあえずエンシュア・ラコール」の時代が終了",
        "  入院外への経口処方は原則算定不可",
        "  例外時もレセプトに医学的根拠の記載が必須",
        "",
        "■ 加齢による食欲低下のみでは保険適用困難",
        "  手術後・経管栄養・医師が認める重篤な病状が必要",
        "",
        "■ 現場の対応シフト",
        "  医薬品依存から、食事内容の見直し・口腔ケア・調理工夫へ",
        "  → 医師の食事方針＋訪看・訪問介護・地域資源の連携が重要に",
    ])

    # ===== SLIDE 15: CGA + home care =====
    add_table_slide(prs, "CGA（高齢者総合機能評価）と在宅医療の役割",
        ["評価領域", "着眼点", "担当"],
        [
            ["ADL/IADL", "移動・家事・自立度", "ケアマネ"],
            ["認知・心理", "意欲低下・認知変動", "訪看・医師"],
            ["栄養・嚥下", "体重減・むせ・食事量", "医師・訪看"],
            ["社会環境", "孤立・支援者・経済", "地域包括"],
        ],
        subtitle="当院が多職種カンファのハブとなり、必要時は地域資源と連携"
    )

    # ===== SLIDE 16: Case study =====
    add_bullet_slide(prs, "ケーススタディ：Aさん（82歳・要支援1・独居）", [
        "■ きっかけ：3ヶ月で体重3kg減、「肉が重い」、先月転倒",
        "  ケアプランは介護時間延長のみ → 根本原因に届かず",
        "",
        "■ 紹介後の介入（在宅チーム医療）",
        "  医師：BIA・握力評価、タンパク質摂取の目安（1食25g）を指示",
        "  訪看：椅子立ち等の運動支援、食事量・体重のモニタリング",
        "  ケアマネ：プラン調整 ／ 訪問介護：食事の見守り・調理支援",
        "",
        "■ 3ヶ月後：握力改善、転倒なし、食事量回復、要支援1維持",
        "  ※モデルケース（数値は講演用の例）",
    ], subtitle="こんな方がいませんか？")

    # ===== SLIDE 17: Referral checklist =====
    add_bullet_slide(prs, "こんな方は、ぜひご紹介ください", [
        "□ 6ヶ月で体重3kg以上（5%以上）減少",
        "□ 食事量・食欲の減少",
        "□ 握力低下 / 歩行速度の低下",
        "□ 過去1年に2回以上の転倒",
        "□ KCLで低栄養・運動器項目に複数「はい」",
        "□ 退院後の機能低下 / 介護度上昇の原因不明",
        "□ 食欲低下＋多剤内服（ポリファーマシー）",
        "",
        "※ 2項目以上該当 → 紹介を推奨",
    ])

    # ===== SLIDE 18: Referral flow =====
    add_bullet_slide(prs, "紹介の流れ・当院の体制", [
        "■ 当院で提供できること",
        "  ・訪問診療（医師）／ 握力・BIA（体組成）評価",
        "  ・サルコペニア診断・食事方針・運動処方",
        "  ・訪問看護・ケアマネ・訪問介護との多職種連携",
        "  ※管理栄養士は在籍せず、必要時は地域の栄養専門職と連携",
        "",
        "① 連絡 → ② 訪問診療・初回評価 → ③ カンファ → ④ 3ヶ月後再評価",
        "■ 連絡先：TEL【電話番号】 FAX【FAX番号】 担当【担当者名】",
    ])

    # ===== SLIDE 19: Summary + action plan =====
    add_bullet_slide(prs, "まとめ — 明日からのアクションプラン", [
        "① リスクはデータが示す通り深刻 — しかし早期介入で改善の余地",
        "② 早期発見：指輪っかテスト・KCL・握力をルーティン化",
        "③ ポリファーマシー：食欲低下・ふらつき → 薬剤を疑い医師へ",
        "④ 栄養：医薬品より食事内容の見直し・口腔ケア・地域資源の活用",
        "⑤ 在宅医療へ：評価・介入・再評価を自宅で一貫して実施",
        "",
        "気になる方がいらっしゃいましたら、ぜひ当院へご紹介ください。",
    ])

    # ===== SLIDE 20: Thank you =====
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide, PRIMARY)

    txBox = slide.shapes.add_textbox(Inches(1), Inches(2.2), Inches(8), Inches(1.5))
    tf = txBox.text_frame
    p = tf.paragraphs[0]
    p.text = "ご清聴ありがとうございました"
    p.font.size = Pt(36)
    p.font.bold = True
    p.font.color.rgb = WHITE
    p.alignment = PP_ALIGN.CENTER

    txBox2 = slide.shapes.add_textbox(Inches(1), Inches(3.8), Inches(8), Inches(1.0))
    tf2 = txBox2.text_frame
    p2 = tf2.paragraphs[0]
    p2.text = "質疑応答・意見交換"
    p2.font.size = Pt(20)
    p2.font.color.rgb = SECONDARY
    p2.alignment = PP_ALIGN.CENTER

    txBox3 = slide.shapes.add_textbox(Inches(1), Inches(5.0), Inches(8), Inches(1.5))
    tf3 = txBox3.text_frame
    p3 = tf3.paragraphs[0]
    p3.text = "【院名】在宅医療クリニック\nTEL: 【電話番号】  FAX: 【FAX番号】\n【住所】"
    p3.font.size = Pt(18)
    p3.font.color.rgb = SECONDARY
    p3.alignment = PP_ALIGN.CENTER

    add_speaker_notes(prs)
    return prs


if __name__ == "__main__":
    prs = create_presentation()
    output_path = "/workspace/slides/sarcopenia_lecture_2025.pptx"
    import os
    os.makedirs(os.path.dirname(output_path), exist_ok=True)
    prs.save(output_path)
    print(f"Generated {len(prs.slides)} slides -> {output_path}")
