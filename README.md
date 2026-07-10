# サルコペニア講演会 スライド資料

在宅医療クリニック主催のサルコペニア講演会用資料一式です。

## ファイル構成

```
slides/
  sarcopenia_lecture_2025.pptx   # 講演スライド（20枚・30分想定・スピーカーノート付き）

docs/
  research/
    sarcopenia_lecture_research.md  # 調査資料・データ・参考文献
  story/
    referral_story.md               # 患者紹介ストーリー（5幕構成）
  speaker_notes/
    speaker_notes.md                # 発表者用スピーカーノート（全20枚）
  handouts/
    README.md                       # 配布物一覧・印刷ガイド
    lecture_summary.md              # 配布用講演要点
    referral_checklist.md           # 配布用紹介トリガーチェックリスト
    awgs2025_diagnosis_flow.md      # 配布用AWGS 2025診断フロー
    faq.md                          # 配布用よくある質問

scripts/
  generate_slides.py                # スライド生成スクリプト
```

## スライドのカスタマイズ

`scripts/generate_slides.py` 内の以下のプレースホルダーを当院情報に差し替えてください：

- `【院名】` — クリニック名
- `【電話番号】` / `【FAX番号】` — 連絡先
- `【住所】` — 所在地
- `【担当者名】` — 紹介担当者

差し替え後、再生成：

```bash
python3 scripts/generate_slides.py
```

## 講演構成（30分・20枚）

| Part | 内容 | 時間 |
|------|------|------|
| 1 | フレイル・サルコペニア — AWGS 2025/2026改定 | 5分 |
| 2 | 在宅利用者のリスク・現場のサイン | 5分 |
| 3 | スクリーニング・AWGS 2025診断 | 6分 |
| 4 | ポリファーマシー・3要素介入・2026栄養剤ルール | 7分 |
| 5 | 在宅医療介入・ケース・紹介 | 7分 |

参考資料：`uploads/サルコペニア・フレイル 最新アップデート 2026 (2).pdf` の内容を統合

## 配布用資料

講演会当日に配布する4点セット：

1. **講演要点**（`docs/handouts/lecture_summary.md`）
2. **紹介チェックリスト**（`docs/handouts/referral_checklist.md`）
3. **AWGS 2025診断フロー**（`docs/handouts/awgs2025_diagnosis_flow.md`）
4. **よくある質問**（`docs/handouts/faq.md`）

発表者用の詳細ノートは `docs/speaker_notes/speaker_notes.md` および PPTX内のスピーカーノートを参照。

## 主要データ出典

- AWGS 2025 (Chen LK et al. *Nature Aging* 2025)
- サルコペニア・フレイル栄養管理ガイドライン2025
- ROAD study (Yamada M et al. *JAMDA* 2024)
- 東京都健康長寿医療センター追跡研究 (2021)
- KCLスクリーニング研究 (Onishi H et al. *J Med Invest* 2025)
