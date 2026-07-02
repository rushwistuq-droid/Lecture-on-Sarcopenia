# サルコペニア講演会 スライド資料

在宅医療クリニック主催のサルコペニア講演会用資料一式です。

## ファイル構成

```
slides/
  sarcopenia_lecture_2025.pptx   # 講演スライド（20枚・30分想定）

docs/
  research/
    sarcopenia_lecture_research.md  # 調査資料・データ・参考文献
  story/
    referral_story.md               # 患者紹介ストーリー（5幕構成）
  handouts/
    referral_checklist.md           # 配布用紹介トリガーチェックリスト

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

## 主要データ出典

- AWGS 2025 (Chen LK et al. *Nature Aging* 2025)
- サルコペニア・フレイル栄養管理ガイドライン2025
- ROAD study (Yamada M et al. *JAMDA* 2024)
- 東京都健康長寿医療センター追跡研究 (2021)
- KCLスクリーニング研究 (Onishi H et al. *J Med Invest* 2025)
