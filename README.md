# サルコペニア講演会 スライド資料

在宅医療クリニック主催のサルコペニア講演会用資料一式です。

## ファイル構成

```
slides/
  sarcopenia_lecture_2025.pptx   # 講演スライド（35枚）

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

## 講演構成（約50分）

| Part | 内容 | 時間 |
|------|------|------|
| 1 | なぜ今サルコペニアか（2025基準改定） | 10分 |
| 2 | 在宅高齢者の現状とデータ | 10分 |
| 3 | 現場で見つける（スクリーニング） | 10分 |
| 4 | AWGS 2025診断基準 | 5分 |
| 5 | 介入エビデンス（2025栄養GL） | 10分 |
| 6 | ケーススタディ | 5分 |
| 7 | 紹介のお願い・Q&A | 10分 |

## 主要データ出典

- AWGS 2025 (Chen LK et al. *Nature Aging* 2025)
- サルコペニア・フレイル栄養管理ガイドライン2025
- ROAD study (Yamada M et al. *JAMDA* 2024)
- 東京都健康長寿医療センター追跡研究 (2021)
- KCLスクリーニング研究 (Onishi H et al. *J Med Invest* 2025)
