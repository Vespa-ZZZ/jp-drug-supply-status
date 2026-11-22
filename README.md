# Japan Drug Supply Status — Shortages by YJ Code (MHLW)

Track **limited shipments (限定出荷), supply suspensions (供給停止) and recoveries** of prescription drugs in Japan.
The Actor reads the official supply-status list that the Ministry of Health, Labour and Welfare (MHLW) publishes and
updates regularly (about 16,000 products), normalises the Japanese status labels and returns one clean row per product.

Typical users: pharmacy chains, hospitals, wholesalers, pharma supply-chain and market-access teams, and AI agents that
need to answer "is this drug available?" for Japan.

## What you can do

- **Look up your formulary** by YJ code (個別医薬品コード) — up to 2,000 codes per run. Medical gases are listed by MHLW
  with codes of the form `X00110`; these are accepted too.
- **Search by ingredient or product name** (アセトアミノフェン, アモキシシリン …; full-/half-width insensitive).
- **List current shortages**: filter by shipment status (normal / limited / suspended) and drug category (internal / external / injection).
- **Monitor changes**: with `onlyNew`, each run returns only products that are new or whose status, reason, outlook or dates changed since the previous run — including products going **back to normal shipment**. Schedule it daily or weekly and connect it to e-mail, Slack or your own system.
- Keep only rows MHLW marked as updated in its latest release (`onlyUpdatedInLatest`).

## Input examples

Formulary check:

```json
{ "yjCodes": ["4419002B1033", "631301AS1024"] }
```

All injectables currently in limited shipment or suspended:

```json
{ "drugCategories": ["injection"], "shipmentStatuses": ["limited", "suspended"], "maxItems": 5000 }
```

Weekly change monitor for an ingredient list:

```json
{ "keywords": ["アセトアミノフェン", "カルボシステイン"], "onlyNew": true, "stateKey": "analgesics" }
```

In monitoring mode, `shipmentStatuses` applies to products seen for the first time; later changes of any watched product
(for example a limited product returning to normal) are always reported. The first run reports all matching products as
`new` and records the rest as a baseline.

## Output example

```json
{
  "yjCode": "4419002B1033",
  "productNameJa": "ポララミン散１％",
  "ingredientNameJa": "ｄ－クロルフェニラミンマレイン酸塩",
  "strengthJa": "１％１ｇ",
  "drugCategoryJa": "1：内用薬",
  "therapeuticClassJa": "抗ヒスタミン剤",
  "manufacturerJa": "高田製薬",
  "productTypeJa": "5：その他医薬品",
  "isBasicDrug": false,
  "stableSupplyCategory": null,
  "nhiListed": true,
  "nhiListedDate": "1976-09-01",
  "shipmentStatus": "limited",
  "limitedReason": "own_circumstances",
  "shipmentStatusJa": "②限定出荷（自社の事情）",
  "shipmentStatusUpdatedDate": "2026-08-26",
  "reason": "other",
  "reasonJa": "８．その他の理由",
  "resolutionOutlook": "undecided",
  "resolutionOutlookJa": "ウ. 未定",
  "resolutionNoteJa": null,
  "shipmentVolume": "decreased",
  "shipmentVolumeJa": "B．出荷量減少",
  "volumeImprovementTimingJa": null,
  "volumeImprovementAmount": null,
  "otherInfoUpdatedDate": "2026-08-26",
  "updatedInLatestRelease": false,
  "publicationDate": "2026-11-20",
  "sourceFileUrl": "https://www.mhlw.go.jp/content/10800000/261120iyakuhinkyoukyu.xlsx",
  "source": "Ministry of Health, Labour and Welfare (MHLW), Japan — 医療用医薬品供給状況 …"
}
```

Monitoring rows also carry `changeType` (`new` / `changed`), `previousShipmentStatusJa` and `previousShipmentVolumeJa`.
A product counts as changed when any of these differ from the previous run: product name, manufacturer, stable-supply
category, NHI listing and date, shipment status and its update date, reason, outlook and outlook note, shipment volume,
volume improvement timing and amount, and the date of other updates.

Normalised values:

| Field | Values |
|---|---|
| `shipmentStatus` | `normal`, `limited`, `suspended` (if MHLW introduces a new label the run fails with a clear message instead of guessing) |
| `limitedReason` | `own_circumstances`, `other_products_impact`, `other` |
| `reason` | `demand_increase`, `raw_materials`, `manufacturing_problem`, `quality_problem`, `regulatory_action`, `nhi_delisting`, `other` |
| `resolutionOutlook` | `expected`, `not_expected`, `undecided` |
| `shipmentVolume` | `increased`, `normal`, `decreased`, `stopped`, `delisting_planned` |

Missing values are `null`. Dates are `YYYY-MM-DD`. The run summary (key-value store record `RUN_SUMMARY`) shows the file date,
the number of products, YJ codes that were not found, and whether the run stopped at `maxItems` or a spending limit.

## Data source and terms

- Source: 厚生労働省ウェブサイト「医療用医薬品供給状況」
  (https://www.mhlw.go.jp/stf/seisakunitsuite/bunya/kenkou_iryou/iryou/kouhatu-iyaku/04_00003.html).
- The content is reused under the MHLW terms of use (Public Data License 1.0 / PDL1.0). **This Actor processes the data**
  (column mapping, normalised codes, date conversion, removal of any e-mail addresses or phone numbers from free-text notes);
  the processed output is not published by MHLW.
- The list reflects what manufacturers report to MHLW and may lag actual availability at wholesalers or pharmacies.
  It is not medical advice. Check with the manufacturer or your wholesaler before making clinical or purchasing decisions.
- This Actor is not affiliated with or endorsed by MHLW.
- One run downloads the official page and one workbook (about 1.5 MB), with a pause between requests.

## 日本語の概要

厚生労働省が公表する「医療用医薬品供給状況」の一覧（約1.6万品目）から、限定出荷・供給停止・通常出荷への復帰を
YJコード・成分名・出荷区分で取得します。監視モード（`onlyNew`）では、前回実行から区分や見込み、更新日が変わった品目だけを
出力します。出典: 厚生労働省ウェブサイト（PDL1.0）。本 Actor で列の整形・区分の正規化・日付変換などの加工を行っています。
