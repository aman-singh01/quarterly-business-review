# Why did Jim Beam lose sales in a flat market?

A quarterly business review on 12.5 million public invoice lines from Iowa, in SQL, Excel, PowerPoint, Word and Tableau.

**The answer.** Stores bought $6.31M of Jim Beam Brands products from July to September 2026, $607,000 (8.8%) less than a year earlier. The market fell only 0.7%.

1. **Price did not cause it.** 91% of core sales were at last year's price, and rivals' bourbon prices hardly moved either.
2. **48% of the fall is limited releases** such as Booker's, barrel picks and gift packs. They arrive in bursts.
3. **The lasting problem is Hy-Vee.** It bought 1.5% more overall but 10.4% less Jim Beam. In October and November the fall there was 11.6%, while sales elsewhere were flat.
4. **It is more than luck.** For four quarters in a row, Jim Beam's core share at Hy-Vee has trailed the rest of the state by more than in any earlier quarter tested.
5. **What comes next.** If nothing changes, core sales in Q1 2027 will be about $5.26M, 9% below last year.

**What I would do:** try a win-back plan in half of the Hy-Vee stores, plan limited releases separately, and win back lost listings elsewhere.

| File | What it is for |
|---|---|
| [Excel model](excel/jim-beam-q3-2026-model.xlsx) | Price, volume and mix for each product, rival prices, luck test, forecast, what-if and 13 checks, with live formulas |
| [Slides](deck/jim-beam-q3-2026-review.pptx) | Eight slides for a sales head, with speaker notes |
| [Report](report/jim-beam-q3-2026-report.docx) | Method, tests, definitions, data problems and limits |
| [Live Tableau dashboard](https://public.tableau.com/app/profile/aman.rajpoot/viz/jim-beam-q3-2026/JimBeamQ32026) | Open it in the browser, nothing to install |
| [Tableau workbook](tableau/jim-beam-q3-2026.twbx) | One dashboard with a chain filter and a clickable county map |
| [Tableau build guide](tableau/BUILD_GUIDE.md) | The dashboard: LOD expression, table calculation, parameter and actions |

## The trap that changes the answer

The biggest lost customer was not lost. A store in West Des Moines got a new account number, and the state wrote its address two ways ("SOUTH JORDAN CREEK PARKWAY", then "S JORDAN CREEK PKWY"). Unlinked, it looks like a $126,000 loss. Linked, it is $40,000. I linked 279 such accounts.

## Three questions a sales head would ask

- **Did rivals just cut prices?** No. The state charges every store the same price. On the same bourbons, rivals' prices at Hy-Vee moved -0.3%. Bottles that got cheaper added only $10,000. The gain came from a changed range, such as 1847 Bourbon (new, $102,000).
- **Could it be luck?** I redrew the stores 10,000 times. Over 12 months, core share (limited releases left out) at Hy-Vee fell 0.68 points more than elsewhere, with a 95% range of 0.37 to 1.05. This quarter alone is a close call.
- **How good is the forecast?** On past quarters it missed by 2.7% one quarter ahead and 3.1% two ahead. Assuming no change missed by 5.3% and 5.7%.

## Run it

```bash
pip install -r requirements.txt
python -m pytest -q            # made-up data with known answers, no download
python fetch_data.py           # about 2.6 GB
python run_analysis.py data
python build_excel.py          # then open and save once in Excel, so other tools can read the results
python build_documents.py
```

## Limits

The data shows what stores bought, not why. It has no promotions, shelf prices, shelf space or shopper sales. The forecast assumes the recent trend goes on. The win-back percentages in the what-if sheet are placeholders.

## Data and licence

[Iowa Liquor Sales](https://catalog.data.gov/dataset/iowa-liquor-sales-2026), State of Iowa, [CC BY 4.0](https://creativecommons.org/licenses/by/4.0/), files of 23 December 2026. Code under the MIT licence. Independent practice project, not connected with Jim Beam, Suntory, Hy-Vee or the State of Iowa.
