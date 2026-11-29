# E-mail Campaign Targeting: who should get which e-mail? (Excel + Python)

A retailer e-mailed 64,000 customers: a third got a **Men's** e-mail, a third a **Women's** e-mail, and a third
nothing (chosen at random). Both e-mails worked on average. This project answers the marketing questions that come next:
**which customers respond, which e-mail each segment should get, and is a targeted send worth more than one e-mail
to everyone?** Built as an **Excel workbook** (formulas, PivotTables, slicers, charts) and a **Python notebook**,
plus a 1-page recommendation memo. **Real data, nothing simulated.**

![Revenue uplift by segment](outputs/charts/03_revenue_uplift_by_segment.png)

## Business questions
1. How do visit rate, conversion and revenue differ by segment: recency, past spend, channel, new vs existing, area, and past purchase category?
2. **Uplift:** in which segments does each e-mail *cause* extra revenue (e-mailed group minus no-e-mail group)?
3. **Targeting:** sending the best e-mail to each segment vs one e-mail to everyone. How much incremental revenue does each strategy earn, and does the answer hold on customers the rule was not built from?
4. What should the next campaign do (targeting playbook)?

## Data
[Kevin Hillstrom's MineThatData E-Mail Analytics Challenge](https://blog.minethatdata.com/2008/03/minethatdata-e-mail-analytics-and-data.html) (2008):

- 64,000 US customers who bought in the past 12 months
- randomly split into Mens E-Mail (21,307), Womens E-Mail (21,387) and No E-Mail (21,306)
- visits, purchases and spend tracked for 2 weeks after the send

The file is in [data/hillstrom.csv](data/hillstrom.csv) (4 MB, from the [original link](http://www.minethatdata.com/Kevin_Hillstrom_MineThatData_E-MailAnalytics_DataMiningChallenge_2008.03.20.csv)).
The data has no opens, clicks, costs or margins.

## Method
1. **Clean and check** ([notebook](notebooks/email_campaign_targeting.ipynb), section 1):
   - fixed a typo in the raw file ("Surburban")
   - built segment labels: recency bands, spend bands, past category, new/existing
   - a **sample-ratio-mismatch** check (χ² p = 0.90) and covariate balance confirm the random split worked
2. **Campaign KPIs** per arm: visit rate (the click-through proxy), conversion rate, visit-to-buy rate, AOV, revenue per customer and per 1,000 e-mails, incremental revenue, z-test and 95% CI.
3. **Segment response**: the same KPIs for 22 segments across 6 attributes, by e-mail.
4. **Uplift by segment**:
   - revenue uplift with 95% CIs (Welch) for 44 segment × e-mail combinations
   - a **Benjamini-Hochberg** correction, because running 44 tests produces some false positives by chance
   - a test of whether two segments' uplifts really differ
5. **Targeting**:
   - 6 targeting cells = past category × new/existing
   - strategies compared: Men's to all, Women's to all, 50/50 (as tested), best e-mail per cell, and best e-mail with a break-even cut-off
   - **honest evaluation:** choose the e-mail per cell on a random half of customers, measure revenue on the other half, repeat **500 times**
6. **Budget view and estimate**: break-even uplift (cost per e-mail ÷ margin), a gain curve, and an incremental-revenue estimate for a 100,000-customer send.
7. **Excel workbook** ([excel/email_campaign_targeting.xlsx](excel/email_campaign_targeting.xlsx)) rebuilds the analysis with formulas (see below). It was checked cell by cell against the notebook: 0 formula errors, and KPIs and all 44 CIs match exactly.

## Key findings
| | No e-mail | Men's e-mail | Women's e-mail |
|---|---|---|---|
| Visit rate | 10.62% | 18.28% | 15.14% |
| Conversion rate | 0.57% | 1.25% | 0.88% |
| Revenue per customer | $0.65 | $1.42 | $1.08 |
| Incremental revenue per customer (95% CI) | – | **$0.77** ($0.49–$1.05) | $0.42 ($0.17–$0.68) |
| Incremental revenue per 1,000 e-mails | – | **$770** | $424 |

- **The Men's e-mail lifts revenue in almost every segment.** 25 of 44 segment revenue tests stay significant after Benjamini-Hochberg. The biggest uplifts:
  - customers who bought **both** men's and women's items: **+$1.82** per customer
  - multichannel buyers: **+$1.21**
  - **new** customers: **+$0.96** (existing customers: +$0.58)
- **The Women's e-mail barely moves men's-only buyers.** Its visit uplift is +1.1 points for them vs +7.4 points for women's-only buyers (gap p < 0.001). The *revenue* gap is not significant (p = 0.19).
- **A targeted "best e-mail per cell" send does not beat Men's-to-all.** On held-out customers:

| Strategy | Incremental revenue per 1,000 customers (held-out, mean of 500 splits) | 95% range |
|---|---|---|
| **Men's e-mail to all** | **$770** | $485–$1,039 |
| Best e-mail per cell (targeted) | $669 | $345–$926 |
| Random 50/50 (as tested) | $597 | $387–$811 |
| Women's e-mail to all | $423 | $188–$694 |

  On the full data the targeted rule looked better ($827). Out of sample, it lost about **$102 per 1,000** customers and won in only **27%** of splits. Its apparent gain was noise from small cells. This is the overfitting trap a train/test split catches.
- **One stable exception: new women's-only buyers** (22% of the list). The Women's e-mail beats the Men's ($0.84 vs $0.57 per customer) and was picked in **86%** of splits, which makes this group the candidate for the next test.
- **Existing men's-only buyers barely respond** (+$0.17 per customer, CI −$0.46 to +$0.80). They already spend the most with no e-mail ($1.12), so most of their purchases would happen anyway.
- **Budget view:** sending the Men's e-mail only to cells whose uplift beats $0.25 per e-mail reaches **83%** of the list and keeps **86%** of the incremental revenue. Skipping cells pays only when the all-in cost per e-mail is high.
- **Estimate (method: measured uplift × send size):** about **$77,000** incremental revenue in 2 weeks per 100,000 customers sent the Men's e-mail (95% CI $48,500–$105,500).

![Strategy comparison](outputs/charts/04_strategy_comparison.png)
![Conversion by segment](outputs/charts/02_conversion_by_segment.png)

## Recommendations
1. Make the **Men's e-mail the default** for the whole list.
2. **Don't switch to a fully targeted plan** on this evidence.
3. **A/B test Women's vs Men's e-mail for new women's-only buyers**, the one stable exception.
4. Keep a **~10% no-e-mail holdout** in every send so incremental revenue stays measurable.
5. For existing men's-only buyers, **test lower send frequency** against a holdout before removing them.

Full write-up: [memo/campaign_recommendation_memo.pdf](memo/campaign_recommendation_memo.pdf) (1 page).

## The Excel workbook
| Sheet | What it shows | Excel skills |
|---|---|---|
| Campaign KPIs | KPIs, z-test, p-value, 95% CI per e-mail, 2 charts | COUNTIFS, SUMIFS, NORMSDIST, NORMSINV, named ranges |
| Segment Response | 22 segments × 3 arms: customers, CVR, revenue per customer, uplift | COUNTIFS/SUMIFS grids, colour scales, clustered charts |
| Segment Uplift | revenue uplift with 95% CI for 56 rows (22 segments + 6 targeting cells, × 2 e-mails) | variance from sums of squares, conditional formatting, filters |
| Targeting | best e-mail per cell, break-even rule, strategy comparison, cost sensitivity grid | IF/MAX logic, SUMPRODUCT, SUMIF, **input cells** (cost per e-mail, margin, send size) |
| Playbook | action per cell with evidence | cross-sheet links |
| Pivots | 4 **PivotTables**, 3 **slicers**, a PivotChart | PivotTables (average, sum, count), slicers |
| Data | 64,000 rows as an Excel Table; label columns are formulas | IF, nested IF, **VLOOKUP** (approximate match), Table |

The blue cells are typed-in values: inputs, or out-of-sample results copied from the notebook (each one has a comment).
The cost per e-mail ($0.05) and margin (40%) are **illustrative assumptions** that you can change. They are not from the data.

## Limitations
- The data is from 2008 and covers one US retailer and one 2-week window. Only **578 customers bought anything**, so segment-level revenue is noisy.
- Revenue is not profit: the data has no margins or costs. ROAS and CAC can't be computed, so the workbook uses a break-even input instead.
- The segments were explored after the fact, not pre-registered. Treat segment findings as hypotheses to confirm in the next test.
- The "visit" metric is a stand-in for clicks. The data has no open or click data.

## How to run (Windows / PowerShell)
```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -r requirements.txt
.venv\Scripts\python src\run_notebook.py      # step 1: analysis notebook -> outputs\ (CSVs, results.json, charts), ~1 min
.venv\Scripts\python src\build_workbook.py    # step 2: Excel workbook with formulas and charts (~1 min)
.venv\Scripts\python src\finish_in_excel.py   # step 3: needs Microsoft Excel: adds PivotTables + slicers, calculates, saves
.venv\Scripts\python src\md_to_pdf.py memo\campaign_recommendation_memo.md   # memo PDF (uses Microsoft Edge)
```
Or open `notebooks/email_campaign_targeting.ipynb` in VS Code / Jupyter and click Run All.

## Project structure
```
data/hillstrom.csv                 raw data (64,000 rows)
notebooks/                         the analysis notebook (with outputs)
excel/                             the Excel workbook
memo/                              1-page campaign recommendation (Markdown + PDF)
outputs/                           result tables (CSV/JSON), cleaned data for Power BI, charts/
src/                               run_notebook, build_workbook, finish_in_excel, md_to_pdf
STUDY_GUIDE.md                     concepts, interview Q&A, 2-minute pitch
```

## Resume bullets (from the real results above)
- Analyzed a real randomized e-mail campaign (**64,000 customers, 3 arms**) in **Python (pandas, SciPy)** and **Excel**. Measured visit rate, conversion and revenue uplift with 95% CIs for 22 customer segments. The Men's e-mail added **$0.77 per customer (~$770 per 1,000 e-mails)**, and 25 of 44 segment tests held up after a Benjamini-Hochberg correction.
- Tested a targeted "best e-mail per segment" strategy against sending one e-mail to everyone using **500 train/test re-splits**. The targeted plan looked best in-sample but earned **$102 less per 1,000 customers** out of sample, so I recommended one default e-mail plus a single follow-up A/B test for the one stable segment (new women's-only buyers, 22% of the list).
- Built an **Excel campaign model** (COUNTIFS/SUMIFS/SUMPRODUCT, VLOOKUP, **PivotTables with slicers**, break-even and cost-sensitivity inputs) that matches the Python results exactly across 385k formulas, and wrote a 1-page recommendation memo estimating **~$77k incremental revenue per 100k customers** e-mailed.

*Built November 2026 by Pranav Narula.*
