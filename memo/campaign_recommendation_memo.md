# Campaign recommendation: who should get which e-mail

**To:** CRM / E-mail Marketing lead &nbsp;|&nbsp; **From:** Pranav Narula &nbsp;|&nbsp; **Date:** 29 Nov 2026

**Data:** Hillstrom e-mail test, 64,000 real customers randomly split into Men's e-mail / Women's e-mail / no e-mail, results tracked for 2 weeks (US$).

## Recommendation
1. **Send the Men's e-mail to the whole list as the default.** On customers held out from the analysis, it earned **$770 of incremental revenue per 1,000 customers** (95% range $485–$1,039). That is more than every alternative we tested.
2. **Don't roll out a "best e-mail per segment" plan yet.** On the full data it looks better ($827 per 1,000). Re-tested on held-out customers, it earned **$669 per 1,000, about $102 less** than the Men's e-mail. It beat the Men's e-mail in only **27% of 500 re-tests**. The extra gain on the full data was noise from small segments.
3. **Run one targeted follow-up test.** For **new customers who have only bought women's items** (22% of the list), the Women's e-mail beat the Men's e-mail in 86% of re-tests ($0.84 vs $0.57 extra revenue per customer). Send them the Women's e-mail vs the Men's e-mail, 50/50, before switching.
4. **Keep a no-e-mail holdout (about 10%) in every send.** Without one, incremental revenue cannot be measured.

## Evidence
| | No e-mail | Men's e-mail | Women's e-mail |
|---|---|---|---|
| Visit rate | 10.6% | 18.3% | 15.1% |
| Conversion rate | 0.57% | 1.25% | 0.88% |
| Revenue per customer | $0.65 | $1.42 | $1.08 |
| **Incremental revenue per customer** (95% CI) | — | **$0.77** ($0.49–$1.05) | $0.42 ($0.17–$0.68) |


- **Where the Men's e-mail works best (extra revenue per customer):** buyers of both men's and women's items **+$1.82**, multichannel buyers **+$1.21**, new customers **+$0.96** (existing: +$0.58). 25 of 44 segment revenue tests stay significant after a multiple-testing correction (Benjamini-Hochberg).
- **Where it barely works:** existing customers who only bought men's items (23% of the list) gain **+$0.17** (95% CI −$0.46 to +$0.80). They already spend $1.12 each with no e-mail, so the e-mail mostly reaches people who would buy anyway.
- **The Women's e-mail and men's-only buyers:** the Women's e-mail adds visits for women's-only buyers much more than for men's-only buyers (+7.4 vs +1.1 points, p < 0.001). The revenue difference between the two groups is not significant (p = 0.19).

## What it is worth (estimate)
**Method:** uplift per customer from this test × size of the next send. This assumes the next send's customers and offer look like this test's.

- 100,000 customers, Men's e-mail: about **$77,000 incremental revenue in 2 weeks** (95% CI $48,500–$105,500).
- **Cutting sends to save cost:** e-mailing only the segments whose uplift beats $0.25 per e-mail (on held-out data) reaches 83% of the list and keeps 86% of the incremental revenue. This pays only if the all-in cost per e-mail (platform plus unsubscribe risk) is high. The Excel model lets you enter your own cost and margin.

## Caveats
2008 US retailer data, a single 2-week window, and only 578 buyers in total, so segment-level numbers are noisy. Revenue is not profit: there is no margin or cost data in the dataset. The segment results were not pre-registered, so treat them as hypotheses for the next test.
