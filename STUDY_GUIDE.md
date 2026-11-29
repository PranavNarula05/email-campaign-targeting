# Study guide: E-mail Campaign Targeting

Read this before an interview. Every number here comes from this project's outputs.

## 1. What the project does, in one paragraph
A retailer randomly split 64,000 customers into three groups: a Men's e-mail, a Women's e-mail, and no e-mail. I measured how
much extra visiting, buying and revenue each e-mail *caused*, overall and inside 22 customer segments. Then I tested
whether sending each segment its "best" e-mail beats sending one e-mail to everyone. It doesn't: once tested on customers
the rule never saw, the simple "Men's e-mail to all" wins. I built the analysis twice, in a Python notebook and an Excel
workbook, made sure both give identical numbers, and wrote a 1-page recommendation.

## 2. Marketing metrics used (know the formula and what it means)
| Metric | Formula | This project |
|---|---|---|
| **CTR** (click-through rate) | clicks / e-mails delivered | No clicks in the data, so **visit rate** (visited site / e-mailed) is the proxy: 18.3% Men's vs 10.6% control |
| **CVR** (conversion rate) | buyers / customers (or / visitors) | 1.25% Men's vs 0.57% control |
| **Visit-to-buy rate** | buyers / visitors | 6.9% Men's vs 5.4% control: the e-mail also brings better-quality visits |
| **AOV** (average order value) | revenue / orders | ~$114 for every arm, so the e-mail adds *buyers*, not bigger baskets |
| **Revenue per customer / per 1,000 e-mails** | revenue / customers (× 1,000) | $1,423 per 1,000 Men's e-mails vs $653 with no e-mail |
| **Incremental revenue (uplift)** | revenue/customer (e-mailed) − revenue/customer (control) | $0.77 per customer, Men's e-mail |
| **ROAS** | revenue from ads / ad spend | Needs cost data (not in this dataset). Incremental ROAS = incremental revenue / cost |
| **CAC** | marketing spend / new customers acquired | Not computable here (no cost data). Know the definition |
| **LTV** | average order value × purchases per year × years retained (× margin) | Not computable here (2-week window). Know the definition |
| **Break-even uplift** | cost per e-mail / gross margin | $0.05 / 40% = $0.125 per e-mail (illustrative inputs in Excel) |
| **Retention / churn** | share of customers who buy again / don't | Recency (months since last purchase) is the retention signal here |

**Why incremental, not total, revenue?** The control group still spent $0.65 per customer with no e-mail. Crediting the
e-mail with all $1.42 would over-claim by almost half. This is the core idea behind **holdout groups** and **incrementality testing**.

## 3. Key concepts
- **Randomized controlled test (A/B/n test):** a random split makes the groups alike in every way except the treatment, so differences are *caused* by the treatment. Here it has 3 arms (A/B/n).
- **SRM (sample ratio mismatch) check:** a chi-square test that the groups have the sizes you planned (p = 0.90 here, which is fine). A failed SRM means the randomization or tracking is broken.
- **Uplift / heterogeneous treatment effect:** the effect differs by segment. Uplift modelling targets people who respond *because of* the message, not those who would buy anyway.
- **The four customer types in uplift marketing:**
  - **persuadables:** buy only if contacted. Target these.
  - **sure things:** buy anyway. Contacting them is wasted spend (existing men's-only buyers look like this).
  - **lost causes:** never buy.
  - **sleeping dogs:** contact makes them *less* likely to buy.
- **95% confidence interval:** a range that would contain the true value 95% of the time if we repeated the study. A CI that excludes 0 means the effect is statistically significant at the 5% level.
  - for proportions: diff ± 1.96 × √(p1(1−p1)/n1 + p2(1−p2)/n2)
  - for means (revenue): diff ± 1.96 × √(s1²/n1 + s2²/n2) (the Welch approach, which doesn't assume equal variances)
- **Two-proportion z-test:** z = (p1 − p2) / √(p(1−p)(1/n1 + 1/n2)), where p is the pooled rate. Men's conversion: z = 7.39, p ≈ 1.5e-13.
- **Multiple testing:** with 44 tests at α = 5%, about 2 will look significant by luck. **Bonferroni** divides α by the number of tests (strict). **Benjamini-Hochberg** controls the *share* of false discoveries (less strict). 29 tests had a raw p < 0.05 and 25 survived BH.
- **Overfitting / winner's curse:** if you pick the best option and measure it on the same data, its luck is counted as skill. The fix is to choose on one half (train) and measure on the other (test). Repeating that over 500 random splits shows how stable the answer is.
- **Segmentation dimensions:**
  - **RFM:** Recency, Frequency, Monetary value. This data has recency and spend (monetary), but no frequency.
  - **Behavioural:** past category, channel.
  - **Lifecycle:** new vs existing.
- **Gain (Qini-style) curve:** e-mail the best segments first and plot the % of incremental revenue captured against the % of the list e-mailed. A curve well above the diagonal means targeting is efficient.
- **Holdout group:** a slice of customers you never e-mail, so you can always measure incrementality.

## 4. Excel skills shown (be ready to explain each)
- **COUNTIFS / SUMIFS / AVERAGEIFS** with **named ranges** (`d_arm`, `d_spend`...) for every KPI and segment number.
- **Variance in Excel without array formulas:** var = (Σx² − n·mean²)/(n−1), using a spend² helper column and SUMIFS.
- **NORMSDIST** for the p-value and **NORMSINV(0.975)** for the 1.96 multiplier.
- **SUMPRODUCT** for weighted averages, e.g. the revenue of a strategy = Σ (share of list × uplift); also the cost sensitivity grid.
- **VLOOKUP with approximate match** for spend bands. The lookup table must be sorted ascending; TRUE finds the largest value ≤ the lookup value.
- **IF / nested IF / AND** for the label columns and the best-e-mail decision.
- **PivotTables** (Average, Sum, Count, custom item order, tabular layout), **slicers** connected to 4 pivots, and a **PivotChart**.
- **Conditional formatting** (3-colour scales, "equals Yes" highlight), an **Excel Table**, freeze panes, cell comments, and an input-cell colour code.

## 5. Likely interview questions (with answers)
**Q: Walk me through the project.**
A: Randomized test with 3 arms and 64k customers. I checked the randomization, computed funnel KPIs, then the uplift per
segment with CIs. Then I tested whether targeting beats a single e-mail using train/test re-splits. Result: the Men's e-mail
to everyone wins at $770 incremental per 1,000. The targeted plan only looked better in-sample. I recommended one follow-up
test for the one stable exception, new women's-only buyers.

**Q: Why not just send each segment whichever e-mail did best?**
A: Because with only 4–63 buyers per cell-arm, "best" is partly luck. When I chose on half the data and measured on the other
half, the targeted plan earned $669 vs $770 per 1,000 and won only 27% of 500 splits.

**Q: What's the difference between conversion rate and uplift?**
A: Conversion is what happened in a group. Uplift is the *difference the e-mail made*: e-mailed minus not-e-mailed.
Existing men's-only buyers have a high conversion rate but almost no uplift, because they would have bought anyway.

**Q: How did you decide a segment result was real?**
A: First, the 95% CI excludes zero. Second, it survives a Benjamini-Hochberg correction across the 44 tests. For the claim
"segment A responds more than segment B", I tested the gap between the two uplifts, not just each one separately. The Women's e-mail
gap in visits was significant (p < 0.001), but the gap in revenue was not (p = 0.19), so I reported it carefully.

**Q: The test has no costs. How would you decide whether to e-mail a segment?**
A: Send when uplift × gross margin > cost per e-mail. That gives a break-even uplift = cost / margin. The Excel model has cost and
margin as inputs plus a sensitivity grid. At cheap e-mail costs, sending to everyone is best. Skipping weak segments only pays when the all-in
cost (including unsubscribes) is high.

**Q: How would you estimate the value of the next campaign?**
A: Measured uplift per customer × send size: about $77k per 100k customers over 2 weeks, with a 95% CI of $48.5k–$105k.
I'd label it an estimate, because it assumes the next audience and offer resemble this test's.

**Q: What would you do next?**
A: (1) An A/B test of Women's vs Men's e-mail for new women's-only buyers, sized with a power analysis. (2) A permanent 10%
holdout. (3) A frequency test for existing men's-only buyers. (4) If I had more data, an uplift model such as a two-model
(T-learner) or a causal forest, evaluated with a Qini curve on held-out data.

**Q: What are the limitations?**
A: The data is from 2008 and covers one US retailer and a 2-week window. There are only 578 buyers, so segment revenue is noisy. There are no costs, margins or clicks.
The segments weren't pre-registered.

**Q: Why build it in both Excel and Python?**
A: Many marketing teams work in Excel, so the workbook lets them change assumptions and see results instantly. Python
handles what Excel can't do easily, such as 500 random re-splits. Building both also let me check one against the other: 0 formula errors, and every KPI and CI matches.

**Q: Explain AOV staying flat at ~$114.**
A: The e-mail brought in more buyers (conversion more than doubled) but didn't change basket size. So the revenue lift
comes from conversion, and future creative should focus on getting people to buy, not on upselling.

## 6. Two-minute pitch
"I analysed a real randomized e-mail campaign: 64,000 customers split into a Men's e-mail, a Women's e-mail and no e-mail.
Rather than stopping at 'the Men's e-mail won', I asked the targeting question a CRM team would ask: who should get
which e-mail, and is targeting worth it?

First I checked the randomization and computed the funnel KPIs. The Men's e-mail lifted visits from 10.6% to 18.3%,
conversion from 0.57% to 1.25%, and added 77 cents of revenue per customer, about $770 per thousand e-mails. Then I
measured uplift with confidence intervals across 22 segments and corrected for multiple testing.

The interesting part was targeting. Picking the best e-mail per segment looked like a win on the full data. But when I
chose on half the customers and measured on the other half, 500 times over, it actually earned about $100 less per thousand
customers than simply sending the Men's e-mail to everyone. The apparent gain was noise. So my recommendation was the
simple default, plus one focused follow-up test for new women's-only buyers, the one segment where the Women's e-mail
won consistently, and a permanent holdout group to keep measuring incrementality.

I built it in both Python and Excel: the workbook has PivotTables, slicers and a cost-and-margin model a marketer can
play with, and it matches the notebook exactly."
