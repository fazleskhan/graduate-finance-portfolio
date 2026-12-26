# Hedging Currency Risks at AIFS

**UMass Lowell · FINA.6910 · Group 4**

The American Institute for Foreign Study (AIFS) collects most of its revenue in U.S. dollars and pays many of its expenses in foreign currencies. It sets customer prices before final enrollment is known, so it must decide how much foreign currency to hedge before it knows how much it will need. This group project uses an Excel model to compare euro hedges when both the exchange rate and enrollment can change.

## My contribution

I wrote the answers and built the Excel worksheets for Questions 3 and 5. Question 3 compares full hedges using forwards or options. Question 5 evaluates hedge mixes and recommends a policy based on the worst modeled FX loss.

## What the model tests

- Compare unhedged costs, currency forwards, and purchased euro call options against a budget exchange rate of $1.22 per euro.
- Evaluate outcomes at 10,000, 25,000, and 30,000 participants and across strong, stable, and weak dollar scenarios.
- Compare fixed forward/option mixes with an adjustable scenario surface. At full forecast coverage, select the mix that minimizes the largest modeled FX loss within the specified bounds.

## Key findings

At the forecast of 25,000 participants, the modeled exposure is €25 million. The Question 3 comparison shows that a full forward hedge locks in the $30.50 million budgeted currency cost. A full option hedge preserves savings when the euro weakens but costs $1.525 million in premiums under the case assumptions.

The Question 5 model recommends covering **100% of forecast euro needs with 64.76% forwards and 35.24% purchased calls**. Under the workbook’s enrollment bounds of 10,000–30,000, exchange-rate bounds of $1.01–$1.48 per euro, and 50% option cap, the largest modeled FX loss is approximately **$1.84 million**. Outcomes outside those bounds can produce larger losses.

## Project artifacts

| Artifact | What it contains |
| --- | --- |
| [Read the final report in Word for the web](https://1drv.ms/w/c/836f28532732a896/IQA3p7mbV81kTrUPUtxOE8ZBAUtB4lDfIT4yAsQRwP1Hvtg?e=Jvm3Pn) | Written case analysis, scenario comparisons, and the recommended hedge policy. |
| [Open the final workbook in Excel for the web](https://1drv.ms/x/c/836f28532732a896/IQA1C4bP_i7lQrXBqHK6c461AQq_REuxnnq-A_2YgQg2XYA?e=Klu0Uf) | Enrollment scenarios, Questions 3 and 5, fixed hedge mix comparisons, a dynamic FX impact surface, and worst-case loss analysis. |

In the workbook, **Question 5** summarizes the recommendation, **Dynamic Surface** holds the scenario inputs, and **Worst-case loss** shows how the hedge mix was selected.

## Original case

Mihir A. Desai, Vincent Dessain, and Anders Sjöman. *Hedging Currency Risks at AIFS*. Harvard Business School Case 9-205-026, revised February 28, 2007.

- [Original case from Harvard Business Publishing](https://store.hbr.org/product/hedging-currency-risks-at-aifs/205026)
- [Case abstract and citation on SSRN](https://papers.ssrn.com/sol3/papers.cfm?abstract_id=817165)
