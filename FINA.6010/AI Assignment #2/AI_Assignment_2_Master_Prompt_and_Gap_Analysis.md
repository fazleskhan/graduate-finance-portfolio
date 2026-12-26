# CORPORATE FINANCE AI ASSIGNMENT 2
## Caterpillar Inc. vs. Deere & Company
### Three-Year Financial Forecast, Discounted Cash Flow Valuation, and Investment Recommendation

I am completing FINA 6010 AI Assignment 2 using the Caterpillar Inc. and Deere & Company analysis completed for Assignment 1.

Your task is to review the historical analysis, correct incomplete information, forecast both companies’ financial statements for the next three fiscal years, perform discounted cash flow valuations, compare intrinsic values with actual share prices, develop investment recommendations, and create the required Excel workbook, PPTX presentation, PDF presentation speaker script, and PDF report.

Follow the assignment instructions, definitions, formulas, terminology, sourcing requirements, calculation rules, and transparency requirements in this prompt exactly.

Do not silently substitute alternative financial definitions, valuation methods, accounting classifications, assumptions, or market data.

---

# 1. COMPANIES

## Focal Company

- **Company:** Caterpillar Inc.
- **Ticker:** CAT
- **Exchange:** New York Stock Exchange (NYSE)

## Competitor Company

- **Company:** Deere & Company
- **Ticker:** DE
- **Exchange:** New York Stock Exchange (NYSE)

---

# 2. REQUIRED INPUT FILES

Read these files before changing, calculating, forecasting, or valuing anything:

1. AI Assignment 2-2.pdf
2. Caterpillar_vs_Deere_Corporate_Finance_Analysis.xlsx
3. CAT_vs_DE_Financial_Health_Mini_Report.pdf

Use the files in this order of authority:

1. The Assignment 2 PDF controls the required work and deliverables.
2. The embedded Chapter 1 through Chapter 10 textbook equations in Section 2.2 control the formulas and textbook terminology used in the analysis. No separate textbook image file is required.
3. The Assignment 1 Excel workbook controls historical reported figures, accounting mappings, fiscal-year dates, and SEC references, but a workbook formula must be corrected when it conflicts with a supplied textbook equation.
4. The prior mini-report provides narrative and ratio-validation context but does not override the workbook, textbook equations, or source filings.

If two files conflict, identify the conflict and follow the higher-authority source.

Do not silently resolve a conflict.

## 2.1 Textbook Equation Register

Create a `Textbook Equations` worksheet containing:

- Chapter
- Embedded Source Section
- Equation Name
- Exact Equation
- Defined Variables
- Assignment Use
- Workbook Worksheet and Cell Range
- Formula Implemented in Excel
- Applicable or Not Applicable
- Conflict with Existing Workbook
- Resolution and Justification

Use the embedded equations in Section 2.2 as follows:

- **Chapter 1:** Present value of expected Free Cash Flows discounted at WACC.
- **Chapter 2:** EBIT, EBITDA, EPS, Net Cash Flow, NOWC, Total Net Operating Capital, NOPAT, FCF, ROIC, operating profitability, capital requirements, MVA, and EVA.
- **Chapter 3:** Liquidity, asset-management, debt-management, coverage, profitability, ROA, ROE, and market-value ratios.
- **Chapter 4:** Present value, future value, annuity, perpetuity, and general discounted-cash-flow equations.
- **Chapter 5:** Bond pricing, yield to maturity, current yield, and cost-of-debt support when needed.
- **Chapter 6:** Expected return, risk, beta, market risk premium, and CAPM.
- **Chapter 7:** Value of operations, Horizon Value, total intrinsic entity value, and intrinsic value of equity.
- **Chapter 8:** Option-pricing equations. Mark not applicable unless options or option-related dilution are explicitly modeled.
- **Chapter 9:** After-tax cost of debt, component costs, CAPM, sustainable equity growth, and WACC.
- **Chapter 10:** NPV, IRR, MIRR, profitability index, and payback. Use NPV only as a general present-value audit unless another capital-budgeting calculation is required.

## 2.2 Embedded Textbook Equations

The equations below are transcribed from the supplied Chapter 1 through Chapter 10 images. They are part of this prompt and replace the images as required inputs. Preserve the textbook symbols and terminology when implementing them. Record the textbook page as `Page not provided in source excerpt` unless a verified page number is obtained separately.

### Chapter 1 — Value from Free Cash Flow

- `Value = FCF_1/(1 + WACC)^1 + FCF_2/(1 + WACC)^2 + FCF_3/(1 + WACC)^3 + ... + FCF_infinity/(1 + WACC)^infinity`
- Equivalent summation: `Value = SUM[t = 1 to infinity] FCF_t/(1 + WACC)^t`

### Chapter 2 — Financial Statements, Operating Capital, FCF, and Value Creation

- `EBIT = Earnings before interest and taxes = Sales revenues - Operating costs`
- `EBITDA = Earnings before interest, taxes, depreciation, and amortization = EBIT + Depreciation + Amortization`
- `EPS = NI/n`
- `Net cash flow = Net income + Depreciation and amortization`
- `NOWC = Net operating working capital = Operating current assets - Operating current liabilities`
- `NOWC = (Cash + Accounts receivable + Inventories) - (Accounts payable + Accruals)`
- `Total net operating capital = Net operating working capital + Operating long-term assets`
- `NOPAT = Net operating profit after taxes = EBIT(1 - Tax rate)`
- `FCF = NOPAT - Net investment in operating capital`
- `FCF = NOPAT - (Current year's total net operating capital - Previous year's total net operating capital)`
- `FCF = Operating cash flow - Gross investment in operating capital`
- `ROIC = NOPAT/Total net operating capital`
- `Operating profitability ratio (OP) = NOPAT/Sales`
- `Capital requirement ratio (CR) = Total net operating capital/Sales`
- `MVA = Market value of stock - Equity capital supplied by shareholders`
- `MVA = (Shares outstanding)(Stock price) - Total common equity`
- `MVA = Total market value - Total investor-supplied capital`
- `MVA = (Market value of stock + Market value of debt) - Total investor-supplied capital`
- `EVA = Net operating profit after taxes - After-tax dollar cost of capital used to support operations`
- `EVA = EBIT(1 - Tax rate) - (Total net operating capital)(WACC)`
- `EVA = (Total net operating capital)(ROIC - WACC)`

### Chapter 3 — Financial Ratios

- `Current ratio = Current assets/Current liabilities`
- `Quick, or acid-test, ratio = (Current assets - Inventories)/Current liabilities`
- `Inventory turnover ratio = Cost of goods sold including depreciation/Inventories`
- `DSO = Days sales outstanding = Receivables/Average sales per day = Receivables/(Annual sales/365)`
- `Fixed assets turnover ratio = Sales/Net fixed assets`
- `Total assets turnover ratio = Sales/Total assets`
- `Debt ratio = Total debt/Total assets`
- `Liabilities-to-assets ratio = Total liabilities/Total assets`
- `Market debt ratio = Total debt/(Total liabilities + Market value of equity)`
- `Debt-to-equity ratio = Total debt/Total common equity`
- `Equity multiplier = Total assets/Common equity`
- `Times-interest-earned (TIE) ratio = EBIT/Interest charges`
- `EBITDA coverage ratio = (EBITDA + Lease payments)/(Interest + Principal payments + Lease payments)`
- `Net profit margin = Net income available to common stockholders/Sales`
- `Operating profit margin = EBIT/Sales`
- `Gross profit margin = (Sales - Cost of goods sold including depreciation)/Sales`
- `Return on total assets (ROA) = Net income available to common stockholders/Total assets`
- `Basic earning power (BEP) ratio = EBIT/Total assets`
- `ROA = Profit margin x Total assets turnover = (Net income/Sales)(Sales/Total assets)`
- `Return on common equity (ROE) = Net income available to common stockholders/Common equity`
- `ROE = ROA x Equity multiplier`
- `ROE = Profit margin x Total assets turnover x Equity multiplier`
- `ROE = (Net income/Sales)(Sales/Total assets)(Total assets/Common equity)`
- `Price/earnings (P/E) ratio = Price per share/Earnings per share`
- `Price/cash flow ratio = Price per share/Cash flow per share`
- `Book value per share = Common equity/Shares outstanding`
- `Market/book (M/B) ratio = Market price per share/Book value per share`

### Chapter 4 — Time Value of Money

- `FV_N = PV(1 + I)^N`
- Financial-calculator sign convention: `PV(1 + I)^N + PMT[((1 + I)^N - 1)/I] + FV = 0`
- `PV = FV_N/(1 + I)^N`
- `I = (FV_N/PV)^(1/N) - 1`
- `N = LN(FV_N/PV)/LN(1 + I)`
- `PV of a perpetuity = PMT/I`
- `FVA_N = PMT[((1 + I)^N - 1)/I]`
- `FVA_Due = FVA_Ordinary(1 + I)`
- `PVA_N = PMT[(1/I) - 1/(I(1 + I)^N)] = PMT[(1 - 1/(1 + I)^N)/I]`
- `PVA_Due = PVA_Ordinary(1 + I)`
- `PV = CF_1/(1 + I)^1 + CF_2/(1 + I)^2 + ... + CF_N/(1 + I)^N = SUM[t = 1 to N] CF_t/(1 + I)^t`
- `FV = CF_0(1 + I)^N + CF_1(1 + I)^(N-1) + CF_2(1 + I)^(N-2) + ... + CF_(N-1)(1 + I) + CF_N`
- `Periodic rate I_PER = I_NOM/M`
- `FV_N = PV(1 + I_PER)^(Number of periods) = PV[1 + (I_NOM/M)]^(MN)`
- `EFF% = AER = (1 + I_PER)^M - 1.0`
- `Real rate = [(1 + Nominal rate)/(1 + Inflation rate)] - 1.0`
- `APR = I_PER(M)`
- `Number of periods = N(M)`

### Chapter 5 — Bonds and Debt Yields

- `V_B = SUM[t = 1 to N] INT/(1 + r_d)^t + M/(1 + r_d)^N`
- Semiannual payments: `V_B = SUM[t = 1 to 2N] (INT/2)/(1 + r_d/2)^t + M/(1 + r_d/2)^(2N)`
- Yield to maturity: `Bond price = SUM[t = 1 to N] INT/(1 + YTM)^t + M/(1 + YTM)^N`
- Callable bond if called at N: `Price = SUM[t = 1 to N] INT/(1 + r_d)^t + Call price/(1 + r_d)^N`
- `Current yield = Annual interest/Bond's current price`
- `Current yield + Capital gains yield = Yield to maturity`
- `r_d = r* + IP + MRP + DRP + LP`
- `IP_N = (I_1 + I_2 + ... + I_N)/N`

### Chapter 6 — Risk, Return, Beta, and CAPM

- `Expected rate of return = r_hat = SUM[i = 1 to n] P_i r_i`
- `Historical average = r_Avg = SUM[t = 1 to T] r_t/T`
- `Variance = sigma^2 = SUM[i = 1 to n] P_i(r_i - r_hat)^2`
- `Standard deviation = sigma = SQRT(SUM[i = 1 to n] P_i(r_i - r_hat)^2)`
- `Historical estimated sigma = S = SQRT(SUM[t = 1 to T](r_t - r_Avg)^2/(T - 1))`
- `Portfolio return = r_p = SUM[i = 1 to n] w_i r_i`
- `Portfolio standard deviation = sigma_p = SQRT(SUM[i = 1 to n] P_i(r_i - r_hat_p)^2)`
- `Historical estimated correlation = R = SUM[t = 1 to T][(r_i,t - r_i,Avg)(r_j,t - r_j,Avg)] / SQRT{SUM[t = 1 to T](r_i,t - r_i,Avg)^2 SUM[t = 1 to T](r_j,t - r_j,Avg)^2}`
- `COV_iM = rho_iM sigma_i sigma_M`
- `b_i = (sigma_i/sigma_M)rho_iM = COV_iM/sigma_M^2`
- `b_p = SUM[i = 1 to n] w_i b_i`
- `Required return on stock market = r_M`
- `Market risk premium = RP_M = r_M - r_RF`
- `RP_i = (r_M - r_RF)b_i = RP_M b_i`
- `SML: r_i = r_RF + (r_M - r_RF)b_i = r_RF + RP_M b_i`
- Fama-French: `(r_i,t - r_RF,t) = a_i + b_i(r_M,t - r_RF,t) + c_i(r_SMB,t) + d_i(r_HML,t) + e_i,t`

### Chapter 7 — Corporate and Equity Valuation

- `V_op = Value of operations = PV of expected future free cash flows = SUM[t = 1 to infinity] FCF_t/(1 + WACC)^t`
- Constant growth: `V_op = FCF_1/(WACC - g_L) = FCF_0(1 + g_L)/(WACC - g_L)`
- Perpetuity: `V_op = FCF/WACC`
- `Horizon value at time T = HV_T = V_op at time T = FCF_T(1 + g_L)/(WACC - g_L) = FCF_(T+1)/(WACC - g_L)`
- `Total intrinsic entity value = V_op + Value of nonoperating assets`
- `Intrinsic value of equity = Total intrinsic entity value - Preferred stock - Debt`
- `V_op at Horizon Year T = OpCap_T[1 + (((1 + g_L)(OP_T/CR_T) - WACC)/(WACC - g_L))]`
- `V_op at Horizon Year T = OpCap_T[1 + (((1 + g_L)ROIC_T - WACC)/(WACC - g_L))]`
- `P_0-hat = PV of expected future dividends = SUM[t = 1 to infinity] D_t/(1 + r_s)^t`
- Constant growth: `P_0-hat = D_0(1 + g_L)/(r_s - g_L) = D_1/(r_s - g_L)`
- Constant growth required return: `r_s-hat = D_1/P_0 + g_L`
- `Expected dividend yield = D_1/P_0`
- `Expected capital gains yield = (P_1-hat - P_0)/P_0`
- `Expected rate of return on stock = Expected dividend yield + Expected capital gains yield`
- `r_s-hat = D_1/P_0 + (P_1-hat - P_0)/P_0`
- `Actual stock return = Actual dividend yield + Actual capital gains yield`
- Zero-growth stock: `P_0-hat = D/r_s`
- `Horizon value of stock = P_T-hat = D_(T+1)/(r_s - g_L) = D_T(1 + g_L)/(r_s - g_L)`
- `V_ps = D_ps/r_ps`
- `r_ps = D_ps/V_ps`

### Chapter 8 — Option Pricing

- `Exercise value = MAX(Current price of stock - Strike price, 0)`
- `Number of stock shares in hedged portfolio = N = (C_u - C_d)/(P_u - P_d)`
- Black-Scholes call value: `V_C = P[N(d_1)] - Xe^(-r_RF t)[N(d_2)]`
- `d_1 = {ln(P/X) + [r_RF + (sigma^2/2)]t}/(sigma SQRT(t))`
- `d_2 = d_1 - sigma SQRT(t)`
- Put-call parity: `Put option = V_C - P + Xe^(-r_RF t)`
- `Value of put = P[N(d_1) - 1] - Xe^(-r_RF t)[N(d_2) - 1]`

### Chapter 9 — Component Costs, Growth, and WACC

- `After-tax component cost of debt = r_d(1 - T)`
- Debt cost with flotation and taxes: `M(1 - F) = SUM[t = 1 to N] INT(1 - T)/[1 + r_d(1 - T)]^t + M/[1 + r_d(1 - T)]^N`
- `r_ps = D_ps/[P_ps(1 - F)]`
- Market equilibrium: `Expected rate of return = r_M-hat = D_1/P_0 + g_L = r_RF + RP_M = r_M = Required rate of return`
- For the market equilibrium equation, `D_1`, `P_0`, and `g_L` refer to the market, not an individual company.
- `Rep/Div = Ratio of payouts via repurchases to payouts via dividends`
- Market return including repurchases: `r_M = r_M-hat = (1 + Rep/Div)(D_1/P_0) + g_L`
- For the repurchase-adjusted market-return equation, `Rep/Div`, `D_1`, `P_0`, and `g_L` refer to the market, not an individual company.
- `CAPM: r_s = r_RF + b_i(RP_M)`
- Dividend-growth approach: `r_s = r_s-hat = D_1/P_0 + Expected growth in dividends per share`
- `Own-bond-yield-plus-judgmental-risk-premium: r_s = Company's own bond yield + Judgmental risk premium`
- `g = (Retention rate)(ROE) = (1.0 - Payout rate)(ROE)`
- External equity: `r_e = r_e-hat = D_1/[P_0(1 - F)] + g_L`
- `WACC = w_d r_d(1 - T) + w_std r_std(1 - T) + w_ps r_ps + w_s r_s`

### Chapter 10 — Capital Budgeting

- `NPV = CF_0 + CF_1/(1 + r)^1 + CF_2/(1 + r)^2 + ... + CF_N/(1 + r)^N`
- `NPV = SUM[t = 0 to N] CF_t/(1 + r)^t`
- IRR condition: `CF_0 + CF_1/(1 + IRR)^1 + CF_2/(1 + IRR)^2 + ... + CF_N/(1 + IRR)^N = 0`
- `NPV at IRR = SUM[t = 0 to N] CF_t/(1 + IRR)^t = 0`
- `MIRR: PV of costs = PV of terminal value`
- `SUM[t = 0 to N] COF_t/(1 + r)^t = [SUM[t = 0 to N] CIF_t(1 + r)^(N - t)]/(1 + MIRR)^N`
- `PV of costs = Terminal value/(1 + MIRR)^N`
- `Profitability index (PI) = PV of future cash flows/Initial cost = [SUM[t = 1 to N] CF_t/(1 + r)^t]/CF_0`
- `Payback = Number of years prior to full recovery + Unrecovered cost at start of recovery year/Cash flow during full recovery year`

Do not force an equation into the analysis when the related topic is outside Assignment 2. Mark it `Not Applicable` and explain why.

---

# 3. ASSIGNMENT OBJECTIVE

Complete the following work for Caterpillar and Deere:

1. Review and correct the five-year historical analysis from Assignment 1.
2. Forecast income statements and balance sheets for the next three fiscal years.
3. Create an assumptions worksheet containing every material forecast and valuation assumption.
4. Obtain a publicly reported WACC for each company from a named website.
5. Select and justify a company-specific perpetual growth rate below WACC.
6. Forecast Free Cash Flow for Years 1 through 3.
7. Calculate Terminal Value at the end of Year 3.
8. Discount forecast Free Cash Flow and Terminal Value to present value.
9. Derive an estimated value per common share.
10. Compare intrinsic value with the actual share price.
11. Issue a Buy, Hold, or Sell recommendation using a disclosed rule.
12. Challenge at least three AI-generated assumptions and calculate an alternative share value.
13. Prepare an analyst-style PDF report.
14. Prepare a fund-manager PPTX presentation and matching PDF speaker script designed to support a later 10-to-15-minute student-recorded presentation.
15. Preserve every user-entered AI prompt, follow-up instruction, and user-visible command for the report appendix.

---

# 4. NON-NEGOTIABLE RULES

1. Use each company’s actual fiscal-year calendar.
2. Preserve FY2021 through FY2025 as the historical analysis period.
3. Use FY2020 only as opening support when a calculation requires a prior-year balance.
4. Forecast FY2026 through FY2028 for each company.
5. Keep monetary values in USD millions unless a value is per share, a ratio, or a clearly labeled stock price.
6. Preserve the existing workbook’s historical data, formulas, source links, fiscal-year-end dates, and documented accounting classifications unless a verified error requires correction.
7. Do not replace SEC historical data with financial-aggregator data.
8. Separate reported historical values, externally sourced assumptions, analyst-selected assumptions, and calculated outputs.
9. Use visible Excel formulas linked to source data and assumption cells.
10. Do not hardcode calculated forecast statements, Free Cash Flow, Terminal Value, present value, equity value, or per-share value.
11. Do not fabricate missing information.
12. Mark unsupported results “n.a.” and identify the missing information.
13. Preserve every user-entered AI prompt, follow-up instruction, and command in a dated prompt log, whether or not it appears material to the final result.
14. Report unresolved limitations instead of claiming that the work is complete.

---

# 5. REQUIRED PREFLIGHT REVIEW

Before building the forecast, audit the Assignment 1 workbook.

Create a preflight-review table containing:

- Requirement
- Caterpillar Status
- Deere Status
- Source Worksheet
- Sufficient for Forecasting: Yes, Partial, or No
- Required Correction or Additional Data

At minimum, verify:

- Revenue and major revenue components
- Cost of goods sold and gross profit
- Operating expenses
- EBIT and taxes
- Interest expense
- Net income and EPS
- Cash and short-term investments
- Trade and finance receivables
- Inventory and other operating current assets
- Accounts payable and operating current liabilities
- Property, plant, and equipment
- Equipment leased to others
- Finance-related debt and total debt
- Common equity and retained earnings
- Depreciation, amortization, and capital expenditures
- Dividends and share repurchases
- Fiscal-year-end and diluted shares
- NOPAT, NOWC, Total Net Operating Capital, and Free Cash Flow
- Balance-sheet reconciliation
- SEC sources and historical market prices

If an Assignment 1 item is incomplete, obtain the missing information from an authoritative source, correct the workbook, and document the change before forecasting.

If missing information prevents a defensible forecast or valuation, stop before completing the DCF and report the specific deficiency.

Validate every historical ratio used as a forecast driver against the embedded Chapter 3 equations in Section 2.2. Record and correct any workbook formula that differs from the textbook equation, unless the difference is an explicitly approved company-specific accounting mapping.

---

# 6. ESTABLISHED ACCOUNTING TREATMENTS

Preserve these Assignment 1 treatments unless verified evidence requires a change:

1. Use audited consolidated Form 10-K data for historical actuals.
2. Use Ehrhardt’s operating-capital Free Cash Flow framework.
3. Follow the Chapter 2 NOWC equation, which includes Cash as an Operating Current Asset. Treat short-term marketable securities and separately identified excess cash as nonoperating assets. Do not classify the same cash as both operating capital and a nonoperating asset.
4. Treat financing receivables and equipment leased to others as operating assets because captive finance is part of each consolidated business.
5. Exclude interest-bearing borrowings from Operating Current Liabilities.
6. Replace Deere’s undocumented Current Assets and Current Liabilities proxies with the Section 15.4 maturity-based classification schedule. Preserve the previous proxies only as a labeled comparison case.
7. Flag any Deere balance that remains unclassified after applying the Section 15.4 source hierarchy and quantify the resulting range for liquidity, NOWC, FCF, and valuation.
8. Treat reported cost of goods sold or cost of sales as including applicable depreciation.
9. Do not add total depreciation and amortization to COGS a second time.
10. Use issued shares less treasury shares for historical fiscal-year-end shares.

Create a visible note for every treatment that materially affects forecast Free Cash Flow or valuation.

Because the Assignment 1 workbook excluded all cash from Operating Current Assets, create a visible reconciliation showing the previous treatment, the Chapter 2 textbook treatment, the amount reclassified, and the effect on NOWC, Total Net Operating Capital, FCF, ROIC, and value. If operating cash cannot be separated reliably from excess cash, show a sensitivity case and obtain student approval rather than silently choosing a classification.

---

# 7. FORECAST PERIOD

Use FY2025 as the final historical year.

Forecast:

- Caterpillar: FY2026, FY2027, and FY2028
- Deere: FY2026, FY2027, and FY2028 using Deere’s actual fiscal calendar

Use each company’s actual FY2025 fiscal-year-end date as its DCF valuation date:

- Caterpillar valuation date: Caterpillar’s actual FY2025 fiscal-year-end date
- Deere valuation date: Deere’s actual FY2025 fiscal-year-end date

Do not force Caterpillar and Deere to use the same valuation date because their fiscal years end on different dates.

Present historical and forecast years from oldest to newest.

Clearly distinguish historical actuals from forecasts through headings, cell styles, and labels.

---

# 8. EXTERNAL FORECAST DATA

Use information under the following source, cutoff, documentation, and conflict-resolution standards.

Prioritize sources in this order:

1. SEC filings and other official regulatory filings
2. Audited financial statements and company investor-relations materials
3. Official government, central-bank, exchange, and U.S. Treasury data
4. Required assignment sources, including ValueInvesting.io and StockAnalysis.com
5. Reputable financial-data, industry, and analyst sources with transparent dates and definitions
6. Reputable financial news used only for context
7. Clearly labeled analyst judgment when no reliable published source exists

AI-generated text, search-result snippets, anonymous posts, and unsourced summaries are not acceptable evidence.

Use ValueInvesting.io as the required WACC source for both companies:

- Caterpillar: https://valueinvesting.io/CAT/valuation/wacc
- Deere: https://valueinvesting.io/DE/valuation/wacc

## 8.1 Valuation and Information Cutoffs

Use each company's FY2025 fiscal-year-end date as its Valuation Date and primary Information-Availability Cutoff. Use October 7, 2026, at 11:59 p.m. Eastern Time as the Research Cutoff.

The FY2025 Form 10-K may be used to establish audited balances and operating results measured as of or during FY2025 even if filed after the fiscal-year-end valuation date. Do not treat forward-looking statements or subsequent-event information published after the valuation date as information available on that date.

Information published after the valuation date may be used only to verify FY2025 historical amounts, identify subsequent events, compare forecasts with later developments, or create a separately labeled current-information case. Do not incorporate post-valuation operating results, guidance, market prices, or economic data into the primary historical valuation without a consistent roll-forward.

Do not use information published after the Research Cutoff.

## 8.2 Source-Specific Rules

- Use SEC filings and official company materials as the controlling source for reported financial amounts.
- Use StockAnalysis.com to validate ratios and market-data presentation, not to override audited company data without investigation.
- Use the required ValueInvesting.io pages for CAT and Deere WACC, subject to the Chapter 9 reconciliation.
- Use official Treasury or Federal Reserve data for risk-free rates when independently calculating or validating WACC.
- Treat analyst consensus and third-party forecasts as forecasts, not historical facts.

## 8.3 Source Conflicts and Normalization

When sources disagree, prefer the original filing over an aggregator, audited over unaudited data, and the source matching the applicable fiscal period and measurement date. Check amendments, restatements, non-GAAP adjustments, unit differences, and fiscal-calendar differences. Record both values, explain the discrepancy, and identify the selected value. Do not silently replace an existing value.

Before using a source, verify its fiscal year and period, publication and measurement dates, currency and units, GAAP or non-GAAP basis, consolidated or segment basis, industrial or captive-finance classification, continuing or discontinued operations, and restated or originally reported status.

Possible forecast drivers include:

- Global GDP, inflation, and interest rates
- Construction, infrastructure, mining, energy, and data-center demand
- Agricultural income, crop prices, and farm-machinery demand
- Dealer inventories
- Currency exposure
- Pricing, volume, and product mix
- Supply-chain conditions and input costs
- Backlog and production levels
- Credit losses
- Captive-finance spreads and funding costs
- Capital expenditures, dividends, and repurchases
- Restructuring costs

For every material historical amount, forecast assumption, valuation input, and external claim, record in a visible Source Log:

- Company
- Variable or Claim
- Fiscal Period
- Source Title
- Publisher
- Document Type
- Publication or Filing Date
- Data Measurement Date
- Access Date
- Exact URL
- Page, Note, Table, or Section Reference
- Source-Hierarchy Level
- Classification: Historical Fact, Company Guidance, Third-Party Forecast, Historical Calibration, or Analyst Judgment
- Pre-Valuation or Post-Valuation Status
- Original Units and Normalized Units
- Transformation or Calculation
- Workbook Cell or Report Section

Every material forecast assumption must have a working source or a clearly labeled analyst rationale, historical calculation, and sensitivity range.

Use human-readable source names and working links in the workbook and PDF. For SEC sources, include the filing type, filing date, accession or document link, and applicable page, note, table, or section.

Do not present a current article, estimate, or forecast as an audited historical fact.

---

# 9. FORECAST ASSUMPTIONS WORKSHEET

Create one visible, editable Forecast Assumptions worksheet.

At minimum, include annual assumptions for:

- Revenue growth and major revenue-component growth
- Gross margin or COGS as a percentage of revenue
- SG&A and research and development as percentages of revenue
- Other operating income or expense
- Finance revenue and finance interest expense
- Effective tax rate
- Receivable days or receivables as a percentage of revenue
- Inventory turnover or inventory as a percentage of COGS
- Payable days or accounts payable as a percentage of COGS
- Other Operating Current Assets and Liabilities
- Capital expenditures
- Depreciation and amortization
- PP&E and equipment leased to others
- Dividends, repurchases, and share issuance
- Debt issuance, repayments, and interest rates
- Minimum cash policy
- Fiscal-year-end and diluted shares

For every major driver, show:

- Five-year historical minimum and maximum
- Five-year historical average and median
- Recent trend
- Forecast assumption
- Forecast method
- Rationale
- Supporting source

Explain whether each forecast uses a historical average, recent trend, company guidance, external forecast, or analyst override.

---

## 9.1 FORECAST GRANULARITY AND SEGMENT SUPPORT

Use a hybrid segment-supported, consolidated financial-statement forecast for both companies.

Forecast revenue and operating profit by each material reported business segment, while forecasting the full income statement, balance sheet, operating capital, FCF, and DCF at the consolidated company level. Do not construct unsupported segment-level balance sheets or segment DCFs.

Apply the following procedure:

1. Confirm the applicable FY2025 Form 10-K segment structure for each company. Record the exact reportable-segment names, the captive-finance segment, segment revenue, segment profit or operating profit, corporate items, eliminations, and any segment-definition changes or recasts.
2. Collect up to five comparable historical years of segment revenue and segment profit. Use company-provided recasts when available. Do not silently combine noncomparable segment definitions; disclose any break in comparability and its forecast effect.
3. For every material industrial or equipment segment, forecast annual revenue growth, revenue, operating margin, and operating profit for FY2026 through FY2028. Support assumptions with the 10-K, 10-Q filings, earnings releases, company guidance, backlog or orders, dealer inventory, industry and macroeconomic indicators, and historical performance. Explain pricing, volume, mix, demand, restructuring, corporate-allocation, and other material drivers.
4. Model the captive-finance operation separately where disclosed data allow. Forecast or document finance revenue, finance receivables, finance interest expense, finance debt, credit-loss provision, delinquency or other credit-quality assumptions, financing spread or margin, and segment profit.
5. Reconcile the segment-supported forecast to the consolidated forecast using:

   Consolidated Revenue = Sum of Segment Revenue + Corporate/Other/Eliminations

   Consolidated Operating Profit = Sum of Segment Operating Profit + Corporate/Other/Eliminations

6. Forecast the balance sheet at the consolidated level unless the filings provide sufficient segment balances. Separately identify finance receivables and finance debt, manufacturing receivables and debt, equipment leased to others, operating cash, and excess cash when the disclosures permit. Do not arbitrarily allocate goodwill, liabilities, equity, working capital, or other assets to segments.
7. Calculate consolidated NOPAT, NOWC, Total Net Operating Capital, FCF, Value of Operations, and Intrinsic Equity Value using the supplied textbook equations. Do not perform a separate segment DCF unless reliable segment capital, tax, reinvestment, and risk data are available and the method is approved.

Treat a reported segment as material and model it separately when it represents at least 10% of consolidated revenue or consolidated operating profit, or when it has a materially different business model, capital structure, risk profile, or economic driver. Always model a material captive-finance operation separately from industrial or equipment operations.

If comparable segment information is unavailable, use a documented consolidated fallback model. Identify the missing segment data, use available segment information only as qualitative support, expand sensitivity analysis around affected assumptions, label the limitation, and do not invent segment allocations.

---

# 10. INCOME-STATEMENT FORECAST

Create formula-linked forecasts for FY2026 through FY2028.

Forecast at least:

- Sales or revenue
- Major revenue components already present in the historical workbook
- COGS or cost of sales
- Gross profit
- SG&A
- Research and development
- Other operating items
- Operating profit
- Interest expense
- Pretax income
- Income taxes
- Net income attributable to common shareholders
- Basic and diluted EPS

Build segment revenue and operating-profit support under Section 9.1 and reconcile it to the consolidated forecast. Keep corporate items, other items, and eliminations visible rather than embedding them in an unexplained segment assumption.

Preserve company-specific terminology while mapping items consistently for comparison.

---

# 11. BALANCE-SHEET FORECAST

Create formula-linked forecasts for FY2026 through FY2028.

Forecast at least:

- Cash and Short-Term Investments
- Trade and Finance Receivables
- Inventory and Other Operating Current Assets
- PP&E and Equipment Leased to Others
- Goodwill, Intangibles, and Other Assets
- Total Assets
- Accounts Payable and Other Operating Current Liabilities
- Short-Term and Long-Term Debt
- Other Long-Term Liabilities
- Common Equity and Retained Earnings
- Treasury Stock or Repurchase Effects
- Total Liabilities and Equity

Forecast the balance sheet on a consolidated basis unless reliable segment balances are disclosed. Separately identify finance receivables and finance debt, manufacturing receivables and debt, equipment leased to others, operating cash, and excess cash when available. Do not allocate balance-sheet accounts to segments without source support and a documented method.

Do not balance the statements with an unexplained plug.

If external financing is required, use a visible cash, revolver, or debt policy and explain it.

Do not use retained earnings, goodwill, or other assets as unexplained balancing items.

---

# 12. SUPPORTING FORECAST SCHEDULES

Create visible formula-linked schedules for:

1. Working capital
2. PP&E and equipment leased to others
3. Capital expenditures and depreciation
4. Debt issuance, maturities, repayments, and interest
5. Dividends and retained earnings
6. Share repurchases, issuance, and share count
7. Cash roll-forward
8. Segment revenue and operating-profit support
9. Segment-to-consolidated revenue and operating-profit reconciliation
10. Captive-finance receivables, debt, interest, credit-loss, and profit support
11. Deere current/noncurrent and operating/financing classification schedule

Use beginning balance plus additions minus reductions equals ending balance wherever applicable.

Resolve circularity without iterative calculations unless iterative calculation is specifically approved.

## 12.1 Debt and Interest Schedule

Create separate, formula-linked debt schedules for Caterpillar and Deere covering FY2025 actual balances and FY2026 through FY2028 forecasts. Separate industrial or equipment operations from captive-finance operations wherever the companies disclose the necessary information.

For every material debt category or instrument, show the beginning balance, contractual maturity, scheduled repayment, new issuance or refinancing, other changes, ending balance, fixed or floating interest rate, industrial or captive-finance classification, current or noncurrent classification, and Form 10-K or other supporting source.

Use:

Ending Debt = Beginning Debt + New Borrowing - Repayments +/- Other Changes

Use the FY2025 Form 10-K debt-maturity tables for scheduled repayments. Do not assume that maturing debt is automatically refinanced.

Apply the approved minimum-cash and financing policy. Refinance a maturity only when forecast cash after operating requirements, capital expenditures, dividends, and approved repurchases would otherwise fall below minimum cash. Show refinancing as a separate borrowing rather than netting it against repayment.

Unless company guidance supports another policy, apply additional financing in this order:

1. Available operating cash above the minimum-cash balance
2. Existing committed credit or commercial-paper facilities
3. New long-term debt

Forecast captive-finance borrowings separately from industrial debt. Link finance debt to finance-receivable growth, liquidity requirements, disclosed funding practices, and Section 23. Do not use finance debt as an unexplained consolidated balancing item.

Calculate:

Average Debt = (Beginning Debt + Ending Debt) / 2

Interest Expense = Average Debt x Forecast Interest Rate

Use instrument-specific calculations when sufficient information is available. Calculate industrial and captive-finance interest separately before reconciling to consolidated interest expense.

Use contractual coupons for existing fixed-rate debt. For floating-rate debt and new borrowing, use a documented benchmark rate plus a company-specific credit spread no later than the Research Cutoff. Identify the benchmark, spread, source, date, and fixed or floating status.

Calibrate the method by comparing calculated FY2025 interest expense with reported interest expense. Explain differences caused by average-balance timing, finance-company presentation, issuance costs, capitalized interest, hedging, currency effects, or other disclosed items.

## 12.2 Capital-Asset Schedule

Maintain separate formula-linked schedules for property, plant, and equipment; equipment leased to others; and other material depreciable operating assets.

Use:

Ending Net Capital Assets = Beginning Net Capital Assets + Capital Expenditures - Depreciation - Net Book Value of Disposals +/- Other Changes

Identify acquisitions, foreign-currency translation, impairments, and reclassifications separately when material.

Use company capital-expenditure guidance when available. Otherwise, establish the forecast using historical capital expenditures as a percentage of revenue, disclosed capacity plans, replacement requirements, and forecast segment growth. Separate maintenance and growth capital expenditures when reliable information permits.

Use company-disclosed useful-life ranges and depreciation methods. When detailed asset vintages are unavailable, calculate and document:

Effective Depreciation Rate = Historical Depreciation / Average Depreciable Asset Balance

Apply the rate to the appropriate average forecast asset balance and test it against disclosed useful-life ranges.

Forecast disposals using company guidance or a documented three-to-five-year historical average of asset disposals relative to beginning capital assets. Do not assume zero disposals when historical disposals are material.

If asset lives, disposal details, or instrument-level interest rates are unavailable, use a representative three-to-five-year historical average or median, explain the selected period, label the assumption Analyst-Estimated, and show reasonable sensitivity. Do not invent instrument or asset details.

## 12.3 Dividends, Repurchases, and Share Schedule

Create formula-linked schedules for regular and special dividends, share repurchases, share issuance, treasury shares, retained earnings, forecast weighted-average basic and diluted shares, and valuation-date diluted shares.

Use assumptions in this order:

1. Declared dividends and completed repurchases
2. Company guidance and announced capital-allocation policy
3. Remaining board-authorized repurchase capacity
4. Representative three-to-five-year historical payout and repurchase patterns
5. Clearly labeled analyst assumptions with sensitivity analysis

Use company guidance for regular dividends when available. Otherwise, select and document the most representative historical dividend-growth rate, payout ratio, target payout policy, or dividend coverage by net income and FCF.

Calculate:

Dividend per Share in Year t = Prior-Year Dividend per Share x (1 + Dividend Growth Rate)

Common Dividends in Year t = Dividend per Share x Eligible Average Common Shares

Treat special dividends separately from regular dividends.

Do not treat an announced repurchase authorization as a commitment to spend the entire authorized amount. Forecast repurchases only after funding operating requirements, capital expenditures, scheduled debt repayments, regular dividends, and the approved minimum-cash balance. Repurchases must remain within disclosed authorization limits and the approved leverage policy.

Base repurchase spending on company guidance, completed or announced transactions, or a documented historical percentage of net income or FCF. Identify and exclude unusual historical periods when they are not representative.

Calculate:

Shares Repurchased = Repurchase Expenditure / Average Repurchase Price

The average repurchase price must be a visible, sourced market-price assumption. Do not link it to the completed DCF value when that would create circularity.

Calculate:

Ending Shares Outstanding = Beginning Shares Outstanding + Shares Issued - Shares Repurchased

Ending Treasury Shares = Beginning Treasury Shares + Shares Repurchased - Treasury Shares Reissued

Show employee compensation issuance, option exercises, acquisitions, conversions, treasury-share reissuance, and other material share changes separately.

Use forecast weighted-average basic and diluted shares for EPS. Apply the treasury-stock method or the company's disclosed dilution method to options, restricted stock, and other potentially dilutive securities.

Use valuation-date diluted shares for the primary estimated value per common share unless the instructor approves another convention. Reconcile the denominator to the FY2025 fiscal-year-end share count and dilutive securities.

Do not use a lower FY2028 forecast share count as the primary DCF denominator when future repurchases are funded with cash already included in enterprise value. Present a forecast-share scenario only as a separately labeled sensitivity with a consistent cash adjustment.

If no dividend guidance exists, use a documented three-to-five-year median payout or dividend-growth rate. If no repurchase guidance or authorization exists, use zero repurchases in the base case. If authorization exists but execution is uncertain, use historical utilization as a sensitivity rather than assuming full authorization. If dilution information is unavailable, use the latest disclosed diluted share count and label the limitation.

## 12.4 Balance-Sheet Financing and Cash Policy

Forecast every operating asset, operating liability, debt, equity, and capital-return account independently. Balance the statements through a visible cash and financing schedule. Cash may be the final formula-derived balancing output, but it must not be an unexplained plug. Do not force balance through retained earnings, goodwill, other assets, other liabilities, finance receivables, treasury stock, unidentified debt, or an arbitrary cash adjustment.

Determine a separate minimum operating-cash balance for Caterpillar and Deere using this hierarchy:

1. Company-disclosed minimum liquidity or cash target
2. Disclosed operating or industrial liquidity requirements
3. Five-year historical operating cash as a percentage of revenue
4. An analyst estimate based on the five-year 25th percentile of operating cash as a percentage of revenue

Document the source, period, exclusions, and calculation. If the analyst-estimated method is used, show sensitivity at the five-year minimum, 25th percentile, and median.

Model captive-finance cash and funding requirements separately when disclosures permit. Do not assume captive-finance liquidity can fund industrial operations unless disclosed intercompany-transfer practices support that treatment.

Calculate:

Pre-Financing Ending Cash = Beginning Cash + Operating Cash Flow + Investing Cash Flow + Scheduled Financing Cash Flow

Scheduled Financing Cash Flow includes contractual debt repayments, regular dividends, and other committed financing transactions but excludes discretionary new borrowing.

Financing Requirement = MAX(0, Minimum Cash - Pre-Financing Ending Cash)

Excess Cash = MAX(0, Pre-Financing Ending Cash - Minimum Cash)

If a financing requirement exists, apply this funding waterfall unless company disclosures support another policy:

1. Draw available committed revolving credit or commercial paper
2. Issue short-term debt within disclosed capacity
3. Issue long-term debt
4. Reduce or suspend discretionary repurchases
5. Reduce other discretionary expenditures or dividends only in an approved countercase

Show each financing action separately.

When cash exceeds the minimum requirement, apply excess funds in this order unless the approved capital-allocation policy specifies otherwise:

1. Repay revolver and commercial-paper balances
2. Fund scheduled debt maturities
3. Fund approved capital expenditures and regular dividends
4. Fund approved repurchases or optional debt reduction
5. Retain the remaining amount as excess cash

Revolver, commercial-paper, and other borrowing amounts must not exceed disclosed facility capacity. If the financing requirement exceeds available capacity and supported long-term borrowing, report a Financing Shortfall rather than forcing the balance sheet to balance.

Calculate:

Ending Cash = Pre-Financing Ending Cash + New Borrowing - Optional Debt Repayment - Additional Approved Capital Returns

Balance-Sheet Difference = Total Assets - Total Liabilities - Total Equity

The Balance-Sheet Difference must equal zero within the approved rounding tolerance because the forecast accounts and financing transactions reconcile, not because an account was overwritten.

Resolve interest-and-debt circularity using the average-debt method and an algebraic or prior-period funding calculation. Do not enable iterative calculation unless the method, convergence limit, and tolerance are documented and approved.

If reliable minimum-cash information cannot be obtained, use the five-year 25th percentile of operating cash as a percentage of revenue as the base assumption. Test the five-year minimum, 25th percentile, and median and disclose the effect on borrowing, interest expense, excess cash, FCF, and equity value.

---

# 13. RETAINED EARNINGS

**Formula:**

Ending Retained Earnings =
Beginning Retained Earnings
+ Net Income
- Dividends Declared

Repurchases reduce cash and increase treasury stock; do not reduce retained earnings unless the company's disclosed accounting treatment requires an additional allocation.
+ or - Separately Identified Adjustments

### Term Definitions

- **Beginning Retained Earnings:** Prior-year ending retained earnings.
- **Net Income:** Forecast net income under the company’s reporting convention.
- **Dividends Declared:** Dividends recognized as reducing retained earnings.
- **Separately Identified Adjustments:** Other disclosed items affecting retained earnings.

Do not use retained earnings as a balance-sheet plug.

---

# 14. NET OPERATING PROFIT AFTER TAXES

## 14.1 NOPAT

**Definition:** Net Operating Profit After Taxes represents operating profit after taxes without incorporating financing interest expense.

**Formula:**

NOPAT = EBIT × (1 - Effective Tax Rate)

### Term Definitions

- **NOPAT:** Net Operating Profit After Taxes.
- **EBIT:** Earnings Before Interest and Taxes.
- **Effective Tax Rate:** Forecast tax rate applied to operating income.

Link EBIT and the Effective Tax Rate to the forecast statements and assumptions worksheet.

---

# 15. NET OPERATING WORKING CAPITAL

## 15.1 Operating Current Assets

**Formula:**

Operating Current Assets =
Cash
+ Accounts Receivable
+ Inventories
+ Other Current Assets Specifically Justified as Operating

## 15.2 Operating Current Liabilities

**Formula:**

Operating Current Liabilities =
Accounts Payable
+ Accruals
+ Other Current Liabilities Specifically Justified as Operating

## 15.3 NOWC

**Definition:** Net Operating Working Capital represents Operating Current Assets in excess of Operating Current Liabilities.

**Formula:**

NOWC =
Operating Current Assets
- Operating Current Liabilities

Document all inclusions and exclusions.

Do not automatically use Total Current Assets minus Total Current Liabilities.

Exclude short-term investments and interest-bearing current debt.

If cash is divided between operating cash and excess cash, include only operating cash in NOWC and add only excess cash to the nonoperating-asset portion of the equity bridge. Show the classification policy and reconciliation explicitly.

## 15.4 Deere Current-Classification Policy

Because Deere's consolidated presentation may not classify every account as current or noncurrent, classify assets and liabilities using a 12-month realization or settlement rule measured from Deere's FY2025 fiscal-year-end date.

Create a visible Deere classification schedule containing, for every relevant balance-sheet account:

1. Reported account name
2. Total reported balance
3. Current portion
4. Noncurrent portion
5. Operating, financing, or nonoperating classification
6. Form 10-K statement or footnote source
7. Classification rationale

Classify as Current Assets amounts expected to be converted to cash, sold, consumed, or collected within 12 months, including inventories, trade receivables, the current portion of finance receivables, and qualifying other assets.

Classify as Current Liabilities obligations payable within 12 months, including accounts payable, accrued operating expenses, taxes payable, short-term borrowings, current maturities of long-term debt, and the current portion of other disclosed obligations.

Include short-term borrowings and current maturities of long-term debt in Current Liabilities for the Current Ratio. Exclude interest-bearing debt from Operating Current Liabilities for NOWC.

Determine the current portion of finance receivables from Deere's contractual-maturity, payment-schedule, or finance-receivable footnote disclosures. Classify the remaining balance as noncurrent. Do not classify all finance receivables as current merely because they arise from financing operations.

Apply the approved Section 37.18 policy to cash and investments. Include operating cash in NOWC under the primary textbook calculation. Treat short-term investments and separately supported excess cash as nonoperating assets, and do not count either amount twice.

Use this source hierarchy when Deere does not explicitly label a balance as current or noncurrent:

1. Explicit contractual maturity disclosed in the FY2025 Form 10-K
2. Company-disclosed current portion or payment schedule
3. A documented allocation based on disclosed historical collection or payment patterns
4. If none of the above is available, classify the amount as Unclassified; calculate reasonable lower and upper bounds and show the effect on liquidity, NOWC, FCF, and valuation

Do not invent an allocation. Reconcile every classified account using:

Current Portion + Noncurrent Portion = Reported Balance

Keep maturity classification separate from operating classification. An item may be current for liquidity analysis but financing or nonoperating for NOWC.

---

# 16. TOTAL NET OPERATING CAPITAL

**Definition:** Total Net Operating Capital represents capital invested in assets required for operating activities.

**Formula:**

Total Net Operating Capital =
NOWC
+ Operating Long-Term Assets

Document how finance receivables, equipment leased to others, goodwill, intangibles, and other long-term assets are classified.

## 16.1 Chapter 2 Operating-Capital Diagnostics

Calculate:

**ROIC:**

ROIC = NOPAT / Total Net Operating Capital

**Operating Profitability Ratio:**

Operating Profitability Ratio = NOPAT / Sales

**Capital Requirement Ratio:**

Capital Requirement Ratio = Total Net Operating Capital / Sales

Use these equations to evaluate whether the forecast terminal ROIC and reinvestment assumptions are consistent with the forecast statements and the Chapter 7 Horizon Value cross-check.

---

# 17. FREE CASH FLOW

Use the Free Cash Flow definition supplied by Ehrhardt’s Corporate Finance: A Focused Approach.

This textbook definition controls the historical analysis, forecast, DCF, and Terminal Value calculations.

Do not substitute Operating Cash Flow minus Capital Expenditures. It may be shown only as a separately labeled non-textbook comparison and must not be used in the DCF.

## 17.1 Net Investment in Operating Capital

**Formula:**

Net Investment in Operating Capital =
Total Net Operating Capital This Year
- Total Net Operating Capital Last Year

## 17.2 Free Cash Flow

**Definition:** Free Cash Flow represents operating cash flow remaining after the investment required in operating capital.

**Formula:**

FCF =
NOPAT
- Net Investment in Operating Capital

Forecast FCF for FY2026, FY2027, and FY2028.

Link every FCF component to the forecast statements and supporting schedules.

## 17.3 Alternative Textbook Formula

The textbook also expresses Free Cash Flow as:

**Formula:**

FCF =
Operating Cash Flow
- Gross Investment in Operating Capital

Where supported by sufficient data, calculate this alternative formula as a validation check.

Under the textbook framework:

**Formula:**

Operating Cash Flow =
NOPAT
+ Depreciation and Other Applicable Noncash Operating Charges

**Formula:**

Gross Investment in Operating Capital =
Gross Investment in Operating Long-Term Assets
+ Investment in Net Operating Working Capital

Do not force the primary and alternative calculations to agree by inserting an unexplained adjustment.

Investigate and document differences caused by acquisitions, disposals, foreign-currency translation, captive-finance operations, classification differences, or unavailable information.

## 17.4 Forecast Application

Calculate:

FY2026 FCF =
FY2026 NOPAT
- (FY2026 Total Net Operating Capital - FY2025 Total Net Operating Capital)

FY2027 FCF =
FY2027 NOPAT
- (FY2027 Total Net Operating Capital - FY2026 Total Net Operating Capital)

FY2028 FCF =
FY2028 NOPAT
- (FY2028 Total Net Operating Capital - FY2027 Total Net Operating Capital)

Use FY2025 Total Net Operating Capital as the beginning balance for the FY2026 calculation.

## 17.5 DCF Classification

Treat this FCF as unlevered Free Cash Flow available to all capital providers.

Discount this FCF using WACC.

Do not deduct these financing activities in the FCF calculation:

- Interest expense
- Debt principal repayments
- Dividends
- Share repurchases

Handle debt and other investor claims in the enterprise-to-equity bridge.

## 17.6 Prohibited Substitution

Do not substitute the common financial-database formula:

Cash Provided by Operating Activities
- Capital Expenditures

The database formula may be shown separately as a non-textbook comparison but must not be used in the DCF.

## 17.7 Captive-Finance Treatment

Apply the approved operating classification of finance receivables and related operating assets consistently when calculating Total Net Operating Capital.

Do not subtract finance debt inside FCF.

Address finance debt and other investor claims through the approved captive-finance valuation treatment and enterprise-to-equity bridge.

## 17.8 Textbook Source Documentation

Identify the textbook, edition, section, figure, and page when available.

If the exact page is not available from the supplied excerpt, cite the embedded textbook equation in Section 2.2 and state “Page not provided in source excerpt” rather than inventing a page number.

---

# 18. WEIGHTED AVERAGE COST OF CAPITAL

## 18.1 WACC

**Definition:** WACC is the weighted average required return on investor-supplied capital.

Obtain the WACC for each company from ValueInvesting.io using these required pages:

- **Caterpillar:** https://valueinvesting.io/CAT/valuation/wacc
- **Deere:** https://valueinvesting.io/DE/valuation/wacc

Retrieve the values displayed on the pages at the time of the analysis. Do not assume that a previously observed value remains current.

For each company, gather and record:

- Selected WACC
- Reported WACC range
- Selected Cost of Equity and reported range
- Selected Cost of Debt and reported range
- Tax Rate and reported range
- Debt-to-Equity Ratio
- Long-Term Bond Rate range
- Equity Market Risk Premium range
- Adjusted Beta range
- Additional Risk Adjustment range
- CAPM calculation details shown by the source

Record:

- WACC Value
- Website Name
- Exact URL
- Publication or Calculation Date, if available
- Access Date
- Methodology, if disclosed
- Material Limitation

## 18.2 Textbook WACC Validation

Use the embedded Chapter 5, Chapter 6, and Chapter 9 equations in Section 2.2 to validate the reported WACC methodology.

**After-Tax Cost of Debt Formula — Chapter 9:**

After-Tax Component Cost of Debt =
Pre-Tax Cost of Debt × (1 - Tax Rate)

**CAPM Formula — Chapters 6 and 9:**

Cost of Common Equity =
Risk-Free Rate
+ Beta × Market Risk Premium

**WACC Formula — Chapter 9:**

WACC =
Weight of Long-Term Debt × After-Tax Cost of Long-Term Debt
+ Weight of Short-Term Debt × After-Tax Cost of Short-Term Debt
+ Weight of Preferred Stock × Cost of Preferred Stock
+ Weight of Common Equity × Cost of Common Equity

Use the Chapter 5 bond-pricing and yield-to-maturity equations only when a debt-cost cross-check is required and reliable bond terms are available.

Reconcile the ValueInvesting.io WACC inputs to the textbook component-cost framework when the website discloses sufficient information. Do not backsolve or invent undisclosed weights or component costs.

Do not invent WACC.

Do not use a WACC without naming ValueInvesting.io and linking the applicable company page.

Record the exact access date. If the page does not provide a publication or calculation date, state “Not provided by source” rather than inventing a date.

Use the selected WACC displayed by ValueInvesting.io as the base-case WACC unless the student expressly approves a different value. If a different value is used, retain the ValueInvesting.io value as a comparison and explain the reason for the override.

If credible sources report materially different values, show the alternatives, explain the difference, and request approval of the base-case value.

---

# 19. PERPETUAL GROWTH RATE

**Definition:** The perpetual growth rate is the expected long-term annual growth rate of Free Cash Flow after the explicit forecast period.

Calculate and select a separate rate for Caterpillar and Deere using the same methodology.

## 19.1 Macroeconomic Growth Ceiling

Obtain:

- The Federal Reserve’s current long-run inflation objective
- The latest available Congressional Budget Office projection of long-run real GDP growth

Use official Federal Reserve and CBO sources. Starting references are:

- Federal Reserve Statement on Longer-Run Goals and Monetary Policy Strategy: https://www.federalreserve.gov/monetarypolicy/files/FOMC_LongerRunGoals.pdf
- CBO Long-Term Budget Outlook: https://www.cbo.gov/publication/61270

Confirm that the sources remain current when the analysis is performed. Record the exact URL, publication date, access date, and values used.

**Formula:**

Macroeconomic Growth Ceiling =
(1 + Long-Run Inflation Rate)
× (1 + Long-Run Real GDP Growth Rate)
- 1

## 19.2 Company-Specific Sustainable Growth

Use normalized terminal-period values rather than an unusually high or low cyclical year.

**Formula:**

Terminal Reinvestment Rate =
Net Investment in Operating Capital / NOPAT

**Formula:**

Sustainable Company Growth =
Normalized Terminal ROIC × Terminal Reinvestment Rate

Explain how Terminal ROIC and the Terminal Reinvestment Rate were normalized.

The embedded Chapter 9 equations in Section 2.2 also provide this equity-growth relationship:

**Formula:**

Equity Sustainable Growth =
Retention Rate × ROE
= (1 - Payout Rate) × ROE

Use the Chapter 9 equation as a dividend-growth or equity-growth cross-check. Do not substitute Retention Rate × ROE for terminal FCF growth unless it is reconciled to the operating-growth relationship based on ROIC and reinvestment.

## 19.3 Perpetual-Growth Selection Rule

Calculate:

g = Minimum of:

1. Macroeconomic Growth Ceiling
2. Sustainable Company Growth
3. WACC minus 2.0 percentage points

Round the selected rate to the nearest 0.25 percentage point.

Do not use a base-case perpetual growth rate above 3.0% without specific long-term evidence and student approval.

If the calculated rate is negative or otherwise economically unreasonable, do not replace it silently. Investigate the underlying assumptions, explain the result, and request approval of any adjustment.

The selected rate must always satisfy:

g < WACC

## 19.4 Company-Specific Evaluation

Evaluate separately for Caterpillar and Deere:

- Company and industry maturity
- Industry cyclicality
- Long-term end-market growth
- Market-share stability
- Pricing power
- Capital intensity
- Sustainable ROIC
- Required reinvestment
- Captive-finance exposure

Do not automatically assign the same perpetual growth rate to both companies.

## 19.5 Approval and Sensitivity Analysis

Present the calculated rate, supporting evidence, and recommended rate to the student for approval before completing the DCF.

Disclose whether the rate was selected by the student or recommended by AI.

Do not imply that an AI-recommended rate was independently selected by the student.

Create the perpetual-growth sensitivity analysis required by Section 28 using the base rate plus and minus 1.0 percentage point in 0.5-percentage-point increments.

Exclude every combination where g is greater than or equal to WACC.

---

# 20. HUMAN-DECISION CHECKPOINT

Before completing the DCF, present recommended values and sources for review:

- Caterpillar and Deere FY2025 fiscal-year-end valuation dates, primary Information-Availability Cutoffs, and the October 7, 2026, 11:59 p.m. Eastern Time Research Cutoff
- Caterpillar and Deere WACC values retrieved from the required ValueInvesting.io pages
- Caterpillar and Deere Perpetual Growth Rates calculated under Section 19
- Recommendation rule established in Section 26 or an instructor-supplied replacement rule
- Base-Case Assumptions
- Countercase Assumptions
- DCF Share-Count Convention
- Captive-Finance Valuation Treatment
- Operating-cash versus excess-cash classification and reconciliation
- Balance-Sheet Financing Policy

Apply every prompt-authorized default without pausing for approval. Record the decision as Prompt-Authorized Default when the prompt fixes the treatment, or AI-Recommended—Pending Student Review when judgment remains within a prompt-defined method or range. Complete the workbook, DCF, report, and presentation materials unless the Section 38 Hard-Stop Rule applies.

Use INPUT REQUIRED only when the Section 38 Hard-Stop Rule applies. A pending approval may make the affected conclusion Provisional, but it does not otherwise prevent completion.

Do not silently select a material valuation assumption.

---

# 21. NONCONSTANT-GROWTH DCF VALUATION

Perform a nonconstant-growth DCF for each company.

Use the Chapter 1, Chapter 4, and Chapter 7 textbook equations as the controlling present-value framework.

**Value of Operations Formula — Chapters 1 and 7:**

Value of Operations =
Sum from t = 1 through infinity of
FCF at Time t / (1 + WACC)^t

Anchor each DCF at the applicable company’s FY2025 fiscal-year-end valuation date.

Treat the forecast years as:

- FY2026 = Year 1
- FY2027 = Year 2
- FY2028 = Year 3

Do not apply a common calendar valuation date unless the full valuation is rolled forward using appropriate stub-period discounting and updated balance-sheet values.

## 21.1 Year 4 Free Cash Flow

**Formula:**

Year 4 FCF = Year 3 FCF × (1 + g)

Use a separately modeled steady-state Year 4 only if clearly explained and approved.

## 21.2 Terminal Value

**Formula:**

Terminal Value at End of Year 3 =
Year 4 FCF / (WACC - g)

## 21.3 Present Value of Forecast Free Cash Flow

**Formula:**

PV of Year t FCF =
Year t FCF / (1 + WACC)^t

## 21.4 Present Value of Terminal Value

**Formula:**

PV of Terminal Value =
Terminal Value at End of Year 3 / (1 + WACC)^3

## 21.5 Estimated Value of Operations

**Formula:**

Estimated Value of Operations =
PV of Year 1 FCF
+ PV of Year 2 FCF
+ PV of Year 3 FCF
+ PV of Terminal Value

Use end-of-year discounting unless a different convention is approved and documented.

Under the required fiscal-year-end convention, discount FY2026 as Year 1, FY2027 as Year 2, FY2028 as Year 3, and Terminal Value from the end of FY2028.

## 21.6 Chapter 7 Horizon-Value Cross-Check

Use the Chapter 7 equation as an independent terminal-value consistency check:

Horizon Value at Time T =
FCF at Time T × (1 + Long-Term Growth Rate)
/ (WACC - Long-Term Growth Rate)

which is equivalent to:

Horizon Value at Time T =
FCF at Time T + 1
/ (WACC - Long-Term Growth Rate)

Where the required inputs are available, also calculate:

Value of Operations at Horizon Year T =
Operating Capital at T
× [1 + (((1 + g) × ROIC at T - WACC) / (WACC - g))]

Investigate and explain a material difference between the FCF-based Horizon Value and the Operating Capital/ROIC cross-check. Do not force the results to agree.

---

# 22. ENTERPRISE-TO-EQUITY VALUE BRIDGE

Create a visible bridge from Estimated Value of Operations to Estimated Common Equity Value.

Use nonoperating assets, debt, other investor claims, and share information measured as of the same FY2025 fiscal-year-end valuation date used for the applicable company’s DCF.

At minimum, evaluate:

- Excess cash not included in NOWC and short-term investments
- Interest-bearing debt
- Preferred stock
- Noncontrolling interests
- Lease obligations
- Pension and postemployment obligations
- Other investor claims

**General Formula:**

Estimated Common Equity Value =
Estimated Value of Operations
+ Nonoperating Assets
- Debt and Other Investor Claims

**Chapter 7 Textbook Bridge:**

Total Intrinsic Entity Value =
Value of Operations
+ Value of Nonoperating Assets

Intrinsic Value of Equity =
Total Intrinsic Entity Value
- Preferred Stock
- Debt

Use the Chapter 7 bridge as the controlling minimum calculation. Show noncontrolling interests, lease obligations, pension and postemployment obligations, and other material investor claims as separately identified extensions when applicable.

Add only excess cash that was excluded from NOWC. Do not add operating cash a second time.

Do not automatically include or exclude a material item without documenting the treatment.

---

# 23. CAPTIVE-FINANCE TREATMENT

Caterpillar and Deere operate material captive-finance businesses.

Finance receivables and finance debt require special treatment because finance debt supports revenue-producing finance assets.

Apply one consistent method to both companies.

Before selecting a valuation method, separately forecast the captive-finance operation where disclosed data allow, including finance revenue, finance receivables, finance interest expense, finance debt, credit-loss provision, delinquency or other credit-quality assumptions, financing spread or margin, and segment profit.

Do not combine finance debt with manufacturing debt without a visible reconciliation. Do not subtract finance debt in the equity bridge without consistently valuing the supported finance assets and earnings.

Choose and document:

1. Segment-based sum-of-the-parts valuation when reliable segment data are available; or
2. Simplified consolidated textbook treatment when segment data are insufficient.

If the simplified method produces an economically unreasonable value, do not hide the result.

Show the effect of the chosen treatment and identify the limitation.

---

# 24. ESTIMATED VALUE PER COMMON SHARE

**Formula:**

Estimated Value per Common Share =
Estimated Common Equity Value / Approved Share Count

State whether the denominator is:

- Valuation-date shares
- Fiscal-year-end shares
- Basic shares
- Diluted shares
- Forecast diluted shares

Use forecast diluted shares for forecast EPS.

Use the applicable company’s FY2025 fiscal-year-end share count for DCF value per share unless a different convention is expressly approved and the entire valuation is adjusted consistently.

Do not mix conventions without disclosure.

---

# 25. MARKET-PRICE COMPARISON

Obtain actual unadjusted closing prices for Caterpillar and Deere from the same reliable source.

Use each company’s actual FY2025 fiscal-year-end date as its primary valuation and market-price date.

If a fiscal-year-end date is not a trading day, use the closing price from the nearest prior trading day and disclose the actual date used.

Record:

- Company and Ticker
- Valuation Date
- Trading Date Used
- Actual Closing Price
- Source Name and Exact URL
- Access Date
- Adjusted or Unadjusted Convention

Do not compare intrinsic value with a price from an undisclosed date.

Record the actual analysis-preparation date separately from the fixed Research Cutoff. Do not use information published after October 7, 2026, at 11:59 p.m. Eastern Time even if the analysis is completed later.

Identify material information published after the applicable FY2025 fiscal-year-end date. Do not imply that subsequently published information was available to investors on the valuation date.

Disclose that Caterpillar and Deere use different valuation and market-price dates because their fiscal years end on different dates.

A supplemental comparison using both companies’ prices on one common date may be provided for context. Do not use the supplemental prices for the formal Buy, Hold, or Sell recommendations unless both intrinsic values are consistently rolled forward to the common date using appropriate stub-period discounting and updated equity-bridge values.

Do not combine a fiscal-year-end DCF with current cash, debt, shares, or market prices without a consistent roll-forward.

---

# 26. BUY, HOLD, OR SELL RECOMMENDATION

**Dollar Upside or Downside:**

Estimated Value per Share - Actual Market Price

**Percentage Upside or Downside:**

(Estimated Value per Share - Actual Market Price) / Actual Market Price

Establish the recommendation rule before viewing the completed valuation results.

Apply the same thresholds to Caterpillar and Deere.

Use the unrounded Percentage Upside or Downside result:

- **Buy:** Percentage Upside is greater than or equal to +10%.
- **Hold:** Percentage Upside is greater than -10% and less than +10%.
- **Sell:** Percentage Upside is less than or equal to -10%.

Do not classify a recommendation using a rounded percentage if the unrounded result would produce a different category.

Do not change the thresholds after viewing the valuation results.

## 26.1 Base-Case and Countercase Treatment

The base-case valuation determines the formal Buy, Hold, or Sell recommendation.

Calculate a separate recommendation under the countercase using the same thresholds.

Do not replace the base-case recommendation with the countercase recommendation without clearly identifying and explaining the override.

## 26.2 Recommendation Confidence

Assign:

- **High Confidence:** Base case and countercase produce the same recommendation.
- **Moderate Confidence:** One case produces Hold and the other produces Buy or Sell.
- **Low Confidence:** One case produces Buy and the other produces Sell.
- **Provisional:** A material unresolved modeling limitation could change the recommendation.

## 26.3 Required Recommendation Table

For each company, show:

- Base-Case Intrinsic Value per Share
- Countercase Intrinsic Value per Share
- Market Price per Share
- Base-Case Dollar Upside or Downside
- Base-Case Percentage Upside or Downside
- Base-Case Recommendation
- Countercase Percentage Upside or Downside
- Countercase Recommendation
- Recommendation Confidence
- Three Principal Supporting Reasons
- Three Principal Risks
- Material Valuation Limitations

## 26.4 Override Rule

An analyst may override the formula-based recommendation only when:

1. The original formula-based recommendation is shown.
2. The override is explicitly labeled.
3. The reason is supported by identified evidence.
4. The effect of the relevant limitation is quantified when possible.
5. The student approves the override.

Do not silently override the formula-based recommendation.

## 26.5 Instructor-Supplied Rule

If the instructor supplies different thresholds, use the instructor’s rule, document the change, establish it before viewing the completed valuation results, and apply it consistently to both companies.

Do not issue a recommendation without applying the disclosed rule.

---

# 27. CHALLENGE AT LEAST THREE AI ASSUMPTIONS

Complete and lock the base-case assumptions, recommendation thresholds, and valuation results before constructing the counter-position. Do not revise the base case after observing countercase results unless the revision is documented as a correction.

Construct a coherent counter-position for each company that challenges the base recommendation:

- If the base case is Buy, construct a downside countercase.
- If the base case is Sell, construct an upside countercase.
- If the base case is Hold, construct both a reasonable upside and downside case.

Use one-at-a-time sensitivity testing to identify the assumptions with the greatest effect on intrinsic value. Challenge at least three primary AI-generated assumptions. Three to five assumptions are recommended for a focused analysis, but additional material assumptions may be challenged when they are supported and clearly explained. Prioritize assumptions with the greatest valuation effect, highest estimation uncertainty, weakest source support, or greatest departure from historical performance. Include at least one operating assumption and at least one valuation or risk assumption.

Eligible operating assumptions include segment or consolidated revenue growth, operating or EBIT margin, finance-company margin or credit losses, working capital, capital expenditures, depreciation, terminal-year ROIC, and other material forecast drivers.

Eligible valuation assumptions include WACC, perpetual growth, excess-cash classification, captive-finance treatment, other investor claims, and the approved share-count convention.

Determine countercase bounds using this hierarchy:

1. Company guidance range
2. Company-disclosed scenario or risk information
3. Credible external forecast range
4. Five-year historical 25th and 75th percentiles
5. Standardized fallback shocks

If no supported range exists, use these transparent starting points in the direction that challenges the base recommendation:

- Revenue growth: plus or minus 2.0 percentage points
- Operating margin: plus or minus 150 basis points
- Working capital as a percentage of revenue: plus or minus 100 basis points
- Capital expenditures as a percentage of revenue: plus or minus 100 basis points
- WACC: plus or minus 1.0 percentage point
- Perpetual growth: plus or minus 0.5 percentage point

Adjust a fallback shock only when company guidance, historical range, or economic feasibility supports a different value.

Countercase assumptions must be economically coherent. For example, do not combine declining revenue with unsupported margin expansion. Explain the relationships among volume, pricing, margins, working capital, capital expenditures, credit losses, and financing.

Keep unchanged assumptions linked to the base case.

For every challenged assumption, show:

- Assumption name
- Base-case value
- Countercase value
- Absolute and percentage change
- Direction of challenge
- Affected forecast years
- Selection method
- Source or rationale
- Effect on FCF
- Effect on Intrinsic Value per Share
- Effect on Percentage Upside or Downside
- Effect on recommendation and confidence

Do not make arbitrary changes solely to force a different recommendation. If the recommendation does not change, explain why it remains in the same category.

## 27.1 Making Sense of Numbers — Required Countercase Workbook Output

Treat the completed and locked base case as the default AI-assisted analysis. Challenge the default analysis rather than silently replacing it. Create either a combined `Countercase` worksheet with clearly separated Caterpillar and Deere sections or separate `CAT Countercase` and `DE Countercase` worksheets.

For each company, include an assumption-challenge table containing:

- Assumption name
- Base-case value
- Countercase value
- Absolute change
- Percentage or basis-point change, as applicable
- Reason the default assumption is being challenged
- Source, historical range, company guidance, external forecast, or fallback method supporting the countercase value
- Affected forecast years and financial-statement lines
- Effect on annual FCF
- Effect on Intrinsic Value per Share
- Effect on Percentage Upside or Downside
- Effect on recommendation and confidence

Also include a countercase-results table showing Base-Case and Countercase Enterprise Value, Equity Value, Intrinsic Value per Share, valuation-date Market Price, Dollar Upside or Downside, Percentage Upside or Downside, recommendation, and recommendation confidence. Calculate the change between the base case and countercase for every applicable output.

Use the same formulas, valuation date, market price, diluted-share convention, recommendation thresholds, and accounting classifications in the base case and countercase. Change only the identified challenged assumptions and assumptions that must change mechanically to keep the countercase economically coherent. Keep all other assumptions formula-linked to the locked base case.

## 27.2 Making Sense of Numbers — Required Report Interpretation

In the PDF report, explain why each challenged assumption in the default AI-assisted analysis may be too optimistic, too conservative, weakly supported, or unusually uncertain. Identify the challenged assumption with the largest effect on value and explain the financial mechanism through which it changes revenue, margin, operating capital, FCF, Terminal Value, or the enterprise-to-equity bridge.

State whether the countercase changes the Buy, Hold, or Sell classification. If it changes, explain which assumptions caused the change and whether the student accepts the countercase as the more persuasive final position. If it does not change, explain why the recommendation remains stable, how the margin of safety changes, and whether recommendation confidence should be reduced.

Present the counter-position required by the assignment even when the student's final opinion agrees with the base case. Clearly label the counter-position as an analytical stress test unless the student expressly adopts it as the final recommendation. Identify at least one break-even or reverse-stress value at which the recommendation changes and distinguish that value from the expected forecast.

Do not calculate a probability-weighted valuation unless scenario probabilities have a documented source or receive student approval.

---

# 28. DCF SENSITIVITY ANALYSIS

Create a formula-driven 7-by-5 WACC and perpetual-growth sensitivity matrix for each company.

Use these seven WACC rows:

Base WACC + {-1.5%, -1.0%, -0.5%, 0.0%, +0.5%, +1.0%, +1.5%}

Use these five perpetual-growth columns:

Base g + {-1.0%, -0.5%, 0.0%, +0.5%, +1.0%}

Every valid cell must satisfy g < WACC. Mark combinations where g is greater than or equal to WACC as Not Meaningful rather than calculating a value.

For every valid cell, show Intrinsic Value per Share, Percentage Upside or Downside using the approved market price, and the resulting Buy, Hold, or Sell classification under Section 26.

Create a separate one-way sensitivity table for each of the three most important challenged operating assumptions. Use at least five values centered on the base assumption and show Intrinsic Value per Share at each value.

Identify the WACC, perpetual-growth rate, or major operating assumption at which the recommendation changes category. Label this result Reverse Stress or Break-Even, not the expected forecast.

Use the same market price and recommendation thresholds in the base case, countercase, matrices, operating sensitivities, and break-even analysis.

---

# 29. COMPARATIVE FUTURE TRAJECTORY

Write one or two focused paragraphs comparing Caterpillar and Deere over FY2026 through FY2028.

Address:

- Revenue and margin direction
- ROIC and operating-capital efficiency
- Free Cash Flow trajectory
- Leverage and interest coverage
- Captive-finance exposure
- Intrinsic-value gap
- Principal risks
- Stronger risk-adjusted outlook

Tie every conclusion to forecast or valuation output.

Do not use unsupported general opinion.

---

# 30. WORKBOOK STRUCTURE

Extend rather than replace the Assignment 1 workbook.

Preserve all 17 existing worksheets.

Add these worksheets or clearly equivalent sections:

1. Forecast Summary
2. Forecast Assumptions
3. CAT Forecast
4. CAT DCF
5. DE Forecast
6. DE DCF
7. Countercase
8. DCF Sensitivity
9. Forecast Checks
10. Prompt Log
11. Textbook Equations
12. Segment Forecast Support
13. Segment Reconciliation
14. DE Current Classification
15. Debt and Interest Schedules
16. Capital-Asset Schedules
17. Dividends, Repurchases, and Shares
18. Cash and Financing Waterfall
19. Source Log
20. Formula Guide
21. Student Verification
22. Independent Checks
23. Oral-Defense Questions
24. Decision Log

Avoid unnecessary duplicates.

Maintain one authoritative set of assumptions and one formula-driven forecast build for each company.

## 30.1 Excel Formatting and Financial-Model Standards

Apply these standards consistently across the workbook.

### Cell-Type Conventions

Use:

- Blue font for editable hardcoded inputs and assumptions
- Black font for formulas calculated within the same worksheet
- Green font for formulas linked from another worksheet in the workbook
- Red font for links to an external workbook
- Dark-red fill with white text for formula errors or failed checks

Do not rely on color alone. Use labels, legends, and cell comments so the workbook remains understandable when printed or viewed by someone with color-vision limitations. Include a visible formatting legend on the Forecast Summary or Forecast Assumptions worksheet.

### Historical and Forecast Periods

- Present years chronologically from left to right.
- Label historical years with `A`, such as `FY2025A`.
- Label forecast years with `E`, such as `FY2026E`.
- Use a clear vertical border between historical and forecast periods.
- Use light-gray shading for historical columns and light-blue shading for forecast columns.
- Identify base case, countercase, and sensitivity results separately.

### Number Formats

Use these formats consistently:

| Data Type | Excel Format |
|---|---|
| USD millions | `#,##0.0;(#,##0.0);-` |
| Whole dollars | `$#,##0;($#,##0);-` |
| Per-share amounts | `$0.00;($0.00);-` |
| Percentages | `0.0%;(0.0%);-` |
| Ratios and multiples | `0.00x` |
| Share counts in millions | `#,##0.0` |
| Dates | `mmm d, yyyy` |
| Fiscal years | `FY2025A` or `FY2026E` |

Use parentheses for negative values and a dash for zero. Do not display meaningless precision. State the applicable units at the top of every worksheet and major table.

### Worksheet Layout

Every analytical worksheet must show the worksheet title, company and ticker, units, historical and forecast periods, applicable valuation or information-cutoff date, source or source-reference column, and notes or assumption-rationale column when needed.

Use bold section headings, single underlines for subtotals, double underlines for final totals, indentation for supporting line items, consistent row order between CAT and Deere, and frozen panes that preserve year headings and account labels.

Avoid merged cells in calculation areas. Use Center Across Selection for presentation headings when appropriate.

### Formula Standards

- Use one authoritative assumption cell for each input.
- Link formulas to assumption cells instead of repeating hardcoded values.
- Keep formulas consistent across forecast years.
- Do not embed unexplained constants in formulas.
- Document necessary constants such as 365 days or tax conventions.
- Avoid unnecessary `OFFSET`, `INDIRECT`, and other volatile functions.
- Do not use `IFERROR` to hide unexplained model errors.
- Avoid circular references unless specifically approved and documented.
- Do not mix hardcoded inputs and calculations in the same formula.
- Use parentheses to make calculation order clear.
- Create supporting schedules when a formula becomes difficult to audit.

### Input Controls

- Apply data validation to categorical selections and bounded assumptions.
- Clearly identify required inputs.
- Add comments or notes explaining material assumptions.
- Unlock editable input cells and lock formula cells if worksheet protection is used.
- Do not password-protect the workbook unless required.
- Display permitted ranges for WACC, perpetual growth, margins, and other bounded assumptions.

### Sources and Documentation

For every material historical value or external assumption, provide a human-readable source name, exact URL, publication date, measurement date, access date, filing page or section, and link to the Source Log. Add a comment when a classification or normalization decision is material. Do not store sources only in cell comments.

### Check and Status Formatting

Use explicit statuses:

- `PASS` with green fill
- `FAIL` with red fill
- `WARNING` or `REQUIRES REVIEW` with yellow fill
- `NOT APPLICABLE` with gray fill

Formula checks must use numeric tolerances rather than visual inspection.

### Charts and Tables

- Use consistent colors for CAT and Deere throughout the workbook.
- Use separate styles for historical and forecast data.
- Label axes, units, periods, and data series.
- Avoid three-dimensional charts and unnecessary decorative effects.
- Show source notes below externally derived charts.
- Ensure charts remain readable when printed or exported to PDF.
- Do not rely on color alone to communicate a data distinction.

### Workbook Navigation

- Order worksheets logically from summary to supporting detail.
- Use consistent worksheet abbreviations.
- Add hyperlinks from Forecast Summary to major worksheets and return links from supporting schedules.
- Use worksheet-tab colors by function for summary and outputs, assumptions and sources, historical statements, forecast statements, DCF and sensitivities, and checks and documentation.
- Use clear worksheet names; tab colors may supplement but not replace names.

### Printing and PDF Export

- Define print areas for every presentation worksheet.
- Use landscape orientation for wide financial statements.
- Fit tables to one page wide without making text unreadable.
- Repeat row and column headings on multipage output.
- Include worksheet name, company, page number, and file date in headers or footers.
- Verify that no cells display `#####`, clipped text, hidden totals, or broken page layouts.

### Prohibited Practices

Do not hide material rows, columns, or worksheets without disclosure; use white font to conceal values; use unexplained balancing plugs; hardcode calculated outputs; use inconsistent formulas across forecast years; mix dollars, thousands, and millions without explicit conversion; replace errors with blanks; leave broken external links; or use decorative formatting that reduces readability.

Do not present rounded values that produce a different recommendation from the underlying unrounded calculation.

---

# 31. EXCEL FORMULA REQUIREMENT

Use Excel formulas for every derived forecast and valuation result.

Formula-link at least:

- Revenue, expenses, EBIT, taxes, Net Income, and EPS
- Working-capital accounts
- PP&E, leased equipment, debt, interest, retained earnings, cash, and shares
- NOPAT, NOWC, Total Net Operating Capital, and FCF
- Terminal Value and present values
- Equity Value and Intrinsic Value per Share
- Upside or Downside
- Sensitivity Tables
- Forecast Checks

Do not hardcode an output that can be calculated from another workbook cell.

---

# 32. FORECAST CHECKS WORKSHEET

Create a terminal Forecast Checks worksheet that does not feed any forecast or valuation result.

For each company and year, verify:

1. Total Assets minus the sum of Total Liabilities and Total Equity equals zero.
2. Retained Earnings reconciles.
3. Beginning Cash plus forecast cash-flow movements equals Ending Cash.
4. Debt roll-forward reconciles.
5. PP&E and leased-equipment roll-forwards reconcile.
6. Depreciation is plausible relative to the depreciable base.
7. Shares reconcile after repurchases and issuance.
8. EPS equals common net income divided by diluted shares.
9. Tax expense reconciles to pretax income and the forecast tax rate.
10. Operating capital and FCF tie to the forecast statements.
11. No formula errors or unintended circular references exist.
12. Perpetual growth is below WACC.
13. Terminal Value uses Year 4 FCF and is discounted from Year 3.
14. The enterprise-to-equity bridge reconciles.
15. Per-share value uses the approved share-count convention.
16. The valuation date matches the applicable FY2025 balance-sheet date.
17. The primary market price comes from the valuation date or nearest prior trading day.
18. The equity bridge uses cash, investments, debt, other claims, and shares measured at the valuation date.
19. FY2026, FY2027, and FY2028 are discounted as Years 1, 2, and 3.
20. Terminal Value is measured and discounted from the end of FY2028.
21. Information published after the valuation date is identified and disclosed.
22. No current market price is compared with a historical intrinsic value without a consistent roll-forward.
23. The recommendation thresholds were established before viewing the completed valuation results.
24. The same recommendation thresholds are applied to Caterpillar and Deere.
25. Recommendations use unrounded Percentage Upside or Downside results.
26. Base-case and countercase recommendations are calculated separately.
27. Recommendation confidence is assigned under Section 26, and any override is explicitly identified and approved.
28. NOPAT equals EBIT multiplied by one minus the Effective Tax Rate.
29. Total Net Operating Capital equals NOWC plus Operating Long-Term Assets.
30. Net Investment in Operating Capital equals the annual change in Total Net Operating Capital.
31. FY2025 supplies the beginning Total Net Operating Capital balance for FY2026 FCF.
32. Each forecast FCF is linked to the forecast statements and supporting schedules.
33. The same textbook FCF definition is applied to Caterpillar and Deere and to historical and forecast periods.
34. The DCF and Terminal Value use the textbook operating-capital FCF.
35. Interest, debt repayments, dividends, and share repurchases are excluded from FCF.
36. Finance debt is not deducted inside FCF.
37. Differences between the primary and alternative textbook FCF calculations are explained rather than concealed.
38. Every applicable Chapter 1 through Chapter 10 equation is mapped in the Textbook Equations worksheet.
39. Chapter 3 ratios used as forecast drivers match the supplied textbook equations or have an approved mapping difference.
40. Cash included in NOWC is not added again as a nonoperating asset.
41. Any excess-cash amount is separately identified, supported, and added only once in the equity bridge.
42. ValueInvesting.io WACC inputs are reconciled to the Chapter 9 WACC framework when sufficient source detail is available.
43. Cost of Equity is consistent with the Chapters 6 and 9 CAPM framework when sufficient inputs are available.
44. The Chapter 7 FCF-based Horizon Value is compared with the Operating Capital/ROIC cross-check when sufficient inputs are available.
45. Total Intrinsic Entity Value and Intrinsic Value of Equity follow the Chapter 7 bridge, with all additional investor claims separately disclosed.
46. Historical segment revenue and operating-profit totals reconcile to reported consolidated amounts or disclosed differences.
47. Forecast segment revenue reconciles to consolidated revenue, including corporate, other, and elimination items.
48. Forecast segment operating profit reconciles to consolidated operating profit, including corporate, other, and elimination items.
49. Segment definitions are comparable across the historical and forecast periods, or changes and company recasts are explicitly documented.
50. Every segment meeting the 10% materiality rule, and every materially distinct captive-finance operation, is separately supported.
51. Captive-finance revenue, receivables, debt, interest, credit losses, credit quality, and profit reconcile to available company disclosures.
52. No unsupported segment-level balance sheet or segment DCF has been created.
53. Consolidated FCF ties to the consolidated forecast statements after the segment-supported revenue and operating-profit build.
54. Every material segment assumption has a source or a clearly labeled analyst rationale.
55. Every relevant Deere balance-sheet account is assigned a current portion, noncurrent portion, and operating, financing, or nonoperating classification, or is explicitly marked Unclassified.
56. Each Deere current and noncurrent allocation follows the Section 15.4 source hierarchy and has a Form 10-K statement or footnote source.
57. For every Deere account, Current Portion plus Noncurrent Portion equals the reported balance.
58. Deere short-term borrowings and current debt maturities are included in Current Liabilities for liquidity ratios but excluded from Operating Current Liabilities for NOWC.
59. Deere finance receivables are divided by disclosed maturity rather than automatically classified as entirely current.
60. Deere operating cash, excess cash, and short-term investments follow Section 37.18 and are not double-counted.
61. Any Unclassified Deere amount has supported lower and upper bounds, and its effect on liquidity, NOWC, FCF, and valuation is disclosed.
62. Deere's derived Current Ratio and related liquidity measures are compared with StockAnalysis.com, with differences explained by date, aggregation, finance-receivable treatment, debt classification, or source methodology.
63. Each material debt category reconciles from beginning to ending balance using scheduled repayments, new borrowing, and separately identified other changes.
64. Scheduled repayments agree with the applicable FY2025 Form 10-K contractual-maturity table.
65. Refinancing and new borrowing follow the approved minimum-cash and financing hierarchy and are not netted against scheduled repayment.
66. Industrial and captive-finance debt, interest rates, and interest expense remain separately identifiable before consolidation.
67. Forecast interest expense is based on average debt balances and documented rates and reconciles to the income statement.
68. Existing fixed-rate debt uses contractual coupons, while floating-rate and new debt use a dated benchmark plus supported company credit spread.
69. The FY2025 calculated-interest calibration to reported interest expense is documented and all material differences are explained.
70. PP&E, equipment leased to others, and other material depreciable assets reconcile from beginning to ending balances.
71. Capital expenditures are consistent with company guidance or a documented historical and operating-driver method.
72. Forecast depreciation is supported by disclosed useful lives or a documented effective depreciation rate.
73. Material asset disposals are forecast from guidance or a documented historical method rather than assumed to be zero.
74. Debt, interest, depreciation, capital expenditures, cash, and FCF are linked across the statements and schedules without an unexplained plug.
75. Every Analyst-Estimated debt-rate, asset-life, depreciation, or disposal assumption has a stated historical basis and sensitivity range.
76. Dividends trace to declared amounts, company policy, or a documented historical method and special dividends remain separately identified.
77. Forecast repurchases occur only after operating requirements, capital expenditures, debt maturities, regular dividends, and minimum cash are funded.
78. Repurchase spending does not exceed remaining authorization or violate the approved leverage policy.
79. Repurchased shares equal repurchase expenditure divided by the visible average repurchase-price assumption without circular reference to DCF value.
80. Ending shares outstanding reconcile to beginning shares, issuance, and repurchases, and treasury shares reconcile separately.
81. Forecast basic and diluted EPS use the appropriate weighted-average share counts and disclosed dilution method.
82. The primary intrinsic value per share uses the approved valuation-date diluted-share denominator reconciled to FY2025 disclosures.
83. Future repurchase cash and a reduced forecast share denominator are not double-counted in the primary DCF value per share.
84. Dividends and repurchases are excluded from operating FCF and reconcile to the cash, equity, and retained-earnings schedules.
85. Pre-Financing Ending Cash reconciles to beginning cash and operating, investing, and scheduled financing cash flows.
86. Financing Requirement and Excess Cash follow the Section 12.4 formulas and cannot both be positive in the same company-year.
87. Financing draws and optional repayments follow the approved funding and excess-cash waterfalls.
88. Revolver, commercial-paper, and other borrowing remain within disclosed facility capacity.
89. Ending cash meets the approved minimum or a Financing Shortfall is explicitly reported.
90. Industrial and captive-finance cash and liquidity remain separately identifiable unless supported intercompany transfers are documented.
91. Ending cash, debt, retained earnings, treasury stock, and other financing accounts reconcile to their supporting schedules.
92. Total Assets minus Total Liabilities minus Total Equity equals zero within tolerance without a prohibited balancing plug.
93. Interest-and-debt circularity is resolved using the approved non-iterative method or a documented and approved iterative method.
94. Any analyst-estimated minimum-cash policy includes the required minimum, 25th-percentile, and median sensitivity effects on borrowing, interest, excess cash, FCF, and equity value.
95. Base-case assumptions, recommendation thresholds, and valuation results were locked before countercase construction.
96. The counter-position direction challenges the base recommendation and a Hold base includes both reasonable upside and downside cases.
97. At least three material assumptions are challenged, including at least one operating and one valuation or risk assumption; three to five are recommended, but additional supported assumptions are permitted.
98. Challenged assumptions were selected through one-at-a-time valuation sensitivity, uncertainty, source weakness, or historical departure.
99. Countercase bounds follow the approved source hierarchy or documented standardized fallback shocks.
100. Countercase assumptions are economically coherent and every unchanged assumption remains linked to the base case.
101. Each company has a formula-driven 7-by-5 WACC/g matrix with invalid g greater than or equal to WACC combinations marked Not Meaningful.
102. Each of the three most important challenged operating assumptions has a one-way sensitivity table with at least five values centered on the base case.
103. Base, countercase, and sensitivity outputs use the same market price and recommendation thresholds.
104. Recommendation break-even or reverse-stress values are identified and labeled as non-expected scenarios.
105. No probability-weighted valuation is shown without sourced or student-approved scenario probabilities.
106. Every material historical amount, forecast assumption, valuation input, and external claim appears in the Source Log.
107. Every source records publication or filing date, data measurement date, access date, exact URL, and page, note, table, or section reference.
108. Each source is assigned a hierarchy level and classified as a historical fact, company guidance, third-party forecast, historical calibration, or analyst judgment.
109. Every source is flagged as pre-valuation or post-valuation, and post-valuation information is restricted under Section 8.1.
110. FY2025 Form 10-K information is used after the valuation date only to establish FY2025 historical facts unless a separate post-valuation case is labeled.
111. Historical facts are not supported solely by aggregators, AI-generated text, search snippets, anonymous posts, or unsourced summaries.
112. Conflicting values are recorded and reconciled under Section 8.3 rather than silently selected.
113. Fiscal periods, currencies, units, accounting bases, segment scope, finance classification, discontinued operations, and restatement status are normalized.
114. Every material analyst judgment includes a rationale, historical calculation, and sensitivity range.
115. No information published after October 7, 2026, at 11:59 p.m. Eastern Time is used.
116. The report contains 12 to 15 pages of main content, with excluded front matter, references, and appendices identified correctly.
117. The report uses the required page size, margins, minimum fonts, page numbering, heading hierarchy, and unit labels.
118. APA 7 references, working hyperlinks, table and chart source notes, SEC locations, and workbook references are complete.
119. Every required report section and visual is present, readable, and consistent with the workbook.
120. The presentation contains 10 to 12 content slides in 16:9 format with readable text and analytical sources on every slide.
121. The PPTX presentation and PDF speaker script are structured to support a later 10-to-15-minute student-recorded presentation; no video file is generated by the LLM.
122. The presentation and speaker script explain formulas, assumptions, recommendations, at least three challenged AI assumptions, and recommendation-change factors rather than merely reading tables.
123. The speaker script includes slide number, timing, narrative, workbook or report reference, source reference, and anticipated question.
124. The Excel workbook, PPTX presentation, PDF speaker script, and PDF report use the required filenames or document an approved substitute.
125. The fallback 100-point rubric is applied only when no instructor rubric is supplied.
126. Every instructor-supplied override to length, format, citation, slide, speaker-script, or grading requirements is documented.
127. All deliverable files open successfully and contain no clipped, overlapping, unreadable, or broken content.
128. The workbook and report contain a complete AI-use disclosure with tasks, assumptions, corrections, verification, and limitations.
129. Source-reported, formula-derived, AI-recommended, student-selected, student-approved, and unresolved items are visibly distinguished.
130. The Prompt Log is chronological and preserves every user-entered prompt, follow-up instruction, and user-visible command verbatim with disposition, correction, and verification fields.
131. AI-generated text is not cited as evidence for a financial fact, forecast input, market price, WACC, or company statement.
132. The Formula Guide covers every required formula with an equation, explanation, inputs, workbook references, example, interpretation, error risk, and textbook reference.
133. The Student Verification worksheet contains the student's name, completion date, and Passed, Failed, or Requires Review status for every required check.
134. Independent calculation checks cover both companies and record original result, independent result, difference, tolerance, and resolution.
135. At least 15 oral-defense questions include reasoning-based student-answer notes covering all required subjects.
136. The student reflection is one substantive paragraph addressing what the student learned, which forecasting or DCF work became difficult to follow, at least one AI weakness or error, and how the final analysis was verified; no fixed word count applies unless the instructor specifies one.
137. Credentials, access tokens, passwords, and unnecessary personal information are excluded, and every necessary redaction is marked.
138. The student can explain the analysis without relying on the AI transcript.
139. Every instructor academic-integrity or AI-disclosure override is documented.
140. Every Section 38 decision appears in the Decision Log with a selected treatment, status, rationale, source or formula, and approval status.
141. Prompt-authorized defaults were applied without unnecessary execution pauses.
142. Every AI-Recommended—Pending Student Review item identifies its valuation effect and whether it makes the recommendation Provisional.
143. INPUT REQUIRED and Hard Stop—Required Information Missing are used only when a Section 38.2 condition applies.
144. No hard stop was declared solely because express student approval was unavailable for a prompt-defined default.
145. Every actual hard stop identifies the unavailable source or value, rejected alternatives, affected calculations, and required resolution.
146. Formula-derived recommendations are not mislabeled as AI-generated; unapproved assumptions and provisional effects are labeled separately.
147. Every worksheet identifies its company, units, periods, and applicable valuation or information-cutoff date.
148. Historical, forecast, base-case, countercase, and sensitivity columns follow the Section 30.1 labels, borders, and shading conventions.
149. Hardcoded inputs, same-sheet formulas, cross-sheet formulas, and external-workbook links follow the required font-color convention and remain understandable without color.
150. Monetary amounts, percentages, ratios, per-share values, shares, dates, negative values, and zeros use the required number formats and appropriate precision.
151. Formula patterns are consistent across forecast years and contain no hidden hardcodes, unexplained constants, concealed errors, or unnecessary volatile functions.
152. Every material input traces visibly to the Source Log and is not documented only in a cell comment.
153. Every formula check displays PASS, FAIL, WARNING, REQUIRES REVIEW, or NOT APPLICABLE and uses the approved numeric tolerance.
154. Workbook navigation links, frozen panes, worksheet names, tab colors, print areas, repeating headings, headers, and footers follow Section 30.1.
155. Charts and tables identify units, periods, series, forecast status, and sources and remain readable without three-dimensional effects or color-only distinctions.
156. No worksheet contains unexplained hidden content, white-font concealment, broken external links, `#####`, clipped cells, hidden totals, or unreadable print output.
157. The locked base case is identified as the default AI-assisted analysis and remains unchanged except for documented corrections.
158. Each company includes the required assumption-challenge and countercase-results tables with base, countercase, and change columns.
159. Countercase calculations use the same valuation date, market price, share convention, recommendation thresholds, and accounting classifications as the base case.
160. The report explains why the default assumptions were challenged, identifies the most valuation-sensitive assumption, states whether the recommendation changes, and distinguishes the analytical counter-position from the student's final recommendation.

Use a tolerance of USD 0.1 million for statement checks unless another tolerance is justified.

Use zero tolerance for logical conditions.

## 32.1 Correction and Retesting Protocol

After completing the Forecast Checks worksheet, investigate every FAIL or WARNING. Correct any formula, classification, linkage, assumption application, reconciliation, or other model error caused by the AI. For each correction, document the original error, root cause, correction made, affected statements or valuation outputs, and revised result in the Forecast Checks worksheet and Prompt Log.

Rerun every check affected directly or indirectly by the correction. Repeat the correction-and-retesting process until each check displays PASS, NOT APPLICABLE, or REQUIRES REVIEW.

Use REQUIRES REVIEW only when resolution depends on unavailable information or an unresolved student or instructor decision. For every REQUIRES REVIEW result, identify the unresolved issue, affected calculations and deliverables, estimated valuation or recommendation effect when quantifiable, available alternatives, and action required for resolution.

Do not deliver the final workbook while any correctable FAIL or WARNING remains. Do not change a formula, classification, assumption, or reported amount merely to force a check to pass. Preserve the original value and correction history in the audit trail, and disclose any unresolved limitation in the workbook, report, presentation, and speaker script when it affects those deliverables.

---

# 33. ANALYST-STYLE PDF REPORT

Create a professionally formatted PDF report with human-readable source links.

Use 12 to 15 pages of main report content, excluding the cover, table of contents, references, Source Log, prompt appendix, and detailed calculation appendices.

Use U.S. Letter portrait pages, margins of at least 0.5 inch, body text of at least 10 points, and table or chart text of at least 8 points. Number every page except the cover. Use a consistent heading hierarchy and identify every unit as dollars, millions, percentages, or per-share amounts.

Include:

1. Executive Summary and Recommendations
2. Methodology and Valuation Date
3. Caterpillar Historical Context, Forecast, DCF, Recommendation, and Risks
4. Deere Historical Context, Forecast, DCF, Recommendation, and Risks
5. Comparative Future Trajectory
6. Countercase and Sensitivity Analysis
7. Forecast Integrity Checks
8. Limitations, Including Captive-Finance Treatment
9. Reflection Paragraph
10. Sources
11. Appendix Containing the Complete Chronological History of Every User-Entered AI Prompt, Follow-Up Instruction, and Command

Use this suggested main-report page budget:

- Executive Summary: 1 page
- Methodology and Valuation Conventions: 1 to 2 pages
- Caterpillar Analysis: 2 to 3 pages
- Deere Analysis: 2 to 3 pages
- Comparative Outlook: 1 to 2 pages
- Countercase and Sensitivity: 2 pages
- Checks, Limitations, and Reflection: 1 to 2 pages

Include compact tables and charts for:

- Historical and forecast revenue
- EBIT margin
- Free Cash Flow
- DCF bridge
- Intrinsic value versus market price
- WACC and perpetual-growth sensitivity

Keep reported, forecast, and analyst-adjusted figures visually distinct.

Do not rely on color alone. Use consistent labels, shading, legends, or line styles to distinguish historical actuals, forecasts, analyst adjustments, base case, and countercase.

Use APA 7th edition for the reference list and author-date citations where practical. Place a concise source note below every externally sourced table or chart. For online sources, provide the author or organization, title, publication or filing date, measurement date when different, access date, and exact working hyperlink. For SEC filings, include the company, filing type, filing date, accession or document link, and applicable page, note, table, or section. For workbook-derived results, cite the worksheet and principal cell or table range.

The Reflection must be one substantive paragraph explaining what the student learned and which part of the forecasting or DCF process became difficult to follow because of the AI's work. It must also identify at least one AI weakness or error and explain how the final analysis was verified. No fixed word count applies unless the instructor specifies one. It must be written or expressly approved by the student and must not be presented as independent student writing if generated entirely by AI.

Verify that the PDF contains no clipped headings, clipped text, overlapping objects, unreadable charts, or broken links.

---

# 34. FUND-MANAGER PRESENTATION AND SPEAKER-SCRIPT SUPPORT

Prepare a PPTX presentation and matching PDF speaker script structured to support a later 10-to-15-minute student-recorded presentation. Do not generate, record, upload, or validate a video file; video production will occur separately after these deliverables are complete.

Recommended structure:

- 0:00-1:00 — Recommendation and valuation conclusion
- 1:00-3:00 — Historical context and key ratio findings
- 3:00-6:00 — Caterpillar forecast, DCF, recommendation, and risks
- 6:00-9:00 — Deere forecast, DCF, recommendation, and risks
- 9:00-11:00 — Comparison and countercase
- 11:00-13:00 — Sensitivity, limitations, and recommendation-change triggers
- 13:00-15:00 — Conclusion and anticipated questions

Prepare 10 to 12 content slides, excluding an optional title slide and references slide. Use widescreen 16:9 layout, body text of at least 24 points where practical, and no more than one principal message per slide.

Use this slide sequence, combining adjacent subjects when using fewer than 12 content slides:

1. Investment Recommendations
2. Valuation Framework and Dates
3. Historical Financial-Health Comparison
4. Caterpillar Forecast
5. Caterpillar Valuation and Risks
6. Deere Forecast
7. Deere Valuation and Risks
8. Comparative Outlook
9. Countercase Results
10. Sensitivity and Break-Even Results
11. Limitations and Forecast Checks
12. Final Recommendation and Questions

Identify the supporting source or workbook section on every slide.

Use evidence rather than promotional language.

Design the PPTX presentation and PDF speaker script so the later student narration can explain the formulas and recommendations, discuss at least three challenged AI assumptions, and identify at least one factor that could change each recommendation. The script must support interpretation rather than merely reading tables.

For each slide, the speaker script must include the slide number, estimated duration, spoken narrative, workbook or report reference, source reference, and one anticipated instructor question.

---

# 35. REQUIRED DELIVERABLES

Produce:

1. `CAT_vs_DE_Assignment_2.xlsx` containing historical actuals, assumptions, three-year forecasts, DCF valuations, countercases, sensitivities, checks, sources, and prompt log.
2. `CAT_vs_DE_Presentation.pptx`.
3. `CAT_vs_DE_Presentation_Speaker_Script.pdf`.
4. `CAT_vs_DE_Financial_Analysis_Report.pdf`.

If the submission platform does not accept a specified format, document the substitute used.

Do not generate an MP4 video, PDF export of the slide deck, DOCX speaker script, or completion memo unless the user later requests it.

## 35.1 Fallback Grading Rubric

If the instructor does not supply a grading rubric, use this 100-point rubric:

| Category | Points |
|---|---:|
| Historical data, classifications, and source integrity | 15 |
| Forecast assumptions and statement integration | 20 |
| FCF, WACC, DCF, and equity bridge | 20 |
| Countercase, sensitivity, and break-even analysis | 10 |
| Recommendations and comparative judgment | 10 |
| Workbook formulas, schedules, and validation checks | 10 |
| Report organization, citations, and visual quality | 5 |
| Presentation and speaker-script clarity | 5 |
| AI transparency, prompt log, and reflection | 5 |
| **Total** | **100** |

Any instructor-supplied rubric or submission requirement supersedes this fallback. Document every override.

---

# 36. TRANSPARENCY AND NON-FABRICATION RULE

Do not invent or silently estimate:

- Historical values
- WACC or perpetual-growth rates
- Market prices or share counts
- Debt balances
- Forecast assumptions
- Source dates or URLs
- Company guidance or segment information
- Recommendation thresholds

When judgment is required:

1. State the decision.
2. State whether it was selected by the student or recommended by AI.
3. Explain the rationale.
4. Cite supporting evidence.
5. Show the valuation effect when material.

When information is unavailable, state what is missing, why it matters, what additional source or criterion is needed, and whether work can continue without it.

## 36.1 AI Disclosure and Student Understanding Controls

AI output is assistance, not a financial source or substitute for student judgment. Include an AI-use disclosure in the workbook and report stating the AI platform and model when known, usage dates, tasks performed, affected files or sections, AI-recommended assumptions, student-selected or modified assumptions, AI errors identified, student corrections, sources independently checked, calculations independently verified, and remaining limitations.

Use labels that distinguish Source-Reported, Formula-Derived, AI-Recommended, Student-Selected, Student-Approved AI Recommendation, and Unresolved Limitation. Do not cite AI-generated text as evidence for a financial fact, forecast input, market price, WACC, or company statement.

Create a chronological Prompt Log containing every user-entered prompt, every follow-up instruction, and every user-visible command used to create or revise the work, whether or not it appears material to the final result. For each entry, record the sequential number, date and time, AI platform or model when known, verbatim prompt, instruction, or command, purpose, affected file or section, response summary, accepted/modified/rejected status, student correction, verification performed, verification source or formula, and resulting deliverable version.

Do not include inaccessible platform-internal instructions, credentials, access tokens, passwords, or unnecessary personal information. Clearly mark any required redaction.

Include the complete chronological Prompt Log verbatim in the PDF report appendix, including every user-entered prompt, follow-up instruction, and user-visible command, together with its resulting change, acceptance status, correction, and verification. The appendix is excluded from the main-report page limit. Do not move the prompt history to a separate file unless the instructor or submission system expressly permits it; if permitted, identify and cross-reference the separate appendix from the PDF report.

Create a student-facing Formula Guide covering the major financial ratios, NOPAT, NOWC, Total Net Operating Capital, Net Investment in Operating Capital, FCF, Cost of Equity, After-Tax Cost of Debt, WACC, present value of forecast FCF, Terminal or Horizon Value, enterprise-to-equity bridge, Intrinsic Value per Share, and Percentage Upside or Downside. For each formula, provide the equation, plain-language purpose, input definitions, workbook cells or ranges, one numerical example, interpretation, common error or double-counting risk, and applicable textbook chapter or equation.

Create a Student Verification worksheet with the student's name, completion date, and Passed, Failed, or Requires Review status for each item. Require confirmation that the student reviewed material sources, historical amounts, forecast assumptions, AI-generated assumptions, one independently recalculated forecast year, WACC, Terminal Value, enterprise-to-equity bridge, share denominator, captive-finance treatment, base and countercases, recommendation thresholds, cross-deliverable agreement, unresolved limitations, and the ability to explain the analysis without the AI transcript.

Document independent checks of at least one historical ratio per company, one forecast income-statement year per company, one NOWC and FCF calculation per company, WACC, Terminal Value, enterprise-to-equity bridge, Intrinsic Value per Share, and base-case recommendation classification. Record the original result, independently calculated result, difference, tolerance, and resolution.

Prepare at least 15 anticipated oral-defense questions with concise student-answer notes covering forecast reasonableness, valuation dates, information cutoffs, textbook FCF, NOWC, operating versus excess cash, captive finance, WACC, perpetual growth, Terminal Value, enterprise-to-equity bridge, diluted shares, value sensitivity, countercase logic, and recommendation-change factors. The notes must explain reasoning rather than repeat formulas.

Any instructor academic-integrity, AI-disclosure, prompt-retention, or oral-defense requirement supersedes this section. Document the original default and the instructor-approved replacement.

---

# 37. INFORMATION-GAP REPORT

The Assignment 2 instructions leave material modeling decisions unspecified.

For every gap, report the insufficient information, why it matters, and the recommended additional criterion.

## 37.1 WACC

- **Information Now Specified:** ValueInvesting.io is the required source. Use https://valueinvesting.io/CAT/valuation/wacc for Caterpillar and https://valueinvesting.io/DE/valuation/wacc for Deere.
- **Textbook Validation Now Specified:** Use the Chapter 9 after-tax debt-cost and WACC equations and the Chapters 6 and 9 CAPM equation to validate the source methodology. Use Chapter 5 bond equations only for an optional debt-cost cross-check when reliable bond data are available.
- **Information Still Required:** The current displayed WACC values, access date, any source-provided calculation date, and student approval must be captured when the analysis is performed because the website values may change.
- **Why It Matters:** WACC affects every discounted FCF and Terminal Value.
- **Recommendation:** Record the selected WACC, displayed range, Cost of Equity, Cost of Debt, Tax Rate, Debt-to-Equity Ratio, principal CAPM inputs, exact URL, access date, and any methodology disclosed by ValueInvesting.io. State “Not provided by source” for an unavailable calculation date.

## 37.2 Perpetual Growth Rate

- **Information Now Specified:** Section 19 establishes a common selection method using a macroeconomic ceiling, company-specific sustainable growth, a two-percentage-point minimum spread below WACC, a 3.0% base-case ceiling absent stronger evidence, and required sensitivity analysis.
- **Textbook Cross-Checks Now Specified:** Use Chapter 7’s Horizon Value and Operating Capital/ROIC equations to test terminal-value consistency. Use Chapter 9’s Retention Rate × ROE equation only as an equity or dividend-growth cross-check, not as an automatic substitute for terminal FCF growth.
- **Information Still Required:** Obtain the current Federal Reserve long-run inflation objective, the latest CBO long-run real GDP growth projection, normalized Terminal ROIC, Terminal Reinvestment Rate, and student approval for each selected rate.
- **Why It Matters:** Small changes in perpetual growth can materially change Terminal Value.
- **Recommendation:** Apply the Section 19 formulas separately to Caterpillar and Deere, document every source and normalization decision, disclose whether the rate was student-selected or AI-recommended, and exclude every sensitivity combination where g is greater than or equal to WACC.

## 37.3 Valuation Date

- **Information Now Specified:** Use each company’s actual FY2025 fiscal-year-end date as its DCF valuation date. Do not force Caterpillar and Deere to use the same date because their fiscal years end on different dates.
- **Market-Price Convention:** Use the unadjusted closing share price on the applicable fiscal-year-end date or the nearest prior trading day. Record the valuation date, actual trading date, closing price, source, exact URL, and access date.
- **Balance-Sheet Convention:** Use cash, short-term investments, debt, preferred stock, noncontrolling interests, other investor claims, and shares measured as of the same FY2025 fiscal-year-end date.
- **Forecast and Discounting Convention:** Treat FY2026 as Year 1, FY2027 as Year 2, FY2028 as Year 3, and discount Terminal Value from the end of FY2028.
- **Information Cutoff:** Record the date on which the analysis is performed and disclose any material information published after the applicable FY2025 fiscal-year-end date. Do not imply that later information was available to investors on the valuation date.
- **Comparative Limitation:** Caterpillar and Deere will use different valuation and price dates. Disclose this limitation in the workbook and PDF report.
- **Supplemental Common-Date Comparison:** A common-date price comparison may be provided for context, but it must not determine the formal recommendation unless both intrinsic values are consistently rolled forward to that common date.
- **Why It Matters:** The valuation date determines the applicable market price, equity-bridge balances, share count, forecast starting point, discount periods, and whether the analysis incorporates later information.
- **Required Validation:** Confirm that the valuation date matches the balance-sheet date, the market price comes from the valuation date or nearest prior trading day, the equity bridge uses valuation-date balances, FY2026 is discounted as Year 1, Terminal Value is discounted from the end of FY2028, and later information is disclosed.

## 37.4 Recommendation Rule

- **Information Now Specified:** Establish the rule before viewing the completed valuation results and apply the same thresholds to Caterpillar and Deere. Buy applies when unrounded Percentage Upside is greater than or equal to +10%; Hold applies when it is greater than -10% and less than +10%; Sell applies when it is less than or equal to -10%.
- **Base-Case Rule:** The base-case valuation determines the formal recommendation. Calculate the countercase recommendation separately using the same thresholds.
- **Confidence Rule:** Assign High Confidence when both cases produce the same recommendation, Moderate Confidence when one case produces Hold and the other Buy or Sell, Low Confidence when one case produces Buy and the other Sell, and Provisional when an unresolved modeling limitation could change the result.
- **Rounding Rule:** Classify the recommendation using the unrounded Percentage Upside or Downside result.
- **Override Rule:** Show the formula-based recommendation, label the override, provide supporting evidence, quantify the effect when possible, and obtain student approval. Do not silently override the formula-based result.
- **Instructor Rule:** If the instructor supplies different thresholds, document and establish them before viewing the completed valuations and apply them consistently to both companies.
- **Why It Matters:** Predetermined thresholds reduce outcome bias and make the recommendations consistent, reproducible, and auditable.

## 37.5 Free Cash Flow Definition

- **Information Now Specified:** Use Ehrhardt’s textbook definition: Free Cash Flow equals NOPAT minus Net Investment in Operating Capital.
- **Net Investment Formula:** Net Investment in Operating Capital equals Current-Year Total Net Operating Capital minus Previous-Year Total Net Operating Capital.
- **Alternative Textbook Formula:** Free Cash Flow also equals Operating Cash Flow minus Gross Investment in Operating Capital. Use this form as a validation check when sufficient data are available.
- **Forecast Application:** Calculate FY2026 through FY2028 FCF from forecast NOPAT and the annual change in Total Net Operating Capital. Use FY2025 Total Net Operating Capital as the beginning balance for FY2026.
- **DCF Classification:** Treat the result as unlevered FCF available to all capital providers and discount it using WACC.
- **Financing Treatment:** Do not deduct interest, debt repayments, dividends, or share repurchases inside FCF. Address debt and other investor claims in the enterprise-to-equity bridge.
- **Captive-Finance Treatment:** Include finance receivables and approved related operating assets consistently in Total Net Operating Capital. Do not deduct finance debt inside FCF.
- **Prohibited Substitution:** Do not substitute Cash Provided by Operating Activities minus Capital Expenditures. It may be presented only as a separately labeled non-textbook comparison.
- **Source Documentation:** Cite the supplied textbook formula. Record the edition, section, figure, and page when available; otherwise state that the page was not provided in the source excerpt.
- **Why It Matters:** Operating Cash Flow minus Capital Expenditures, FCFE, and the textbook operating-capital FCF are not interchangeable. The controlling definition must remain consistent with WACC, enterprise value, and the equity bridge.

## 37.6 Enterprise-to-Equity Bridge

- **Information Now Specified:** Apply the Chapter 7 equations: Total Intrinsic Entity Value equals Value of Operations plus Value of Nonoperating Assets; Intrinsic Value of Equity equals Total Intrinsic Entity Value minus Preferred Stock minus Debt.
- **Required Extensions:** Separately evaluate noncontrolling interests, lease obligations, pension and postemployment obligations, and other material investor claims. Include or exclude each item explicitly and explain the treatment.
- **Cash Reconciliation:** Add only excess cash that was excluded from NOWC. Do not add operating cash included in Chapter 2 NOWC a second time.
- **Why It Matters:** Cash, debt, leases, preferred stock, NCI, pensions, and other claims can materially change equity value.
- **Required Validation:** Confirm that Value of Operations, nonoperating assets, preferred stock, debt, other claims, and common-equity value reconcile without double-counting cash or captive-finance balances.

## 37.7 Captive Finance

- **Insufficient Information:** No consolidated or segment valuation method is specified.
- **Why It Matters:** Subtracting finance debt without valuing finance assets can distort equity value.
- **Textbook Limitation:** The supplied Chapter 7 bridge does not specify how to value captive-finance operations. Do not treat the textbook’s generic debt subtraction as authority to subtract finance debt without consistently valuing finance receivables and finance operations.
- **Recommendation:** Prefer sum-of-the-parts when reliable data exist; otherwise disclose the simplified treatment, reconcile finance assets and debt, quantify the effect when possible, and label the result Provisional if the treatment could change the recommendation.

## 37.8 Forecast Scope and Method

- **Information Now Specified:** Sections 8 through 12 establish the source hierarchy, forecast assumptions, financial statements, and supporting schedules. The Textbook Equations worksheet maps each applicable Chapter 1 through Chapter 10 equation to its workbook implementation.
- **Information Still Required:** Company-specific forecast inputs, current sources, and student approval of material analyst judgments must be gathered when the forecast is prepared.
- **Why It Matters:** Cash, debt, retained earnings, and FCF cannot be audited consistently without formula-linked schedules and documented assumptions.
- **Required Validation:** Confirm that every material forecast output traces to a visible assumption, source, statement line, supporting schedule, and applicable textbook equation.

## 37.9 Forecast Granularity

- **Information Now Specified:** Section 9.1 requires a hybrid segment-supported, consolidated model. Material reported segments are forecast separately for revenue and operating profit; consolidated statements, operating capital, FCF, and DCF remain the authoritative valuation build.
- **Materiality Rule:** Model a reported segment separately when it represents at least 10% of consolidated revenue or operating profit, or when its business model, capital structure, risk profile, or economic driver is materially different. A material captive-finance operation is always modeled separately.
- **Information Required:** Obtain the applicable FY2025 segment structure and up to five comparable historical years of segment revenue and profit, including company recasts, corporate items, eliminations, backlog or orders, dealer inventory, and available finance-portfolio and credit-quality data.
- **Consolidated Fallback:** If comparable segment data are insufficient, use a documented consolidated model, identify the missing data, use segment information only as qualitative support, expand sensitivity analysis, and do not fabricate segment allocations.
- **Required Validation:** Reconcile historical and forecast segment revenue and operating profit to consolidated totals; keep corporate items and eliminations visible; verify comparable segment definitions; reconcile captive-finance data; prohibit unsupported segment balance sheets; and confirm consolidated FCF ties to the consolidated forecast statements.

## 37.10 Deere Current Classifications

- **Information Now Specified:** Apply the Section 15.4 12-month realization or settlement rule from Deere's FY2025 fiscal-year-end date. Replace undocumented current-asset and current-liability proxies with a sourced classification schedule; retain the previous proxies only as a labeled comparison case.
- **Required Classification Schedule:** For every relevant Deere balance-sheet account, show the reported balance, current portion, noncurrent portion, operating/financing/nonoperating classification, Form 10-K statement or footnote source, and rationale.
- **Current Assets:** Include amounts expected to be converted to cash, sold, consumed, or collected within 12 months, including inventories, trade receivables, the current portion of finance receivables, and qualifying other assets.
- **Current Liabilities:** Include obligations payable within 12 months, including accounts payable, accrued operating expenses, taxes payable, short-term borrowings, current maturities of long-term debt, and current portions of other disclosed obligations.
- **Liquidity versus NOWC:** Include short-term borrowings and current debt maturities in Current Liabilities for the Current Ratio, but exclude interest-bearing debt from Operating Current Liabilities for NOWC. Keep maturity classification separate from operating classification.
- **Finance Receivables:** Determine the current portion from contractual-maturity, payment-schedule, or finance-receivable footnote disclosures. Do not classify all finance receivables as current merely because they arise from financing operations.
- **Cash and Investments:** Apply Section 37.18. Include operating cash in NOWC; treat short-term investments and separately supported excess cash as nonoperating; and do not double-count either amount.
- **Source Hierarchy:** Use, in order, an explicit contractual maturity, a company-disclosed current portion or payment schedule, or a documented allocation based on disclosed historical collection or payment patterns.
- **Fallback:** If the source hierarchy does not support an allocation, mark the amount Unclassified rather than inventing a split. Calculate reasonable lower and upper bounds and show the effect on liquidity, NOWC, FCF, and valuation.
- **Required Reconciliation:** For every account, confirm that Current Portion plus Noncurrent Portion equals the reported balance and that all derived totals trace to Deere's statements and footnotes.
- **External Validation:** Compare the derived Current Ratio and related liquidity measures with StockAnalysis.com and explain differences caused by fiscal-year dates, account aggregation, finance-receivable treatment, debt classification, or vendor methodology.

## 37.11 Debt, Interest, and Capital Assets

- **Information Now Specified:** Sections 12.1 and 12.2 require separate, formula-linked debt, interest, and capital-asset schedules for FY2025 actual balances and FY2026 through FY2028 forecasts. Separate industrial or equipment operations from captive-finance operations where disclosures permit.
- **Debt Roll-Forward:** For every material debt category, show beginning debt, contractual maturity, repayment, new borrowing or refinancing, other changes, ending debt, interest-rate terms, operating classification, maturity classification, and source. Use Ending Debt equals Beginning Debt plus New Borrowing minus Repayments plus or minus Other Changes.
- **Maturity and Refinancing Rule:** Use the FY2025 Form 10-K contractual-maturity tables. Do not assume automatic refinancing. Refinance only when the approved cash forecast would otherwise fall below minimum cash, and show repayment and refinancing separately.
- **Financing Hierarchy:** Unless company guidance supports another policy, use operating cash above minimum cash first, committed credit or commercial-paper facilities second, and new long-term debt third.
- **Captive-Finance Debt:** Forecast finance debt separately from industrial debt and link it to finance-receivable growth, liquidity requirements, disclosed funding practices, and Section 23. Do not use finance debt as an unexplained consolidated plug.
- **Interest Method:** Calculate interest from average beginning and ending debt. Use contractual coupons for existing fixed-rate debt and a documented benchmark plus company-specific credit spread for floating-rate and new borrowing. Identify the rate source, date, benchmark, spread, and fixed or floating status.
- **Interest Calibration:** Compare calculated FY2025 interest with reported interest and explain material differences caused by timing, finance-company presentation, issuance costs, capitalized interest, hedging, currency, or other disclosed items.
- **Capital-Asset Roll-Forward:** Separately forecast PP&E, equipment leased to others, and other material depreciable assets using Ending Net Capital Assets equals Beginning Net Capital Assets plus Capital Expenditures minus Depreciation minus Net Book Value of Disposals plus or minus Other Changes.
- **Capital Expenditures:** Use company guidance when available. Otherwise use a documented method based on historical capital expenditures relative to revenue, capacity plans, replacement needs, and forecast segment growth. Separate maintenance and growth capital expenditures when reliable data permit.
- **Depreciation and Useful Lives:** Use disclosed useful-life ranges and depreciation methods. If asset vintages are unavailable, use a documented effective depreciation rate calculated from historical depreciation divided by the average depreciable-asset balance and test it against disclosed lives.
- **Disposals:** Use company guidance or a documented three-to-five-year historical average of disposals relative to beginning capital assets. Do not assume zero disposals when they are historically material.
- **Fallback:** When detailed rates, asset lives, or disposal information is unavailable, use a representative three-to-five-year historical average or median, explain the period, label the assumption Analyst-Estimated, show sensitivity, and do not invent details.
- **Required Linkages:** Reconcile the schedules to interest expense, pretax income, current and long-term debt, financing cash flows, capital expenditures, depreciation, PP&E, leased equipment, Total Net Operating Capital, cash, and FCF.
- **Required Validation:** Confirm that debt and capital assets roll forward, repayments match contractual maturities, new borrowing follows the approved policy, interest reconciles, depreciation is reasonable, and no unexplained plug balances debt, interest, capital assets, cash, or FCF.

## 37.12 Dividends, Repurchases, and Shares

- **Information Now Specified:** Section 12.3 requires formula-linked schedules for regular and special dividends, repurchases, issuance, treasury shares, retained earnings, weighted-average EPS shares, and valuation-date diluted shares.
- **Source Hierarchy:** Use declared dividends and completed repurchases first, company guidance and capital-allocation policy second, remaining authorization third, representative three-to-five-year history fourth, and labeled analyst assumptions with sensitivity last.
- **Dividend Policy:** Use company guidance when available. Otherwise use a documented dividend-growth, payout-ratio, target-payout, or coverage method. Calculate dividends from dividend per share and eligible average common shares; identify special dividends separately.
- **Repurchase Policy:** Do not equate authorization with execution. Forecast repurchases only after operating requirements, capital expenditures, debt maturities, regular dividends, and minimum cash are funded, and keep spending within authorization and leverage limits.
- **Repurchase Price:** Calculate shares repurchased from repurchase expenditure divided by a visible, sourced average repurchase price. Do not use completed DCF value as the assumed price when that creates circularity.
- **Share Roll-Forward:** Reconcile ending shares to beginning shares plus issuance minus repurchases. Reconcile treasury shares separately and identify compensation issuance, option exercises, acquisitions, conversions, and reissuance.
- **EPS Convention:** Use forecast weighted-average basic and diluted shares for EPS and apply the treasury-stock method or the company's disclosed dilution method.
- **DCF Convention:** Use valuation-date diluted shares for the primary estimated value per common share unless the instructor approves another convention. Reconcile the denominator to FY2025 fiscal-year-end shares and disclosed dilutive securities.
- **No Double Counting:** Do not combine cash-funded future repurchases with a reduced FY2028 share denominator in the primary DCF. A forecast-share case is permitted only as a labeled sensitivity with a consistent cash adjustment.
- **Fallback:** Without dividend guidance, use a documented three-to-five-year median payout or dividend-growth rate. Without repurchase guidance or authorization, use zero repurchases in the base case. Treat uncertain authorization utilization as a sensitivity. If dilution data are unavailable, use the latest disclosed diluted share count and label the limitation.
- **Required Validation:** Reconcile shares, treasury stock, retained earnings, and cash; verify authorization and minimum cash; confirm EPS and DCF denominators; exclude dividends and repurchases from operating FCF; and verify that repurchases are not double-counted in per-share value.

## 37.13 Balance-Sheet Plug

- **Information Now Specified:** Section 12.4 requires every operating, debt, equity, and capital-return account to be forecast independently and the statements to balance through a visible cash and financing schedule. Cash may be the final formula-derived output, but it may not be an unexplained plug.
- **Minimum-Cash Rule:** Determine separate company minimums from disclosed targets, disclosed industrial liquidity requirements, five-year historical operating cash relative to revenue, or, as the final fallback, the five-year 25th percentile. Document the source and show sensitivity when an analyst estimate is used.
- **Captive-Finance Liquidity:** Keep captive-finance cash and funding separate from industrial operations unless disclosed intercompany-transfer practices support consolidation of available liquidity.
- **Pre-Financing Cash:** Calculate Pre-Financing Ending Cash from beginning cash plus operating, investing, and scheduled financing cash flows. Scheduled financing includes contractual repayments and committed distributions but excludes discretionary new borrowing.
- **Funding Requirement:** Calculate Financing Requirement as the positive difference between Minimum Cash and Pre-Financing Ending Cash. Calculate Excess Cash as the positive difference between Pre-Financing Ending Cash and Minimum Cash.
- **Funding Waterfall:** Use committed revolving credit or commercial paper first, supported short-term debt second, long-term debt third, reduced discretionary repurchases fourth, and reductions of other discretionary spending or dividends only in an approved countercase.
- **Excess-Cash Waterfall:** Repay revolver and commercial paper first, fund scheduled maturities second, approved capital expenditures and regular dividends third, approved repurchases or optional debt reduction fourth, and retain any remainder as excess cash.
- **Capacity Constraint:** Do not exceed disclosed borrowing capacity. If available capacity and supported long-term borrowing cannot satisfy the requirement, report a Financing Shortfall instead of forcing balance.
- **Circularity Rule:** Resolve debt-and-interest circularity using the average-debt method and an algebraic or prior-period funding calculation. Iterative calculation requires documented methodology, convergence limit, tolerance, and approval.
- **Prohibited Plugs:** Do not force balance through retained earnings, goodwill, other assets, other liabilities, finance receivables, treasury stock, unidentified debt, or an arbitrary cash adjustment.
- **Required Validation:** Reconcile cash, debt, retained earnings, treasury stock, financing capacity, and both waterfalls; confirm minimum cash or report a shortfall; keep industrial and finance liquidity identifiable; and verify that Total Assets minus Total Liabilities minus Total Equity equals zero without a prohibited plug.
- **Fallback Sensitivity:** If minimum cash is not disclosed, use the five-year 25th percentile of operating cash as a percentage of revenue as the base and test the five-year minimum and median. Show the effect on borrowing, interest expense, excess cash, FCF, and equity value.

## 37.14 Counter-Position and Sensitivity

- **Information Now Specified:** Sections 27 and 28 require the base case, thresholds, and valuation results to be locked before countercase construction. A Buy receives a downside countercase, a Sell receives an upside countercase, and a Hold receives both reasonable upside and downside cases.
- **Assumption Selection:** Use one-at-a-time valuation sensitivity to select at least three material AI-generated assumptions. Three to five are recommended for focus, but additional material assumptions are permitted when supported and clearly explained. Prioritize valuation effect, uncertainty, weak source support, and departure from history; include at least one operating and one valuation or risk assumption.
- **Bound Hierarchy:** Use company guidance, disclosed scenarios or risks, credible external forecast ranges, five-year historical 25th and 75th percentiles, and finally standardized fallback shocks.
- **Fallback Shocks:** When no supported bound exists, begin with revenue growth plus or minus 2.0 percentage points, operating margin plus or minus 150 basis points, working capital or capital expenditures relative to revenue plus or minus 100 basis points, WACC plus or minus 1.0 percentage point, and perpetual growth plus or minus 0.5 percentage point. Apply the direction that challenges the recommendation and adjust only with documented support.
- **Coherence Rule:** Countercase assumptions must be economically consistent, and unchanged assumptions must remain linked to the base case. Do not alter assumptions solely to force a recommendation change.
- **Required Countercase Output:** Show each assumption's base and countercase values, absolute and percentage change, direction, affected years, selection method, source or rationale, FCF effect, per-share value effect, percentage-upside effect, recommendation, and confidence effect.
- **WACC/Growth Matrix:** Create a formula-driven 7-by-5 matrix using Base WACC plus or minus 1.5 percentage points in 0.5-point steps and Base g plus or minus 1.0 percentage point in 0.5-point steps. Mark g greater than or equal to WACC combinations Not Meaningful.
- **Operating Sensitivities:** Create a one-way sensitivity table with at least five centered values for each of the three most important challenged operating assumptions.
- **Break-Even Analysis:** Identify the WACC, perpetual-growth rate, or major operating assumption at which the recommendation changes. Label it Reverse Stress or Break-Even rather than an expected forecast.
- **Probability Rule:** Do not calculate a probability-weighted valuation without sourced or student-approved scenario probabilities.
- **Required Validation:** Confirm base-case locking, countercase direction, assumption count and selection, source-supported magnitudes, economic coherence, formula-driven sensitivity tables, valid g/WACC relationships, consistent market prices and thresholds, and clearly labeled break-even results.

## 37.15 Source Standards

- **Information Now Specified:** Section 8 defines the valuation dates, primary information-availability cutoffs, Research Cutoff, source hierarchy, documentation fields, conflict rules, normalization requirements, and treatment of post-valuation information.
- **Cutoff Dates:** Use each company's FY2025 fiscal-year-end date as its Valuation Date and primary Information-Availability Cutoff. Use October 7, 2026, at 11:59 p.m. Eastern Time as the Research Cutoff.
- **Form 10-K Exception:** The FY2025 Form 10-K may establish audited FY2025 facts even if filed after the valuation date. Do not treat its later forward-looking or subsequent-event information as available on the valuation date.
- **Post-Valuation Rule:** Use later information only to verify FY2025 facts, identify subsequent events, compare forecasts with later developments, or create a separately labeled current-information case. Do not place later operating results, guidance, prices, or economic data in the primary historical valuation without a consistent roll-forward.
- **Source Hierarchy:** Prefer regulatory filings; audited statements and company materials; official government, central-bank, exchange, and Treasury data; required assignment sources; reputable financial, industry, and analyst sources; reputable contextual news; and finally labeled analyst judgment.
- **Prohibited Evidence:** AI-generated text, search snippets, anonymous posts, and unsourced summaries cannot support a material input or claim.
- **Source-Specific Controls:** SEC and official company materials control reported figures. StockAnalysis.com validates ratios and presentation. ValueInvesting.io supplies required WACC subject to textbook reconciliation. Official Treasury or Federal Reserve data support independent risk-free-rate validation.
- **Required Source Log:** Record company, variable, period, title, publisher, document type, publication or filing date, measurement date, access date, exact URL, page or section reference, hierarchy level, source classification, pre- or post-valuation status, units, normalization, transformation, and workbook or report location.
- **Conflict Rule:** Prefer original over aggregated and audited over unaudited information; match fiscal periods and measurement dates; investigate amendments, restatements, non-GAAP differences, units, and fiscal calendars; and document both the discrepancy and selected value.
- **Normalization:** Verify fiscal period, date, currency, units, accounting basis, consolidated or segment scope, industrial or captive-finance classification, continuing operations, and restatement status.
- **Required Validation:** Confirm complete Source Log entries, working links, correct date classifications, controlled use of post-valuation information, reconciliation of conflicts, normalization, labeled analyst judgment, and exclusion of information after the Research Cutoff.

## 37.16 Report, Presentation, and Speaker-Script Specifications

- **Information Now Specified:** Sections 33 through 35 establish the report length and layout, citation standard, required visuals, slide count and structure, speaker-script fields, filenames, fallback grading rubric, and presentation-quality checks.
- **Report Length:** Use 12 to 15 pages of main content, excluding the cover, table of contents, references, Source Log, prompt appendix, and detailed calculation appendices.
- **Report Format:** Use U.S. Letter portrait pages, margins of at least 0.5 inch, body text of at least 10 points, table or chart text of at least 8 points, page numbers except on the cover, consistent headings, and explicit units.
- **Citation Style:** Use APA 7th edition for references and author-date citations where practical. Put source notes below external tables and charts, provide working links and dates, identify SEC document locations, and cite workbook worksheets and principal cell or table ranges.
- **Visual Standard:** Distinguish historical, forecast, adjusted, base-case, and countercase information through labels, shading, legends, or line styles; do not rely on color alone.
- **Slides:** Prepare 10 to 12 content slides in widescreen 16:9 format, excluding optional title and reference slides. Use readable text, one principal message per slide, and a source or workbook reference on every analytical slide.
- **Post-Production Boundary:** Structure the PPTX presentation and PDF speaker script to support a later 10-to-15-minute student-recorded presentation. Do not generate, record, upload, or validate a video file.
- **Speaker Script:** Produce the speaker script as a PDF. For every slide, include slide number, estimated duration, spoken narrative, workbook or report reference, source reference, and an anticipated instructor question.
- **Required Files:** Produce only the named XLSX workbook, PPTX presentation, PDF presentation speaker script, and PDF report listed in Section 35. Document any format substitute required by the submission platform.
- **Fallback Rubric:** If no instructor rubric exists, use the Section 35.1 100-point rubric covering source integrity, forecast integration, valuation, sensitivity, recommendations, workbook controls, report quality, presentation and speaker-script clarity, and AI transparency.
- **Required Validation:** Confirm page and slide counts, citation completeness, file formats, filename consistency, cross-deliverable numerical agreement, successful file opening, readable layouts, working links, and the absence of clipped or overlapping content.
- **Instructor Override:** An instructor-supplied requirement supersedes this section. Record the original default, the replacement requirement, its source, and the resulting deliverable change.

## 37.17 AI Disclosure and Student Understanding

- **Information Now Specified:** Section 36.1 requires an AI-use disclosure, complete chronological Prompt Log, prompt appendix, Formula Guide, Student Verification worksheet, independent calculation checks, oral-defense preparation, and one substantive reflection paragraph.
- **AI-Use Disclosure:** Identify the platform and model when known, usage dates, tasks, affected files, AI-recommended assumptions, student decisions, AI errors, student corrections, independent source and calculation checks, and remaining limitations in the workbook and report.
- **Classification Labels:** Distinguish Source-Reported, Formula-Derived, AI-Recommended, Student-Selected, Student-Approved AI Recommendation, and Unresolved Limitation. Do not cite AI output as financial evidence.
- **Prompt Log:** Preserve every user-entered prompt, follow-up instruction, and user-visible command chronologically and verbatim, whether or not it appears material to the final result, with purpose, affected work, response summary, disposition, student correction, verification, and resulting version.
- **Privacy Rule:** Exclude inaccessible internal instructions, credentials, tokens, passwords, and unnecessary personal information. Mark every necessary redaction.
- **Prompt Appendix:** Include the complete chronological Prompt Log verbatim in the PDF report appendix with resulting changes, acceptance status, corrections, and verification. Use a separate appendix file only when expressly permitted by the instructor or submission system, and cross-reference it from the report.
- **Formula Guide:** Explain every required ratio and valuation formula with the equation, purpose, inputs, workbook references, numerical example, interpretation, common error, and textbook reference.
- **Student Verification:** Require the student's name, completion date, and Passed, Failed, or Requires Review status for source review, assumptions, independent recalculations, valuation conventions, captive finance, scenarios, recommendations, deliverable consistency, limitations, and ability to explain the analysis.
- **Independent Checks:** Recalculate representative ratios, statements, NOWC, FCF, WACC, Terminal Value, enterprise-to-equity bridge, per-share value, and recommendation classifications for both companies. Record original and independent results, differences, tolerances, and resolutions.
- **Oral Defense:** Prepare at least 15 reasoning-based questions and student-answer notes addressing assumptions, dates, cutoffs, FCF, NOWC, cash, captive finance, WACC, growth, Terminal Value, equity bridge, shares, sensitivity, countercases, and recommendation-change factors.
- **Reflection:** Include one substantive paragraph explaining what the student learned, which forecasting or DCF work became difficult to follow because of the AI's work, at least one AI weakness or error, and how the final analysis was verified. Do not impose a fixed word count unless the instructor specifies one.
- **Required Validation:** Confirm prompt completeness, clear classifications, independent evidence and calculations, Formula Guide coverage, completed student sign-off, oral-defense preparation, reflection compliance, disclosed AI corrections, privacy protection, and ability to explain the work independently.
- **Instructor Override:** Any instructor academic-integrity or AI-use rule supersedes this section and must be documented.

## 37.18 Operating Cash and Excess Cash

- **Textbook Requirement:** The supplied Chapter 2 NOWC equation includes Cash with Accounts Receivable and Inventories as Operating Current Assets.
- **Existing-Workbook Conflict:** Assignment 1 excluded all cash from Operating Current Assets and treated it as nonoperating.
- **Required Resolution:** Recalculate the primary textbook case with operating cash included in NOWC. Treat short-term investments and separately identified excess cash as nonoperating assets.
- **No Double Counting:** Cash included in NOWC must not be added again in the enterprise-to-equity bridge.
- **Information Still Required:** If the company’s filings do not distinguish operating cash from excess cash, establish and approve a documented cash-classification policy and show a sensitivity case rather than silently choosing an amount.
- **Required Reconciliation:** Show the effect of the revised cash treatment on NOWC, Total Net Operating Capital, FCF, ROIC, Value of Operations, nonoperating assets, and common-equity value.

---

# 38. REQUIRED DECISIONS BEFORE VALUATION

## 38.1 Execution and Approval Rule

The decisions below are review checkpoints, not automatic execution blockers. When this prompt specifies a default method, source hierarchy, formula, fallback, or sensitivity procedure, apply that default without pausing for additional approval. Record the selection in the Decision Log and complete the workbook, DCF, report, and presentation materials.

Use these statuses:

- Prompt-Authorized Default
- Student-Approved
- Instructor-Required Override
- AI-Recommended—Pending Student Review
- Hard Stop—Required Information Missing

An unapproved but prompt-authorized or AI-recommended selection makes the affected conclusion Provisional when the uncertainty could change the recommendation; it does not by itself prevent completion.

## 38.2 Hard-Stop Rule

Stop only when one or more of these conditions applies:

1. A required primary source is unavailable and no authorized alternative exists.
2. A required value cannot be obtained, calculated, or bounded without fabrication.
3. Two materially different treatments remain possible and the prompt provides no default selection rule.
4. Proceeding would violate an instructor requirement or produce a mathematically invalid valuation.

Do not stop merely because the student has not expressly approved a prompt-defined default.

## 38.3 Decision Log

For every item below, record the decision, prompt-defined default, selected treatment, status, rationale, source or formula, valuation effect when material, student approval status, provisional effect, and any required follow-up.

Review and record:

1. CAT and Deere FY2025 fiscal-year-end valuation dates, primary information-availability cutoffs, and the October 7, 2026, 11:59 p.m. Eastern Time Research Cutoff
2. CAT and Deere WACC values retrieved from the required ValueInvesting.io pages and their approval status
3. CAT and Deere perpetual-growth rates calculated under Section 19 and their approval status
4. The Section 26 recommendation rule or an instructor-supplied replacement rule established before viewing completed valuations
5. Captive-finance valuation treatment
6. Operating-cash versus excess-cash classification and reconciliation
7. Locked base-case assumptions and approval status of at least three countercase assumptions, their direction, source hierarchy, fallback shocks, and any scenario probabilities; three to five assumptions are recommended, but additional supported assumptions are permitted
8. Valuation-date diluted-share convention for the primary DCF and any separately approved forecast-share sensitivity
9. Section 12.4 minimum-cash policy, funding and excess-cash waterfalls, facility-capacity limits, and treatment of any Financing Shortfall
10. Use and approval status of the documented consolidated fallback when comparable segment data required by Section 9.1 cannot be obtained
11. Selection and approval status of any Deere historical-pattern allocation under Section 15.4 and the lower and upper bounds for any Unclassified amount
12. Minimum-cash amount, refinancing rule, financing hierarchy, and treatment of scheduled debt maturities
13. Benchmark rates and company credit spreads for floating-rate and newly issued debt
14. Capital-expenditure, useful-life, depreciation, and disposal methods where company guidance or detailed disclosures are unavailable
15. Dividend forecasting method, repurchase-spending policy, authorization utilization, average repurchase-price convention, and dilution method
16. Interest-and-debt circularity method and, if iteration is used, its convergence limit and tolerance
17. Any instructor-approved override to the default report length, APA 7 citation style, page format, or fallback grading rubric
18. Any instructor-approved override to the default 10-to-12-slide structure, later 10-to-15-minute presentation target, PDF speaker-script format, or four required submission files
19. Any instructor-approved override to AI disclosure, prompt retention, independent verification, reflection, oral-defense, or academic-integrity requirements

If approval is unavailable but the prompt provides a default, use the default, record it as Prompt-Authorized Default or AI-Recommended—Pending Student Review, show the valuation effect when material, and continue. If no default exists, recommend alternatives and apply the Hard-Stop Rule. Do not label a formula-derived recommendation as AI-generated; label the underlying unapproved assumption and mark the recommendation Provisional when appropriate.

---

# 39. FINAL QUALITY-CONTROL REPORT

Before delivery, report whether each requirement passed, failed, or remains unresolved.

Confirm:

1. Historical data remain tied to the Assignment 1 workbook and SEC sources.
2. Corrections are documented.
3. Forecast assumptions are visible, editable, sourced, and justified.
4. Forecast statements are formula-linked and balance.
5. Retained earnings, cash, debt, fixed assets, shares, and EPS reconcile.
6. Forecast FCF ties to the statements and uses NOPAT minus the annual change in Total Net Operating Capital.
7. CAT and Deere WACC values are retrieved from the required ValueInvesting.io pages, dated, documented, and linked.
8. Perpetual growth is below WACC.
9. Terminal Value uses Year 4 FCF and is properly discounted.
10. Each valuation date matches the applicable FY2025 balance-sheet date.
11. Each primary market price comes from the valuation date or nearest prior trading day.
12. Each enterprise-to-equity bridge uses balances and shares measured at the valuation date.
13. FY2026 through FY2028 are discounted as Years 1 through 3.
14. Any information published after the valuation date is identified and disclosed.
15. No current market price is compared with a historical intrinsic value without a consistent roll-forward.
16. The enterprise-to-equity bridge and per-share value reconcile.
17. Base and countercase values are calculated.
18. At least three AI assumptions are challenged.
19. Recommendation thresholds were established before viewing the completed valuation results and applied consistently to both companies.
20. Base-case and countercase recommendations use unrounded Percentage Upside or Downside results.
21. Recommendation confidence is assigned under Section 26.
22. Any recommendation override is labeled, supported, quantified when possible, and student-approved.
23. FY2025 supplies the beginning Total Net Operating Capital balance for FY2026 FCF.
24. The same textbook FCF definition is applied to Caterpillar and Deere and to historical and forecast periods.
25. The DCF and Terminal Value use the textbook operating-capital FCF rather than Cash Provided by Operating Activities minus Capital Expenditures.
26. Financing activities are excluded from FCF and finance debt is handled through the approved valuation treatment and equity bridge.
27. Differences between the primary and alternative textbook FCF calculations are documented.
28. External sources include working links and dates.
29. No formula errors or unintended circular references remain.
30. The PDF contains no clipped or overlapping content.
31. The PDF report appendix contains the complete chronological history of every user-entered prompt, follow-up instruction, and user-visible command.
32. Every unresolved limitation is disclosed.
33. The Textbook Equations worksheet maps every applicable Chapter 1 through Chapter 10 equation to the workbook.
34. Chapter 3 ratio formulas used in forecasting have been checked against the supplied textbook equations.
35. Chapter 2 cash treatment is reconciled with the prior workbook and cash is not double-counted.
36. WACC and Cost of Equity are checked against the Chapter 9 WACC and Chapters 6 and 9 CAPM frameworks when sufficient inputs are available.
37. The Chapter 7 FCF-based Horizon Value and Operating Capital/ROIC cross-check are compared when sufficient inputs are available.
38. The Chapter 7 entity-to-equity bridge is applied, and additional material investor claims are separately identified.
39. Chapters 8 and 10 equations are marked Not Applicable unless the analysis actually uses option pricing or capital-budgeting measures.
40. Each material reported segment is supported under the 10% or materially-distinct-business rule.
41. Historical and forecast segment revenue and operating profit reconcile to consolidated totals, with corporate items and eliminations visible.
42. Segment-definition changes and company recasts are documented, and noncomparable periods are not silently combined.
43. Captive-finance assumptions and balances reconcile to available disclosures and finance debt is not treated as manufacturing debt without reconciliation.
44. No unsupported segment-level balance sheet or segment DCF is included.
45. If the consolidated fallback is used, the missing segment information, sensitivity effect, approval, and valuation limitation are disclosed.
46. Deere's current/noncurrent classifications apply the 12-month rule from its FY2025 fiscal-year-end date and trace to the Form 10-K and footnotes.
47. Every relevant Deere account reconciles between its reported balance and its current and noncurrent portions.
48. Deere's maturity classifications are kept separate from operating, financing, and nonoperating classifications used for NOWC.
49. Deere short-term debt is included for liquidity analysis but excluded from Operating Current Liabilities, and finance receivables follow disclosed maturities.
50. Any Deere amount that cannot be classified is labeled Unclassified, bounded through sensitivity analysis, and not assigned through fabrication.
51. Differences between the derived Deere liquidity ratios and StockAnalysis.com are documented and explained.
52. Debt schedules reconcile by category, use contractual maturities, and apply the approved refinancing and financing policies.
53. Industrial and captive-finance debt and interest remain separate before consolidation.
54. Forecast interest uses average debt balances and sourced rates, and the FY2025 calibration difference is explained.
55. PP&E, leased equipment, and other material capital assets reconcile through capital expenditures, depreciation, disposals, and other disclosed changes.
56. Capital-expenditure, depreciation, useful-life, and disposal assumptions are supported by guidance, disclosures, or labeled historical methods with sensitivity.
57. Debt, interest, capital assets, cash, and FCF contain no unexplained balancing plug.
58. Dividends, repurchases, issuance, treasury shares, retained earnings, and cash reconcile through the capital-return schedule.
59. Repurchases remain within authorization, minimum-cash, and leverage constraints and do not create a circular price assumption.
60. Forecast EPS uses weighted-average shares, while the primary DCF uses the approved valuation-date diluted-share denominator.
61. Future repurchase cash and forecast share reductions are not double-counted in intrinsic value per share.
62. Dividends and repurchases remain excluded from operating FCF.
63. The cash and financing waterfall reconciles from beginning cash through pre-financing cash, required financing or excess cash, and ending cash.
64. Minimum cash, borrowing capacity, and financing priority are applied consistently, and any unsatisfied need is reported as a Financing Shortfall.
65. Industrial and captive-finance liquidity remain separately identifiable unless documented transfer practices support another treatment.
66. Total Assets equal Total Liabilities plus Total Equity without retained earnings, goodwill, other accounts, unidentified debt, or arbitrary cash being used as a plug.
67. Debt-and-interest circularity follows the approved method and any minimum-cash sensitivity is quantified through borrowing, interest, FCF, and equity value.
68. The base case was locked before countercase construction, and the counter-position direction challenges the base recommendation.
69. At least three material assumptions are challenged using the approved selection and bound hierarchy, including operating and valuation or risk assumptions; additional supported assumptions are permitted.
70. Countercase assumptions are economically coherent, unchanged assumptions remain linked, and no change was chosen solely to force a result.
71. Each company includes the required formula-driven 7-by-5 WACC/g matrix and three operating sensitivity tables.
72. Invalid g/WACC combinations are marked Not Meaningful, and all scenarios use the same market price and recommendation thresholds.
73. Reverse-stress or break-even recommendation points are reported separately from the expected forecast.
74. Probability weighting is omitted unless probabilities are sourced or student-approved.
75. The Source Log covers every material historical amount, forecast assumption, valuation input, and external claim.
76. Every source includes publication or filing, measurement, and access dates, an exact URL, and a precise document location.
77. Sources follow the Section 8 hierarchy, and prohibited evidence is not used to support material claims.
78. Post-valuation information is identified and limited to permitted uses; the FY2025 Form 10-K exception is applied only to FY2025 historical facts.
79. Conflicting source values are documented, reconciled, and selected under the stated hierarchy rather than silently replaced.
80. Fiscal periods, currency, units, accounting basis, scope, finance classification, discontinued operations, and restatement status are normalized.
81. StockAnalysis.com is used for validation rather than to override audited facts without investigation.
82. ValueInvesting.io WACC inputs remain subject to Chapter 9 reconciliation, and official sources support independent risk-free-rate checks.
83. Analyst judgments are labeled and include rationale, historical calculation, and sensitivity.
84. No source published after the October 7, 2026, 11:59 p.m. Eastern Time Research Cutoff is used.
85. The main report satisfies the 12-to-15-page limit and required formatting, sections, visuals, APA 7 citations, and source notes.
86. The slide deck contains 10 to 12 readable content slides with sources or workbook references on every analytical slide.
87. The PPTX presentation and PDF speaker script are structured to support a later 10-to-15-minute student recording and demonstrate understanding rather than table reading; the LLM does not generate a video.
88. The speaker script includes timing, narrative, workbook or report references, sources, and anticipated questions for every slide.
89. All four required deliverables use the specified filenames or document approved platform-driven substitutes.
90. The Excel workbook, PPTX presentation, PDF speaker script, and PDF report agree numerically and present the same recommendations.
91. All files open successfully; links work; and no deliverable contains clipped, overlapping, unreadable, or broken content.
92. The fallback rubric is used only when no instructor rubric exists, and every instructor override is documented.
93. The workbook and report contain the required AI-use disclosure and classification labels.
94. The Prompt Log and PDF report appendix preserve every user-entered prompt, follow-up instruction, and user-visible command verbatim with disposition, correction, and verification records.
95. AI output is not used as evidence for financial facts or inputs, and sensitive information is excluded or visibly redacted.
96. The Formula Guide includes every required equation, explanation, workbook reference, example, error risk, and textbook mapping.
97. The Student Verification worksheet is completed, dated, and identifies every Passed, Failed, or Requires Review item.
98. Independent calculation checks cover both companies and reconcile within documented tolerances or explain the resolution.
99. At least 15 oral-defense questions contain reasoning-based student-answer notes.
100. The reflection is one substantive paragraph addressing what the student learned, which forecasting or DCF work became difficult to follow, at least one AI weakness or error, and how the analysis was verified; no fixed word count is imposed unless the instructor specifies one.
101. AI errors, student corrections, independently checked sources, and unresolved limitations are disclosed.
102. Source-reported, formula-derived, AI-recommended, student-selected, student-approved, and unresolved information remain distinguishable.
103. The student can explain the formulas, assumptions, valuation, and recommendations without relying on the AI transcript.
104. Every instructor academic-integrity or AI-disclosure override is documented.
105. The Decision Log contains every Section 38 item, selected treatment, status, rationale, source or formula, valuation effect, and approval status.
106. Prompt-authorized defaults and documented fallbacks were applied without blocking completion solely for missing approval.
107. Pending-review decisions are identified, and recommendations are marked Provisional only when the uncertainty could change the result.
108. INPUT REQUIRED or Hard Stop—Required Information Missing appears only when a Section 38.2 hard-stop condition is demonstrated.
109. Every hard stop identifies the unavailable evidence, alternatives considered, affected work, and action required to resume.
110. Formula-derived recommendations are distinguished from AI-recommended assumptions.
111. Workbook, valuation, report, and presentation materials were completed whenever no hard-stop condition applied.
112. The workbook includes the Section 30.1 formatting legend and applies the required input, formula, cross-sheet, and external-link conventions.
113. Historical and forecast periods use A and E labels, consistent shading, and a visible boundary.
114. Number formats, units, signs, decimals, ratios, percentages, and per-share amounts are consistent and financially appropriate.
115. Worksheet titles, company names, dates, source references, notes, frozen panes, subtotal lines, and total lines are consistently formatted.
116. Formulas use authoritative assumptions, consistent forecast patterns, readable logic, and no hidden hardcodes or concealed errors.
117. Required inputs use data validation and comments where appropriate, and formula protection does not prevent review.
118. Status cells use explicit text and numeric tolerances rather than color or visual inspection alone.
119. Charts, tables, worksheet navigation, tab organization, and source notes are consistent and readable.
120. Print areas and PDF export settings produce readable pages with repeating headings, worksheet identification, dates, and page numbers.
121. No hidden material content, white-font concealment, broken links, `#####`, clipping, unreadable output, or formatting-driven recommendation inconsistency remains.
122. The countercase explicitly challenges the locked default AI-assisted analysis rather than silently replacing it.
123. Each company includes complete assumption-challenge and countercase-results tables that reconcile to the base case and DCF.
124. The report explains the rationale and financial mechanism for every challenged assumption and identifies the assumption with the greatest valuation effect.
125. The report states whether the countercase changes the recommendation, explains the effect on margin of safety and confidence, and distinguishes the required counter-position from the student's final opinion.

---

# 40. FINAL INSTRUCTION

Complete the work in a transparent, auditable, and formula-driven manner.

Preserve established Assignment 1 definitions and accounting treatments unless a verified correction is documented.

Do not silently change reported data, classifications, formulas, assumptions, WACC, perpetual growth, valuation date, share-count convention, captive-finance treatment, recommendation thresholds, or source methodology.

If information is insufficient, identify the deficiency, explain why it matters, and apply every prompt-authorized default, fallback, bound, or sensitivity procedure before considering a stop. Continue with Provisional labeling when a defensible bounded treatment exists. Stop only when the Section 38.2 Hard-Stop Rule applies and continuing would require fabrication, violate an instructor requirement, or produce a mathematically invalid valuation.

The final deliverables must allow the student to understand, explain, and defend every forecast, formula, valuation step, assumption, and recommendation.

