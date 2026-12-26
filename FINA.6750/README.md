# Derivatives Trading Portfolio

**UMass Lowell · FINA.6750 · StockTrak team project**

This project used a simulated portfolio to test how options and futures change the risk and profit and loss (P&L) of equity positions. The team started with 600 SPY shares and used StockTrak to record trades. The Excel report ties the simulated fills to market prices and compares strategy outcomes through the December 4, 2026 trading cutoff.

## Strategies analyzed

| Strategy | What the report compares | Analysis |
| --- | --- | --- |
| Standalone options | A QQQ call and XLF and DIA puts, with daily P&L, return on premium, and hypothetical expiration payoffs. | [Portfolio Report](FINA.6750%20Portfolio%20Report.xlsx) · **Three Standalone Options** |
| Protective put | IWM shares with and without a long put, including the cost of protection and the expiration loss floor. | [Portfolio Report](FINA.6750%20Portfolio%20Report.xlsx) · **Underlying + Option** |
| Synthetic position | A long SNAP call and short SNAP put compared with a hypothetical position in 100 SNAP shares. | [Portfolio Report](FINA.6750%20Portfolio%20Report.xlsx) · **Synthetic Position** |
| Multi-leg options | An XLK long straddle and an XLY bear put spread, with daily results and expiration payoff charts. | [Portfolio Report](FINA.6750%20Portfolio%20Report.xlsx) · **Pure Option Strategies** |
| Futures | Standalone gold and Brent crude futures and a short E-mini S&P 500 futures hedge against part of the SPY holding. | [Portfolio Report](FINA.6750%20Portfolio%20Report.xlsx) · **Naked Futures and Futures Hedge** |
| Dynamic hedge | A designated SPY position with and without the protective puts recorded in the simulation. | [Portfolio Report](FINA.6750%20Portfolio%20Report.xlsx) · **Dynamic Hedge** |

## Project artifacts

| Artifact | What it contains |
| --- | --- |
| [FINA.6750 Portfolio Report.xlsx](FINA.6750%20Portfolio%20Report.xlsx) | Main report with portfolio P&L and performance, strategy comparisons, payoff charts, instrument prices, and the StockTrak fill register. Start with **Portfolio Performance** for the overall view. |
| [FINA.6750 Portfolio Daily Prices.xlsx](FINA.6750%20Portfolio%20Daily%20Prices.xlsx) | Standalone price workbook with an instrument index, daily closes, editable scatter plots, source notes, and simulated fills. |
| [FINA6750_Team_Option_Proposal.xlsx](FINA6750_Team_Option_Proposal.xlsx) | Pre-trade planning workbook for the three standalone option positions. It records the trade rationale, proposed limits, and assumptions at the time of the proposal. |

## How to read the results

The proposal records intended trades. The final report uses the simulated fills, which can differ from the proposal. For example, the proposal analyzed a DIA $500 put, while the report records a DIA $492 put.

The strategy tabs distinguish results based on exit fills from valuations of open positions. Expiration payoff charts show hypothetical outcomes based on the recorded entry premiums. The price workbooks keep unavailable quotes blank and document coverage gaps. This was a classroom simulation.
