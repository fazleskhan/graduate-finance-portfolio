# Derivatives Trading Portfolio

**UMass Lowell · FINA.6750 · StockTrak team project**

This project used a simulated portfolio to test how options and futures change the risk and profit and loss (P&L) of equity positions. The team started with 600 SPY shares and used StockTrak to record trades. The Excel report ties the simulated fills to market prices and compares strategy outcomes through the December 4, 2026 trading cutoff.

## Strategy analysis and proposals

| Strategy | Positions | Financial analysis | Proposed trades |
| --- | --- | --- | --- |
| Standalone options | QQQ call and XLF and DIA puts | [Analysis](FINA6750_Option_Market_Analysis.pdf) | [Proposal](FINA6750_Three_Option_Proposal.pdf) |
| Protective put | IWM shares with and without a long put | [Analysis](FINA.6750_IWM_Financial_Analysis.pdf) | [Proposal](FINA.6750_IWM_Proposed_Trades.pdf) |
| Synthetic position | Long SNAP call and short SNAP put compared with holding shares | [Analysis](FINA.6750_SNAP_Financial_Analysis.pdf) | [Proposal](FINA.6750_SNAP_Proposed_Trades.pdf) |
| Multi-leg options | XLK long straddle and XLY bear put spread | [Analysis](FINA.6750_Market_Analysis_XLY_XLK.pdf) | [Proposal](FINA.6750_Pure_Option_Strategy.pdf) |
| Standalone futures | Gold and Brent crude futures | [Analysis](FINA.6750_Naked_Futures_Financial_Analysis.pdf) | [Proposal](FINA.6750_Naked_Futures_Proposed_Trades.pdf) |
| SPY futures hedge | Short E-mini S&P 500 futures hedge for a portion of the SPY position | [Analysis](FINA.6750_SPY_Futures_Financial_Analysis.pdf) | [Proposal](FINA.6750_SPY_Futures_Proposed_Trade.pdf) |
| SPY options hedge | A designated SPY position with and without protective puts | [Analysis](FINA.6750_SPY_Financial_Analysis.pdf) | [Proposal](FINA.6750_SPY_Proposed_Trades.pdf) |

## Project artifacts

| Artifact | What it contains |
| --- | --- |
| [FINA.6750 Portfolio Report.xlsx](https://1drv.ms/x/c/836f28532732a896/IQCN6khNmxyRS6dq6RA11vK2AWRZrBS2zLwmt-NjV03BnDk?e=j4phkb) | Main report with portfolio P&L and performance, strategy comparisons, payoff charts, instrument prices, and the StockTrak fill register. Start with **Portfolio Performance** for the overall view. |
| [FINA.6750 Portfolio Daily Prices.xlsx](https://1drv.ms/x/c/836f28532732a896/IQBF6Q8Ty3NkQrhbLLP1PdnzAUAF1LHnW-mvO0cN0T--R8A?e=huIb3J) | Standalone price workbook with an instrument index, daily closes, editable scatter plots, source notes, and simulated fills. |

## How to read the results

The proposal records intended trades. The final report uses the simulated fills, which can differ from the proposal. For example, the proposal analyzed a DIA $500 put, while the report records a DIA $492 put.

The strategy tabs distinguish results based on exit fills from valuations of open positions. Expiration payoff charts show hypothetical outcomes based on the recorded entry premiums. The price workbooks keep unavailable quotes blank and document coverage gaps. This was a classroom simulation.

