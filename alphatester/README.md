# AlphaTester — Pine Script Strategy Backtester

A browser-based backtesting tool for Pine Script trading strategies.

## Features
- Upload candle data: CSV, XLSX, JSON, TXT, TSV
- Paste Pine Script v5 strategy
- Results: P&L, Win Rate, Max Drawdown, Sharpe Ratio, Consecutive Losses, and more
- Equity curve, candlestick chart, trade log

## Getting Started

```bash
npm install
npm run dev
```

## Deploy to Vercel
1. Push to GitHub
2. Import repo on vercel.com
3. Deploy (auto-detects Vite)

## Supported Pine Script Patterns
- `ta.ema()` / `ta.sma()` crossovers
- `ta.rsi()` overbought/oversold
- `ta.bb()` Bollinger Band breakouts
- `strategy.entry()` / `strategy.close()`
