import { useState, useCallback, useRef } from "react";
import * as XLSX from "xlsx";

// ─── Pine Script Interpreter ────────────────────────────────────────────────
function parsePineScript(script) {
  const signals = [];
  const lines = script.split("\n").map(l => l.trim()).filter(Boolean);

  // Extract strategy parameters
  let initialCapital = 10000;
  let commissionPct = 0.1;
  let sizeType = "percent_of_equity";
  let sizeValue = 100;

  const capMatch = script.match(/initial_capital\s*=\s*([\d.]+)/);
  if (capMatch) initialCapital = parseFloat(capMatch[1]);
  const commMatch = script.match(/commission_value\s*=\s*([\d.]+)/);
  if (commMatch) commissionPct = parseFloat(commMatch[1]);
  const sizeMatch = script.match(/default_qty_value\s*=\s*([\d.]+)/);
  if (sizeMatch) sizeValue = parseFloat(sizeMatch[1]);
  const sizeTypeMatch = script.match(/default_qty_type\s*=\s*strategy\.(\w+)/);
  if (sizeTypeMatch) sizeType = sizeTypeMatch[1];

  // Detect strategy type from script content
  const hasSMA = /ta\.sma|sma\(/.test(script);
  const hasEMA = /ta\.ema|ema\(/.test(script);
  const hasRSI = /ta\.rsi|rsi\(/.test(script);
  const hasMACD = /ta\.macd|macd\(/.test(script);
  const hasBB = /ta\.bb|bb\(/.test(script);
  const hasCross = /ta\.crossover|ta\.crossunder|crossover|crossunder/.test(script);

  // Extract MA periods
  let fastPeriod = 10, slowPeriod = 20, rsiPeriod = 14;
  const periods = [...script.matchAll(/(?:sma|ema)\s*\([^,)]+,\s*(\d+)/gi)].map(m => parseInt(m[1]));
  if (periods.length >= 2) { fastPeriod = Math.min(...periods); slowPeriod = Math.max(...periods); }
  else if (periods.length === 1) { fastPeriod = periods[0]; slowPeriod = periods[0] * 2; }
  const rsiMatch = script.match(/rsi\s*\([^,)]+,\s*(\d+)/i);
  if (rsiMatch) rsiPeriod = parseInt(rsiMatch[1]);

  // Long/Short detection
  const hasLong = /strategy\.entry\s*\([^)]*"(?:Long|Buy|BUY|LONG)"/i.test(script) || /strategy\.long/.test(script);
  const hasShort = /strategy\.entry\s*\([^)]*"(?:Short|Sell|SELL|SHORT)"/i.test(script) || /strategy\.short/.test(script);

  return { initialCapital, commissionPct, sizeType, sizeValue, hasSMA, hasEMA, hasRSI, hasMACD, hasBB, hasCross, fastPeriod, slowPeriod, rsiPeriod, hasLong, hasShort };
}

function calculateIndicators(candles, params) {
  const len = candles.length;
  const closes = candles.map(c => c.close);
  const highs = candles.map(c => c.high);
  const lows = candles.map(c => c.low);

  // SMA
  const sma = (arr, period) => arr.map((_, i) => {
    if (i < period - 1) return null;
    return arr.slice(i - period + 1, i + 1).reduce((a, b) => a + b, 0) / period;
  });

  // EMA
  const ema = (arr, period) => {
    const k = 2 / (period + 1);
    return arr.reduce((acc, val, i) => {
      if (i < period - 1) { acc.push(null); return acc; }
      if (i === period - 1) { acc.push(arr.slice(0, period).reduce((a, b) => a + b, 0) / period); return acc; }
      acc.push(val * k + acc[i - 1] * (1 - k));
      return acc;
    }, []);
  };

  // RSI
  const rsi = (arr, period) => {
    return arr.map((_, i) => {
      if (i < period) return null;
      const changes = arr.slice(i - period, i + 1).map((v, j, a) => j === 0 ? 0 : v - a[j - 1]).slice(1);
      const gains = changes.filter(c => c > 0).reduce((a, b) => a + b, 0) / period;
      const losses = Math.abs(changes.filter(c => c < 0).reduce((a, b) => a + b, 0)) / period;
      if (losses === 0) return 100;
      return 100 - 100 / (1 + gains / losses);
    });
  };

  // Bollinger Bands
  const bb = (arr, period = 20, mult = 2) => {
    const mid = sma(arr, period);
    return arr.map((_, i) => {
      if (mid[i] === null) return { upper: null, mid: null, lower: null };
      const slice = arr.slice(i - period + 1, i + 1);
      const mean = mid[i];
      const std = Math.sqrt(slice.reduce((a, b) => a + (b - mean) ** 2, 0) / period);
      return { upper: mean + mult * std, mid: mean, lower: mean - mult * std };
    });
  };

  const fastMA = params.hasEMA ? ema(closes, params.fastPeriod) : sma(closes, params.fastPeriod);
  const slowMA = params.hasEMA ? ema(closes, params.slowPeriod) : sma(closes, params.slowPeriod);
  const rsiValues = rsi(closes, params.rsiPeriod);
  const bbValues = bb(closes);

  return { fastMA, slowMA, rsiValues, bbValues, closes };
}

function generateSignals(candles, params, indicators) {
  const { fastMA, slowMA, rsiValues, bbValues, closes } = indicators;
  const signals = [];

  for (let i = 1; i < candles.length; i++) {
    if (fastMA[i] === null || slowMA[i] === null) continue;
    if (fastMA[i - 1] === null || slowMA[i - 1] === null) continue;

    let signal = null;

    if (params.hasRSI && !params.hasCross) {
      // RSI strategy
      if (rsiValues[i] !== null) {
        if (rsiValues[i] < 30 && rsiValues[i - 1] >= 30) signal = 'buy';
        else if (rsiValues[i] > 70 && rsiValues[i - 1] <= 70) signal = 'sell';
      }
    } else if (params.hasBB) {
      // Bollinger Band strategy
      if (bbValues[i].lower !== null) {
        if (closes[i] <= bbValues[i].lower && closes[i - 1] > bbValues[i - 1].lower) signal = 'buy';
        else if (closes[i] >= bbValues[i].upper && closes[i - 1] < bbValues[i - 1].upper) signal = 'sell';
      }
    } else {
      // MA crossover (default)
      const prevFastAbove = fastMA[i - 1] > slowMA[i - 1];
      const currFastAbove = fastMA[i] > slowMA[i];
      if (!prevFastAbove && currFastAbove) signal = 'buy';
      else if (prevFastAbove && !currFastAbove) signal = 'sell';
    }

    if (signal) signals.push({ index: i, signal, candle: candles[i] });
  }

  return signals;
}

function runBacktest(candles, params, signals) {
  let capital = params.initialCapital;
  let position = null; // { type, entryPrice, qty, entryIndex, entryTime }
  const trades = [];
  const equityCurve = [{ time: candles[0]?.time || 0, equity: capital, index: 0 }];

  for (const { index, signal, candle } of signals) {
    const price = candle.close;

    if (signal === 'buy' && !position) {
      const qty = params.sizeType === 'percent_of_equity'
        ? (capital * (params.sizeValue / 100)) / price
        : params.sizeValue;
      const commission = price * qty * (params.commissionPct / 100);
      capital -= commission;
      position = { type: 'long', entryPrice: price, qty, entryIndex: index, entryTime: candle.time, entryCapital: capital };
    } else if (signal === 'sell') {
      if (position && position.type === 'long') {
        const exitCommission = price * position.qty * (params.commissionPct / 100);
        const pnl = (price - position.entryPrice) * position.qty - exitCommission;
        capital += pnl + position.entryPrice * position.qty;
        trades.push({
          type: 'Long',
          entryTime: position.entryTime,
          exitTime: candle.time,
          entryPrice: position.entryPrice,
          exitPrice: price,
          qty: position.qty,
          pnl,
          pnlPct: (pnl / (position.entryPrice * position.qty)) * 100,
          duration: index - position.entryIndex,
        });
        equityCurve.push({ time: candle.time, equity: capital, index });
        position = null;
      } else if (!position && params.hasShort) {
        // Enter short
        const qty = params.sizeType === 'percent_of_equity'
          ? (capital * (params.sizeValue / 100)) / price
          : params.sizeValue;
        const commission = price * qty * (params.commissionPct / 100);
        capital -= commission;
        position = { type: 'short', entryPrice: price, qty, entryIndex: index, entryTime: candle.time };
      } else if (position && position.type === 'short') {
        // Close short - should be triggered by buy signal, handled below
      }
    } else if (signal === 'buy' && position && position.type === 'short') {
      const exitCommission = price * position.qty * (params.commissionPct / 100);
      const pnl = (position.entryPrice - price) * position.qty - exitCommission;
      capital += pnl + position.entryPrice * position.qty;
      trades.push({
        type: 'Short',
        entryTime: position.entryTime,
        exitTime: candle.time,
        entryPrice: position.entryPrice,
        exitPrice: price,
        qty: position.qty,
        pnl,
        pnlPct: (pnl / (position.entryPrice * position.qty)) * 100,
        duration: index - position.entryIndex,
      });
      equityCurve.push({ time: candle.time, equity: capital, index });
      position = null;
    }
  }

  // Close open position at last candle
  if (position) {
    const lastCandle = candles[candles.length - 1];
    const price = lastCandle.close;
    const exitCommission = price * position.qty * (params.commissionPct / 100);
    const pnl = position.type === 'long'
      ? (price - position.entryPrice) * position.qty - exitCommission
      : (position.entryPrice - price) * position.qty - exitCommission;
    capital += pnl + position.entryPrice * position.qty;
    trades.push({
      type: position.type === 'long' ? 'Long' : 'Short',
      entryTime: position.entryTime,
      exitTime: lastCandle.time,
      entryPrice: position.entryPrice,
      exitPrice: price,
      qty: position.qty,
      pnl,
      pnlPct: (pnl / (position.entryPrice * position.qty)) * 100,
      duration: candles.length - 1 - position.entryIndex,
      open: true,
    });
    equityCurve.push({ time: lastCandle.time, equity: capital, index: candles.length - 1 });
  }

  return { trades, equityCurve, finalCapital: capital };
}

function computeStats(trades, equityCurve, initialCapital) {
  if (!trades.length) return null;

  const wins = trades.filter(t => t.pnl > 0);
  const losses = trades.filter(t => t.pnl <= 0);
  const totalPnl = trades.reduce((a, t) => a + t.pnl, 0);
  const grossProfit = wins.reduce((a, t) => a + t.pnl, 0);
  const grossLoss = Math.abs(losses.reduce((a, t) => a + t.pnl, 0));

  // Max drawdown
  let peak = initialCapital, maxDD = 0, maxDDPct = 0;
  for (const pt of equityCurve) {
    if (pt.equity > peak) peak = pt.equity;
    const dd = peak - pt.equity;
    const ddPct = (dd / peak) * 100;
    if (dd > maxDD) { maxDD = dd; maxDDPct = ddPct; }
  }

  // Max consecutive wins/losses
  let maxConsecWins = 0, maxConsecLosses = 0, curW = 0, curL = 0;
  for (const t of trades) {
    if (t.pnl > 0) { curW++; curL = 0; maxConsecWins = Math.max(maxConsecWins, curW); }
    else { curL++; curW = 0; maxConsecLosses = Math.max(maxConsecLosses, curL); }
  }

  // Sharpe ratio (simplified daily)
  const returns = equityCurve.slice(1).map((pt, i) =>
    (pt.equity - equityCurve[i].equity) / equityCurve[i].equity
  );
  const avgRet = returns.reduce((a, b) => a + b, 0) / (returns.length || 1);
  const stdRet = Math.sqrt(returns.reduce((a, b) => a + (b - avgRet) ** 2, 0) / (returns.length || 1));
  const sharpe = stdRet > 0 ? (avgRet / stdRet) * Math.sqrt(252) : 0;

  // Profit factor
  const profitFactor = grossLoss > 0 ? grossProfit / grossLoss : grossProfit > 0 ? Infinity : 0;

  const avgWin = wins.length ? grossProfit / wins.length : 0;
  const avgLoss = losses.length ? grossLoss / losses.length : 0;

  return {
    totalTrades: trades.length,
    winningTrades: wins.length,
    losingTrades: losses.length,
    winRate: (wins.length / trades.length) * 100,
    totalPnl,
    totalPnlPct: (totalPnl / initialCapital) * 100,
    grossProfit,
    grossLoss,
    profitFactor,
    maxDrawdown: maxDD,
    maxDrawdownPct: maxDDPct,
    maxConsecWins,
    maxConsecLosses,
    sharpeRatio: sharpe,
    avgWin,
    avgLoss,
    avgTradePnl: totalPnl / trades.length,
    expectancy: (wins.length / trades.length) * avgWin - (losses.length / trades.length) * avgLoss,
    bestTrade: Math.max(...trades.map(t => t.pnl)),
    worstTrade: Math.min(...trades.map(t => t.pnl)),
  };
}

// ─── Universal Candle Parser ─────────────────────────────────────────────────
function rowsToCandles(rows) {
  // rows = array of objects with arbitrary keys
  if (!rows || !rows.length) return [];
  const sample = rows[0];
  const keys = Object.keys(sample).map(k => k.toLowerCase().trim());

  const findKey = (candidates) => {
    for (const c of candidates) {
      const match = Object.keys(sample).find(k => k.toLowerCase().trim() === c);
      if (match) return match;
    }
    return null;
  };

  const timeKey  = findKey(['time','date','datetime','timestamp','t']);
  const openKey  = findKey(['open','o']);
  const highKey  = findKey(['high','h']);
  const lowKey   = findKey(['low','l']);
  const closeKey = findKey(['close','c','price']);
  const volKey   = findKey(['volume','vol','v']);

  return rows.map((row, i) => ({
    time:   timeKey  ? String(row[timeKey]) : `Bar ${i + 1}`,
    open:   parseFloat(openKey  ? row[openKey]  : row[closeKey] || 0),
    high:   parseFloat(highKey  ? row[highKey]  : row[closeKey] || 0),
    low:    parseFloat(lowKey   ? row[lowKey]   : row[closeKey] || 0),
    close:  parseFloat(closeKey ? row[closeKey] : 0),
    volume: parseFloat(volKey   ? row[volKey]   : 0) || 0,
  })).filter(c => !isNaN(c.close) && c.close > 0);
}

function parseCSV(text) {
  // Auto-detect delimiter: comma, tab, semicolon
  const firstLine = text.trim().split("\n")[0];
  const delim = firstLine.includes("\t") ? "\t" : firstLine.includes(";") ? ";" : ",";
  const lines = text.trim().split("\n").filter(l => l.trim());
  const headers = lines[0].split(delim).map(h => h.trim().replace(/['"]/g, ''));
  const rows = lines.slice(1).map(line => {
    const cols = line.split(delim).map(c => c.trim().replace(/['"]/g, ''));
    const obj = {};
    headers.forEach((h, i) => { obj[h] = cols[i] || ''; });
    return obj;
  });
  return rowsToCandles(rows);
}

function parseTXT(text) {
  // Try tab-separated, space-separated, or comma-separated
  const lines = text.trim().split("\n").filter(l => l.trim());
  if (!lines.length) return [];
  const firstLine = lines[0];
  const delim = firstLine.includes("\t") ? "\t"
    : firstLine.includes(",") ? ","
    : /\s{2,}/.test(firstLine) ? /\s+/ : " ";

  const splitLine = l => typeof delim === 'string' ? l.split(delim).map(c => c.trim()) : l.trim().split(delim);

  const headers = splitLine(lines[0]).map(h => h.replace(/['"]/g, ''));
  const rows = lines.slice(1).map(line => {
    const cols = splitLine(line).map(c => c.replace(/['"]/g, ''));
    const obj = {};
    headers.forEach((h, i) => { obj[h] = cols[i] || ''; });
    return obj;
  });
  return rowsToCandles(rows);
}

function parseJSON(text) {
  let data = JSON.parse(text);
  // Handle various JSON shapes: array of objects, {candles: []}, {data: []}, {ohlcv: []} etc
  if (Array.isArray(data)) {
    // Could be array of objects OR array of arrays [time, open, high, low, close, vol]
    if (Array.isArray(data[0])) {
      return data.map((row, i) => ({
        time:   row[0] !== undefined ? String(row[0]) : `Bar ${i+1}`,
        open:   parseFloat(row[1]) || 0,
        high:   parseFloat(row[2]) || 0,
        low:    parseFloat(row[3]) || 0,
        close:  parseFloat(row[4]) || 0,
        volume: parseFloat(row[5]) || 0,
      })).filter(c => c.close > 0);
    }
    return rowsToCandles(data);
  }
  // Try common wrapper keys
  for (const key of ['candles','data','ohlcv','bars','prices','result','records']) {
    if (data[key] && Array.isArray(data[key])) return rowsToCandles(data[key]);
  }
  return [];
}

function parseXLSX(arrayBuffer) {
  const wb = XLSX.read(arrayBuffer, { type: 'array', cellDates: true });
  const sheetName = wb.SheetNames[0];
  const ws = wb.Sheets[sheetName];
  const rows = XLSX.utils.sheet_to_json(ws, { defval: '' });
  return rowsToCandles(rows);
}

// ─── Sparkline Component ─────────────────────────────────────────────────────
function Sparkline({ data, width = 200, height = 50, color = "#00ff88" }) {
  if (!data || data.length < 2) return null;
  const min = Math.min(...data);
  const max = Math.max(...data);
  const range = max - min || 1;
  const pts = data.map((v, i) => {
    const x = (i / (data.length - 1)) * width;
    const y = height - ((v - min) / range) * height;
    return `${x},${y}`;
  }).join(" ");

  return (
    <svg width={width} height={height} style={{ display: 'block' }}>
      <polyline points={pts} fill="none" stroke={color} strokeWidth="1.5" opacity="0.9" />
    </svg>
  );
}

// ─── Mini Candlestick Chart ─────────────────────────────────────────────────
function CandleChart({ candles, trades, width = 600, height = 200 }) {
  if (!candles || candles.length === 0) return null;
  const display = candles.slice(-120);
  const allH = display.map(c => c.high);
  const allL = display.map(c => c.low);
  const min = Math.min(...allL);
  const max = Math.max(...allH);
  const range = max - min || 1;
  const pad = 10;
  const cw = (width - pad * 2) / display.length;
  const ch = height - pad * 2;

  const y = v => pad + ch - ((v - min) / range) * ch;

  // Build entry/exit markers from trades
  const markers = [];
  for (const t of (trades || [])) {
    const eIdx = display.findIndex(c => c.time === t.entryTime);
    const xIdx = display.findIndex(c => c.time === t.exitTime);
    if (eIdx >= 0) markers.push({ idx: eIdx, type: 'entry', tradeType: t.type, price: t.entryPrice });
    if (xIdx >= 0) markers.push({ idx: xIdx, type: 'exit', pnl: t.pnl, price: t.exitPrice });
  }

  return (
    <svg width={width} height={height} style={{ display: 'block', width: '100%' }}>
      {display.map((c, i) => {
        const x = pad + i * cw + cw / 2;
        const bw = Math.max(cw * 0.6, 1);
        const isUp = c.close >= c.open;
        const color = isUp ? "#00ff88" : "#ff4444";
        const bodyTop = y(Math.max(c.open, c.close));
        const bodyBot = y(Math.min(c.open, c.close));
        const bodyH = Math.max(bodyBot - bodyTop, 1);
        return (
          <g key={i}>
            <line x1={x} y1={y(c.high)} x2={x} y2={y(c.low)} stroke={color} strokeWidth="0.8" opacity="0.7" />
            <rect x={x - bw / 2} y={bodyTop} width={bw} height={bodyH} fill={color} opacity="0.85" />
          </g>
        );
      })}
      {markers.map((m, i) => {
        const x = pad + m.idx * cw + cw / 2;
        const isEntry = m.type === 'entry';
        const color = isEntry ? "#fff700" : (m.pnl > 0 ? "#00ff88" : "#ff4444");
        return (
          <g key={i}>
            <line x1={x} y1={0} x2={x} y2={height} stroke={color} strokeWidth="0.8" strokeDasharray="3,3" opacity="0.5" />
            <circle cx={x} cy={isEntry ? y(m.price) - 6 : y(m.price) + 6} r="4" fill={color} opacity="0.9" />
          </g>
        );
      })}
    </svg>
  );
}

// ─── Equity Curve Chart ──────────────────────────────────────────────────────
function EquityChart({ equityCurve, initialCapital, width = 600, height = 160 }) {
  if (!equityCurve || equityCurve.length < 2) return null;
  const data = equityCurve.map(p => p.equity);
  const min = Math.min(...data);
  const max = Math.max(...data);
  const range = max - min || 1;
  const pad = { t: 10, b: 20, l: 10, r: 10 };
  const w = width - pad.l - pad.r;
  const h = height - pad.t - pad.b;

  const x = i => pad.l + (i / (data.length - 1)) * w;
  const y = v => pad.t + h - ((v - min) / range) * h;

  const pts = data.map((v, i) => `${x(i)},${y(v)}`).join(" ");
  const fillPts = `${x(0)},${y(min)} ${pts} ${x(data.length - 1)},${y(min)}`;

  // Color based on performance
  const color = data[data.length - 1] >= initialCapital ? "#00ff88" : "#ff4444";

  return (
    <svg width={width} height={height} style={{ display: 'block', width: '100%' }}>
      <defs>
        <linearGradient id="eqGrad" x1="0" y1="0" x2="0" y2="1">
          <stop offset="0%" stopColor={color} stopOpacity="0.3" />
          <stop offset="100%" stopColor={color} stopOpacity="0.02" />
        </linearGradient>
      </defs>
      <line x1={pad.l} y1={y(initialCapital)} x2={pad.l + w} y2={y(initialCapital)}
        stroke="#ffffff22" strokeWidth="1" strokeDasharray="4,4" />
      <polygon points={fillPts} fill="url(#eqGrad)" />
      <polyline points={pts} fill="none" stroke={color} strokeWidth="2" />
      {/* Start/End dots */}
      <circle cx={x(0)} cy={y(data[0])} r="3" fill={color} />
      <circle cx={x(data.length - 1)} cy={y(data[data.length - 1])} r="4" fill={color} />
    </svg>
  );
}

// ─── Sample Data ─────────────────────────────────────────────────────────────
const SAMPLE_CSV = `time,open,high,low,close,volume
2024-01-01,100,105,98,103,10000
2024-01-02,103,108,101,107,12000
2024-01-03,107,110,104,106,9500
2024-01-04,106,109,103,108,11000
2024-01-05,108,112,106,111,13000
2024-01-06,111,115,109,113,14500
2024-01-07,113,116,110,112,11000
2024-01-08,112,114,108,109,10500
2024-01-09,109,111,106,107,9800
2024-01-10,107,110,104,108,10200
2024-01-11,108,113,107,112,12300
2024-01-12,112,117,111,116,15000
2024-01-13,116,119,113,115,13200
2024-01-14,115,118,112,117,11800
2024-01-15,117,121,115,120,16000
2024-01-16,120,123,118,119,14200
2024-01-17,119,122,116,118,12100
2024-01-18,118,120,115,117,10900
2024-01-19,117,119,113,114,9700
2024-01-20,114,116,111,113,10300
2024-01-21,113,115,110,114,11100
2024-01-22,114,118,113,117,12800
2024-01-23,117,121,116,120,14000
2024-01-24,120,124,119,123,15500
2024-01-25,123,126,120,122,13300
2024-01-26,122,125,119,121,11600
2024-01-27,121,123,117,118,10700
2024-01-28,118,120,115,116,9900
2024-01-29,116,118,113,115,10100
2024-01-30,115,119,114,118,12500`;

const SAMPLE_PINE = `//@version=5
strategy("MA Crossover Strategy", overlay=true, initial_capital=10000, default_qty_type=strategy.percent_of_equity, default_qty_value=100, commission_value=0.1)

fastLength = input.int(10, "Fast MA Length")
slowLength = input.int(20, "Slow MA Length")

fastMA = ta.ema(close, fastLength)
slowMA = ta.ema(close, slowLength)

longCondition = ta.crossover(fastMA, slowMA)
shortCondition = ta.crossunder(fastMA, slowMA)

if (longCondition)
    strategy.entry("Long", strategy.long)

if (shortCondition)
    strategy.close("Long")

plot(fastMA, "Fast EMA", color=color.blue)
plot(slowMA, "Slow EMA", color=color.orange)`;

// ─── Main App ────────────────────────────────────────────────────────────────
export default function TradingTester() {
  const [csvData, setCsvData] = useState("");
  const [pineScript, setPineScript] = useState("");
  const [results, setResults] = useState(null);
  const [activeTab, setActiveTab] = useState("overview");
  const [loading, setLoading] = useState(false);
  const [error, setError] = useState("");
  const [csvError, setCsvError] = useState("");
  const [pineError, setPineError] = useState("");
  const [fileInfo, setFileInfo] = useState(null); // { name, type, rows }
  const [dragOver, setDragOver] = useState(false);
  const fileRef = useRef();

  const processFile = useCallback((file) => {
    if (!file) return;
    const name = file.name.toLowerCase();
    const ext = name.split('.').pop();
    setCsvError("");

    const setSuccess = (candles, displayName) => {
      if (!candles.length) { setCsvError("No valid candle data found in file."); return; }
      // Convert back to CSV-like text for the textarea display
      const header = "time,open,high,low,close,volume";
      const rows = candles.map(c => `${c.time},${c.open},${c.high},${c.low},${c.close},${c.volume}`).join("\n");
      setCsvData(header + "\n" + rows);
      setFileInfo({ name: displayName, ext: ext.toUpperCase(), rows: candles.length });
    };

    if (ext === 'xlsx' || ext === 'xls' || ext === 'xlsm') {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const candles = parseXLSX(e.target.result);
          setSuccess(candles, file.name);
        } catch(err) { setCsvError("Excel parse error: " + err.message); }
      };
      reader.readAsArrayBuffer(file);
    } else if (ext === 'json') {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const candles = parseJSON(e.target.result);
          setSuccess(candles, file.name);
        } catch(err) { setCsvError("JSON parse error: " + err.message); }
      };
      reader.readAsText(file);
    } else if (ext === 'txt') {
      const reader = new FileReader();
      reader.onload = (e) => {
        try {
          const candles = parseTXT(e.target.result);
          if (candles.length) setSuccess(candles, file.name);
          else { setCsvData(e.target.result); setFileInfo({ name: file.name, ext: 'TXT', rows: null }); }
        } catch(err) { setCsvData(e.target.result); setFileInfo({ name: file.name, ext: 'TXT', rows: null }); }
      };
      reader.readAsText(file);
    } else {
      // Default: CSV / TSV
      const reader = new FileReader();
      reader.onload = (e) => {
        setCsvData(e.target.result);
        setFileInfo({ name: file.name, ext: ext.toUpperCase() || 'CSV', rows: null });
        setCsvError("");
      };
      reader.readAsText(file);
    }
  }, []);

  const runBacktestHandler = useCallback(() => {
    setError(""); setCsvError(""); setPineError("");
    setLoading(true);

    setTimeout(() => {
      try {
        if (!csvData.trim()) { setCsvError("Please enter candle data"); setLoading(false); return; }
        if (!pineScript.trim()) { setPineError("Please enter a Pine Script strategy"); setLoading(false); return; }

        const candles = parseCSV(csvData);
        if (candles.length < 10) { setCsvError("Need at least 10 candles"); setLoading(false); return; }

        const params = parsePineScript(pineScript);
        const indicators = calculateIndicators(candles, params);
        const signals = generateSignals(candles, params, indicators);

        if (signals.length === 0) {
          setError("No signals generated. Try a different strategy or more data.");
          setLoading(false); return;
        }

        const { trades, equityCurve, finalCapital } = runBacktest(candles, params, signals);
        const stats = computeStats(trades, equityCurve, params.initialCapital);

        setResults({ candles, trades, equityCurve, stats, params, signals });
        setActiveTab("overview");
      } catch (e) {
        setError("Error: " + e.message);
      }
      setLoading(false);
    }, 400);
  }, [csvData, pineScript]);

  const loadSample = () => { setCsvData(SAMPLE_CSV); setPineScript(SAMPLE_PINE); setError(""); setFileInfo(null); };

  const handleFile = (e) => processFile(e.target.files[0]);

  const handleDrop = useCallback((e) => {
    e.preventDefault(); setDragOver(false);
    const file = e.dataTransfer.files[0];
    if (file) processFile(file);
  }, [processFile]);

  const handleDragOver = (e) => { e.preventDefault(); setDragOver(true); };
  const handleDragLeave = () => setDragOver(false);

  const fmt = (n, d = 2) => typeof n === 'number' ? n.toFixed(d) : '—';
  const fmtMoney = n => typeof n === 'number' ? (n >= 0 ? '+$' : '-$') + Math.abs(n).toFixed(2) : '—';
  const fmtPct = n => typeof n === 'number' ? (n >= 0 ? '+' : '') + n.toFixed(2) + '%' : '—';

  const s = results?.stats;

  return (
    <div style={styles.app}>
      {/* Header */}
      <header style={styles.header}>
        <div style={styles.headerLeft}>
          <div style={styles.logo}>
            <span style={styles.logoIcon}>◈</span>
            <span style={styles.logoText}>ALPHATESTER</span>
          </div>
          <span style={styles.headerTag}>Pine Script Strategy Backtester</span>
        </div>
        <button style={styles.sampleBtn} onClick={loadSample}>Load Sample</button>
      </header>

      <div style={styles.main}>
        {/* LEFT: Inputs */}
        <div style={styles.inputPanel}>
          {/* CSV Input */}
          <section style={styles.inputSection}>
            <div style={styles.sectionHeader}>
              <span style={styles.sectionNum}>01</span>
              <span style={styles.sectionTitle}>CANDLE DATA</span>
            </div>

            {/* Drag & Drop Upload Zone */}
            <div
              style={{ ...styles.dropZone, ...(dragOver ? styles.dropZoneActive : {}) }}
              onDrop={handleDrop}
              onDragOver={handleDragOver}
              onDragLeave={handleDragLeave}
              onClick={() => fileRef.current?.click()}
            >
              <input ref={fileRef} type="file" accept=".csv,.xlsx,.xls,.xlsm,.txt,.json,.tsv" style={{ display: 'none' }} onChange={handleFile} />
              {fileInfo ? (
                <div style={styles.fileLoaded}>
                  <span style={styles.fileExt}>{fileInfo.ext}</span>
                  <div style={styles.fileDetails}>
                    <span style={styles.fileName}>{fileInfo.name}</span>
                    {fileInfo.rows && <span style={styles.fileRows}>✓ {fileInfo.rows} candles parsed</span>}
                  </div>
                  <span style={styles.fileChange}>Change ↑</span>
                </div>
              ) : (
                <div style={styles.dropInner}>
                  <span style={styles.dropIcon}>⬆</span>
                  <span style={styles.dropText}>Drop file or click to upload</span>
                  <div style={styles.formatBadges}>
                    {['CSV', 'XLSX', 'TXT', 'JSON', 'TSV'].map(f => (
                      <span key={f} style={styles.formatBadge}>{f}</span>
                    ))}
                  </div>
                </div>
              )}
            </div>

            <div style={styles.csvHint}>Or paste data below · Columns: time, open, high, low, close, volume</div>
            <textarea
              style={{ ...styles.textarea, ...(csvError ? styles.textareaError : {}) }}
              value={csvData}
              onChange={e => { setCsvData(e.target.value); setCsvError(""); setFileInfo(null); }}
              placeholder={`time,open,high,low,close,volume\n2024-01-01,100,105,98,103,10000\n2024-01-02,103,108,101,107,12000\n...`}
              rows={8}
              spellCheck={false}
            />
            {csvError && <div style={styles.errorMsg}>⚠ {csvError}</div>}
            {csvData && !csvError && !fileInfo && (
              <div style={styles.dataInfo}>✓ {(() => { try { return parseCSV(csvData).length; } catch(e){ return '?'; } })()} candles loaded</div>
            )}
          </section>

          {/* Pine Script Input */}
          <section style={styles.inputSection}>
            <div style={styles.sectionHeader}>
              <span style={styles.sectionNum}>02</span>
              <span style={styles.sectionTitle}>PINE SCRIPT</span>
              <span style={styles.sectionTag}>v5 Strategy</span>
            </div>
            <div style={styles.csvHint}>Paste your //@version=5 strategy() script</div>
            <textarea
              style={{ ...styles.textarea, ...styles.textareaTall, ...(pineError ? styles.textareaError : {}) }}
              value={pineScript}
              onChange={e => { setPineScript(e.target.value); setPineError(""); }}
              placeholder={`//@version=5\nstrategy("My Strategy", overlay=true, initial_capital=10000)\n\n// Your strategy logic here\n// Supported: ta.sma, ta.ema, ta.rsi, ta.crossover, ta.crossunder\n// strategy.entry(), strategy.close()`}
              rows={14}
              spellCheck={false}
            />
            {pineError && <div style={styles.errorMsg}>{pineError}</div>}
          </section>

          {error && <div style={styles.globalError}>{error}</div>}

          <button
            style={{ ...styles.runBtn, ...(loading ? styles.runBtnLoading : {}) }}
            onClick={runBacktestHandler}
            disabled={loading}
          >
            {loading ? (
              <span style={styles.runBtnInner}>
                <span style={styles.spinner}></span> RUNNING...
              </span>
            ) : (
              <span style={styles.runBtnInner}>▶ RUN BACKTEST</span>
            )}
          </button>
        </div>

        {/* RIGHT: Results */}
        <div style={styles.resultsPanel}>
          {!results ? (
            <div style={styles.emptyState}>
              <div style={styles.emptyIcon}>◈</div>
              <div style={styles.emptyTitle}>No Results Yet</div>
              <div style={styles.emptyText}>Load sample data or paste your own CSV and Pine Script, then run the backtest.</div>
            </div>
          ) : (
            <>
              {/* Tabs */}
              <div style={styles.tabs}>
                {['overview', 'trades', 'chart'].map(tab => (
                  <button
                    key={tab}
                    style={{ ...styles.tab, ...(activeTab === tab ? styles.tabActive : {}) }}
                    onClick={() => setActiveTab(tab)}
                  >
                    {tab.toUpperCase()}
                  </button>
                ))}
              </div>

              {/* Overview Tab */}
              {activeTab === 'overview' && s && (
                <div style={styles.overviewContent}>
                  {/* Hero P&L */}
                  <div style={styles.heroCard}>
                    <div style={styles.heroLabel}>NET PROFIT / LOSS</div>
                    <div style={{ ...styles.heroValue, color: s.totalPnl >= 0 ? '#00ff88' : '#ff4444' }}>
                      {fmtMoney(s.totalPnl)}
                    </div>
                    <div style={{ ...styles.heroPct, color: s.totalPnl >= 0 ? '#00ff88aa' : '#ff4444aa' }}>
                      {fmtPct(s.totalPnlPct)} on initial capital
                    </div>
                    <div style={styles.heroEquity}>
                      <EquityChart equityCurve={results.equityCurve} initialCapital={results.params.initialCapital} />
                    </div>
                  </div>

                  {/* Key Stats Grid */}
                  <div style={styles.statsGrid}>
                    {[
                      { label: 'Total Trades', value: s.totalTrades, neutral: true },
                      { label: 'Win Rate', value: fmtPct(s.winRate), good: s.winRate >= 50 },
                      { label: 'Profit Factor', value: fmt(s.profitFactor), good: s.profitFactor >= 1.5 },
                      { label: 'Sharpe Ratio', value: fmt(s.sharpeRatio), good: s.sharpeRatio >= 1 },
                      { label: 'Max Drawdown', value: fmtPct(-s.maxDrawdownPct), bad: true },
                      { label: 'Max DD ($)', value: `-$${fmt(s.maxDrawdown)}`, bad: true },
                      { label: 'Max Consec. Wins', value: s.maxConsecWins, good: true },
                      { label: 'Max Consec. Losses', value: s.maxConsecLosses, bad: true },
                      { label: 'Avg Win', value: `+$${fmt(s.avgWin)}`, good: true },
                      { label: 'Avg Loss', value: `-$${fmt(s.avgLoss)}`, bad: true },
                      { label: 'Best Trade', value: fmtMoney(s.bestTrade), good: true },
                      { label: 'Worst Trade', value: fmtMoney(s.worstTrade), bad: true },
                      { label: 'Expectancy', value: fmtMoney(s.expectancy), good: s.expectancy > 0 },
                      { label: 'Gross Profit', value: `$${fmt(s.grossProfit)}`, good: true },
                      { label: 'Gross Loss', value: `-$${fmt(s.grossLoss)}`, bad: true },
                      { label: 'Winning Trades', value: s.winningTrades, good: true },
                      { label: 'Losing Trades', value: s.losingTrades, bad: true },
                      { label: 'Avg Trade P&L', value: fmtMoney(s.avgTradePnl), good: s.avgTradePnl > 0 },
                    ].map(({ label, value, good, bad, neutral }) => (
                      <div key={label} style={styles.statCard}>
                        <div style={styles.statLabel}>{label}</div>
                        <div style={{
                          ...styles.statValue,
                          color: neutral ? '#e0e0e0' : good ? '#00ff88' : bad ? '#ff6b6b' : '#e0e0e0'
                        }}>
                          {value}
                        </div>
                      </div>
                    ))}
                  </div>

                  {/* Win/Loss bar */}
                  <div style={styles.winLossBar}>
                    <div style={styles.winLossLabel}>
                      <span style={{ color: '#00ff88' }}>■ {s.winningTrades} Wins</span>
                      <span style={{ color: '#ff6b6b' }}>■ {s.losingTrades} Losses</span>
                    </div>
                    <div style={styles.winLossTrack}>
                      <div style={{ ...styles.winFill, width: `${s.winRate}%` }} />
                      <div style={{ ...styles.lossFill, width: `${100 - s.winRate}%` }} />
                    </div>
                  </div>

                  {/* Sparkline P&L per trade */}
                  <div style={styles.sparkSection}>
                    <div style={styles.sparkLabel}>P&L PER TRADE</div>
                    <Sparkline
                      data={results.trades.map(t => t.pnl)}
                      width={500} height={60}
                      color={s.totalPnl >= 0 ? '#00ff88' : '#ff6b6b'}
                    />
                  </div>
                </div>
              )}

              {/* Trades Tab */}
              {activeTab === 'trades' && (
                <div style={styles.tradesContent}>
                  <div style={styles.tradesTable}>
                    <table style={styles.table}>
                      <thead>
                        <tr>
                          {['#', 'Type', 'Entry', 'Exit', 'Entry $', 'Exit $', 'P&L', 'P&L %', 'Bars'].map(h => (
                            <th key={h} style={styles.th}>{h}</th>
                          ))}
                        </tr>
                      </thead>
                      <tbody>
                        {results.trades.map((t, i) => (
                          <tr key={i} style={{ ...styles.tr, ...(i % 2 === 0 ? styles.trEven : {}) }}>
                            <td style={styles.td}>{i + 1}</td>
                            <td style={{ ...styles.td, color: t.type === 'Long' ? '#00ff88' : '#ff9944' }}>{t.type}</td>
                            <td style={styles.td}>{String(t.entryTime).slice(0, 10)}</td>
                            <td style={styles.td}>{String(t.exitTime).slice(0, 10)}</td>
                            <td style={styles.td}>${fmt(t.entryPrice)}</td>
                            <td style={styles.td}>${fmt(t.exitPrice)}</td>
                            <td style={{ ...styles.td, color: t.pnl >= 0 ? '#00ff88' : '#ff4444', fontWeight: 700 }}>
                              {fmtMoney(t.pnl)}
                            </td>
                            <td style={{ ...styles.td, color: t.pnl >= 0 ? '#00ff88' : '#ff4444' }}>
                              {fmtPct(t.pnlPct)}
                            </td>
                            <td style={styles.td}>{t.duration}</td>
                          </tr>
                        ))}
                      </tbody>
                    </table>
                  </div>
                </div>
              )}

              {/* Chart Tab */}
              {activeTab === 'chart' && (
                <div style={styles.chartContent}>
                  <div style={styles.chartBox}>
                    <div style={styles.chartTitle}>PRICE CHART (Last 120 Bars)</div>
                    <CandleChart candles={results.candles} trades={results.trades} width={600} height={220} />
                    <div style={styles.chartLegend}>
                      <span style={{ color: '#fff700' }}>● Entry</span>
                      <span style={{ color: '#00ff88' }}>● Profitable Exit</span>
                      <span style={{ color: '#ff4444' }}>● Loss Exit</span>
                    </div>
                  </div>
                  <div style={styles.chartBox}>
                    <div style={styles.chartTitle}>EQUITY CURVE</div>
                    <EquityChart equityCurve={results.equityCurve} initialCapital={results.params.initialCapital} width={600} height={200} />
                    <div style={styles.equityLabels}>
                      <span>Start: ${fmt(results.params.initialCapital)}</span>
                      <span style={{ color: s.totalPnl >= 0 ? '#00ff88' : '#ff4444' }}>
                        End: ${fmt(results.equityCurve[results.equityCurve.length - 1]?.equity)}
                      </span>
                    </div>
                  </div>
                  <div style={styles.chartBox}>
                    <div style={styles.chartTitle}>CUMULATIVE P&L</div>
                    <Sparkline
                      data={results.trades.reduce((acc, t) => {
                        const prev = acc.length ? acc[acc.length - 1] : 0;
                        acc.push(prev + t.pnl); return acc;
                      }, [])}
                      width={580} height={100}
                      color={s.totalPnl >= 0 ? '#00ff88' : '#ff4444'}
                    />
                  </div>
                </div>
              )}
            </>
          )}
        </div>
      </div>

      <style>{`
        @import url('https://fonts.googleapis.com/css2?family=Share+Tech+Mono&family=Rajdhani:wght@400;600;700&display=swap');
        * { box-sizing: border-box; margin: 0; padding: 0; }
        ::-webkit-scrollbar { width: 6px; height: 6px; }
        ::-webkit-scrollbar-track { background: #0a0e1a; }
        ::-webkit-scrollbar-thumb { background: #1e3a5f; border-radius: 3px; }
        @keyframes spin { to { transform: rotate(360deg); } }
        @keyframes pulse { 0%,100% { opacity:1; } 50% { opacity:0.5; } }
      `}</style>
    </div>
  );
}

// ─── Styles ──────────────────────────────────────────────────────────────────
const styles = {
  app: {
    fontFamily: "'Share Tech Mono', monospace",
    background: '#060b14',
    minHeight: '100vh',
    color: '#c0cfe0',
    display: 'flex',
    flexDirection: 'column',
  },
  header: {
    display: 'flex', alignItems: 'center', justifyContent: 'space-between',
    padding: '14px 24px',
    background: 'linear-gradient(90deg, #07112200 0%, #0a1e3a88 50%, #07112200 100%)',
    borderBottom: '1px solid #1a3a5a',
  },
  headerLeft: { display: 'flex', alignItems: 'center', gap: 16 },
  logo: { display: 'flex', alignItems: 'center', gap: 8 },
  logoIcon: { fontSize: 22, color: '#00ff88', filter: 'drop-shadow(0 0 6px #00ff88)' },
  logoText: { fontFamily: "'Rajdhani', sans-serif", fontWeight: 700, fontSize: 22, color: '#e0f0ff', letterSpacing: 4 },
  headerTag: { fontSize: 11, color: '#4a7aaa', letterSpacing: 2, textTransform: 'uppercase' },
  sampleBtn: {
    background: 'transparent', border: '1px solid #1e4a6a', color: '#4a9adc',
    padding: '6px 14px', cursor: 'pointer', fontSize: 12, letterSpacing: 1,
    transition: 'all 0.2s', borderRadius: 2,
  },
  main: {
    display: 'flex', flex: 1, gap: 0,
    minHeight: 0,
  },
  inputPanel: {
    width: 380, minWidth: 320, flexShrink: 0,
    padding: '20px 20px',
    borderRight: '1px solid #101e30',
    display: 'flex', flexDirection: 'column', gap: 16,
    overflowY: 'auto',
  },
  inputSection: { display: 'flex', flexDirection: 'column', gap: 8 },
  sectionHeader: {
    display: 'flex', alignItems: 'center', gap: 8, flexWrap: 'wrap',
  },
  sectionNum: { color: '#1e5a8a', fontSize: 11, fontWeight: 700 },
  sectionTitle: { color: '#7ab0d4', fontSize: 12, letterSpacing: 2, fontWeight: 700 },
  sectionTag: { color: '#2a5a7a', fontSize: 10, background: '#091828', padding: '2px 7px', borderRadius: 2 },
  uploadBtn: {
    marginLeft: 'auto', background: '#091828', border: '1px solid #1e4a6a',
    color: '#4a9adc', padding: '3px 10px', cursor: 'pointer', fontSize: 10, letterSpacing: 1, borderRadius: 2,
  },
  csvHint: { fontSize: 10, color: '#2a5a7a', letterSpacing: 1 },
  dropZone: {
    border: '1.5px dashed #1a3a5a', borderRadius: 4,
    padding: '14px 16px', cursor: 'pointer', transition: 'all 0.2s',
    background: '#060d18',
  },
  dropZoneActive: {
    border: '1.5px dashed #00ff88', background: '#061410',
    boxShadow: '0 0 12px #00ff8822',
  },
  dropInner: { display: 'flex', flexDirection: 'column', alignItems: 'center', gap: 8 },
  dropIcon: { fontSize: 20, color: '#1e5a8a' },
  dropText: { fontSize: 11, color: '#3a6a8a', letterSpacing: 1 },
  formatBadges: { display: 'flex', gap: 6, flexWrap: 'wrap', justifyContent: 'center', marginTop: 2 },
  formatBadge: {
    fontSize: 9, background: '#091828', border: '1px solid #1a3a5a',
    color: '#4a8aaa', padding: '2px 7px', borderRadius: 2, letterSpacing: 1,
  },
  fileLoaded: {
    display: 'flex', alignItems: 'center', gap: 10,
  },
  fileExt: {
    background: '#002a14', border: '1px solid #005a28', color: '#00cc66',
    fontSize: 10, fontWeight: 700, padding: '4px 8px', borderRadius: 2, letterSpacing: 1, flexShrink: 0,
  },
  fileDetails: { display: 'flex', flexDirection: 'column', gap: 2, flex: 1, minWidth: 0 },
  fileName: { fontSize: 11, color: '#7ab0d4', overflow: 'hidden', textOverflow: 'ellipsis', whiteSpace: 'nowrap' },
  fileRows: { fontSize: 10, color: '#2a8a4a' },
  fileChange: { fontSize: 10, color: '#2a5a7a', flexShrink: 0 },
  textarea: {
    width: '100%', background: '#060d1a', border: '1px solid #122030',
    color: '#8ab8d8', fontSize: 11, padding: '10px 12px',
    resize: 'vertical', outline: 'none', fontFamily: "'Share Tech Mono', monospace",
    lineHeight: 1.6, borderRadius: 3,
    transition: 'border-color 0.2s',
  },
  textareaError: { borderColor: '#5a1a1a' },
  textareaTall: { minHeight: 180 },
  errorMsg: { color: '#ff6060', fontSize: 11, padding: '4px 0' },
  dataInfo: { color: '#2a8a4a', fontSize: 10, letterSpacing: 1 },
  globalError: {
    color: '#ff6060', fontSize: 12, background: '#1a0808',
    border: '1px solid #4a1a1a', padding: '10px 14px', borderRadius: 3,
  },
  runBtn: {
    width: '100%', padding: '14px',
    background: 'linear-gradient(90deg, #004a20, #007a38)',
    border: '1px solid #00aa50', color: '#00ff88',
    fontSize: 14, letterSpacing: 3, cursor: 'pointer',
    transition: 'all 0.2s', borderRadius: 3,
    fontFamily: "'Rajdhani', sans-serif", fontWeight: 700,
  },
  runBtnLoading: { background: 'linear-gradient(90deg, #1a3a28, #1a3a28)', color: '#4a8a60', cursor: 'not-allowed' },
  runBtnInner: { display: 'flex', alignItems: 'center', justifyContent: 'center', gap: 8 },
  spinner: {
    width: 12, height: 12, borderRadius: '50%',
    border: '2px solid #4a8a60', borderTopColor: '#00ff88',
    animation: 'spin 0.6s linear infinite', display: 'inline-block',
  },
  resultsPanel: {
    flex: 1, display: 'flex', flexDirection: 'column',
    overflowY: 'auto', minHeight: 0,
  },
  emptyState: {
    flex: 1, display: 'flex', flexDirection: 'column', alignItems: 'center',
    justifyContent: 'center', gap: 14, padding: 40, opacity: 0.4,
  },
  emptyIcon: { fontSize: 48, color: '#1a3a5a' },
  emptyTitle: { fontFamily: "'Rajdhani', sans-serif", fontSize: 20, color: '#3a6a8a', letterSpacing: 3 },
  emptyText: { fontSize: 12, color: '#2a4a6a', textAlign: 'center', maxWidth: 320, lineHeight: 1.8 },
  tabs: {
    display: 'flex', borderBottom: '1px solid #101e30',
    background: '#060d1a', padding: '0 20px', gap: 4,
  },
  tab: {
    padding: '12px 18px', background: 'transparent', border: 'none',
    color: '#3a6a8a', fontSize: 11, letterSpacing: 2, cursor: 'pointer',
    borderBottom: '2px solid transparent', transition: 'all 0.2s',
    fontFamily: "'Share Tech Mono', monospace",
  },
  tabActive: { color: '#00ff88', borderBottomColor: '#00ff88' },
  overviewContent: { padding: '20px', display: 'flex', flexDirection: 'column', gap: 20, overflowY: 'auto' },
  heroCard: {
    background: 'linear-gradient(135deg, #070f1e 0%, #0a1830 100%)',
    border: '1px solid #122030', borderRadius: 4, padding: '20px 24px',
  },
  heroLabel: { fontSize: 10, color: '#3a6a8a', letterSpacing: 3, marginBottom: 6 },
  heroValue: { fontFamily: "'Rajdhani', sans-serif", fontSize: 42, fontWeight: 700, lineHeight: 1 },
  heroPct: { fontSize: 13, marginTop: 4, marginBottom: 16 },
  heroEquity: { width: '100%' },
  statsGrid: {
    display: 'grid', gridTemplateColumns: 'repeat(auto-fill, minmax(150px, 1fr))', gap: 10,
  },
  statCard: {
    background: '#070f1e', border: '1px solid #0e1e30',
    padding: '12px 14px', borderRadius: 3,
  },
  statLabel: { fontSize: 9, color: '#3a6a8a', letterSpacing: 2, marginBottom: 6, textTransform: 'uppercase' },
  statValue: { fontFamily: "'Rajdhani', sans-serif", fontSize: 20, fontWeight: 700 },
  winLossBar: { display: 'flex', flexDirection: 'column', gap: 8 },
  winLossLabel: { display: 'flex', justifyContent: 'space-between', fontSize: 11, gap: 16 },
  winLossTrack: { display: 'flex', height: 6, borderRadius: 3, overflow: 'hidden', background: '#101e30' },
  winFill: { background: '#00ff88', transition: 'width 0.5s' },
  lossFill: { background: '#ff4444', transition: 'width 0.5s' },
  sparkSection: { display: 'flex', flexDirection: 'column', gap: 8 },
  sparkLabel: { fontSize: 9, color: '#3a6a8a', letterSpacing: 3 },
  tradesContent: { padding: '16px', overflowX: 'auto' },
  tradesTable: { overflowX: 'auto' },
  table: { width: '100%', borderCollapse: 'collapse', fontSize: 12 },
  th: { padding: '8px 12px', textAlign: 'left', color: '#3a6a8a', fontSize: 10, letterSpacing: 2, borderBottom: '1px solid #0e1e30', whiteSpace: 'nowrap' },
  tr: { borderBottom: '1px solid #080f1a' },
  trEven: { background: '#07101a' },
  td: { padding: '8px 12px', color: '#8ab0c8', fontSize: 12, whiteSpace: 'nowrap' },
  chartContent: { padding: '20px', display: 'flex', flexDirection: 'column', gap: 20, overflowY: 'auto' },
  chartBox: {
    background: '#070f1e', border: '1px solid #0e1e30',
    padding: '16px', borderRadius: 4,
  },
  chartTitle: { fontSize: 10, color: '#3a6a8a', letterSpacing: 3, marginBottom: 12 },
  chartLegend: { display: 'flex', gap: 20, marginTop: 10, fontSize: 11 },
  equityLabels: { display: 'flex', justifyContent: 'space-between', fontSize: 11, marginTop: 8, color: '#3a6a8a' },
};
