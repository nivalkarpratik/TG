function detectAccumulation(candles) {

    const lookback = 30;
    const recent = candles.slice(-lookback);

    const highs = recent.map(c => c.high);
    const lows = recent.map(c => c.low);

    const range = Math.max(...highs) - Math.min(...lows);

    if (range < (Math.min(...lows) * 0.02)) {
        return true;
    }

    return false;
}

module.exports = { detectAccumulation };