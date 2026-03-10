function detectDistribution(candles) {

    const lookback = 20;
    const recent = candles.slice(-lookback);

    let bearishCandles = recent.filter(c => c.close < c.open).length;

    if (bearishCandles > lookback * 0.6) {
        return true;
    }

    return false;
}

module.exports = { detectDistribution };