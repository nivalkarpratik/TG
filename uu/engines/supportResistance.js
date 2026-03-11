function calculateSupportResistance(candles) {

    const lookback = 20;

    const recent = candles.slice(-lookback);

    let support = Math.min(...recent.map(c => c.low));
    let resistance = Math.max(...recent.map(c => c.high));

    return { support, resistance };
}

module.exports = { calculateSupportResistance };