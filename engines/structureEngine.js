const { calculateSupportResistance } = require("./supportResistance");
const { detectAccumulation } = require("./accumulation");
const { detectDistribution } = require("./distribution");

function analyzeStructure(candles) {

    const sr = calculateSupportResistance(candles);

    const accumulation = detectAccumulation(candles);

    const distribution = detectDistribution(candles);

    return {
        support: sr.support,
        resistance: sr.resistance,
        accumulation,
        distribution
    };
}

module.exports = { analyzeStructure };