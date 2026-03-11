const fs = require("fs");

const FILE = "./data/signals.json";

function saveSignal(signal) {

    let signals = [];

    if (fs.existsSync(FILE)) {
        signals = JSON.parse(fs.readFileSync(FILE));
    }

    signals.push(signal);

    fs.writeFileSync(FILE, JSON.stringify(signals, null, 2));
}

module.exports = { saveSignal };