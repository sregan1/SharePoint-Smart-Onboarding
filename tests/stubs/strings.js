// Loads the real en-us strings (an AMD module) for the web part's property pane.
const fs = require('fs');
const path = require('path');
let strings;
const source = fs.readFileSync(path.join(__dirname, '..', '..', 'src', 'webparts', 'smartOnboarding', 'loc', 'en-us.js'), 'utf8');
new Function('define', source)((deps, factory) => { strings = factory(); });
module.exports = strings;
