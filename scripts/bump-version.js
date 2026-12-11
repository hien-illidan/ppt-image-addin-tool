// Set the tool version shown in the task pane and in every "?v=" link of src/taskpane.html,
// so PowerPoint downloads the new files instead of using its cached copy.
//   npm run bump            -> 1.1.0 becomes 1.1.1
//   npm run bump -- 1.2.0   -> sets 1.2.0
const fs = require('fs');
const path = require('path');

const file = path.join(__dirname, '..', 'src', 'taskpane.html');
let html = fs.readFileSync(file, 'utf8');
const current = (html.match(/id="appVersion">v([\d.]+)</) || [])[1];
if (!current) { console.error('Version label not found in src/taskpane.html'); process.exit(1); }

let next = process.argv[2];
if (!next) { const p = current.split('.').map(Number); p[p.length - 1] += 1; next = p.join('.'); }
if (!/^\d+(\.\d+)*$/.test(next)) { console.error('Version must look like 1.2.0'); process.exit(1); }

html = html.replace(/\?v=[\d.]+"/g, `?v=${next}"`).replace(/id="appVersion">v[\d.]+</, `id="appVersion">v${next}<`);
fs.writeFileSync(file, html);
console.log(`Version ${current} -> ${next}`);
