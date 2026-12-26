#!/usr/bin/env node
// Turns a new version of the platform file (for example qrp-latest.jsx) into src/App.jsx.
// The only change is the AI address, which the browser-side handler in src/ai/ answers.
// Usage: node scripts/update-app.js path/to/qrp-latest.jsx
import fs from 'node:fs';
import path from 'node:path';
import { fileURLToPath } from 'node:url';

const source = process.argv[2];
if (!source) { console.error('Usage: node scripts/update-app.js path/to/qrp-latest.jsx'); process.exit(1); }
let code;
try { code = fs.readFileSync(source, 'utf8'); } catch (e) { console.error('Could not read ' + source + ': ' + e.message); process.exit(1); }
const line = /^const API_URL = '[^']*';.*$/m;
if (!line.test(code)) { console.error('No "const API_URL = ..." line found, so this is not the platform file. Nothing was changed.'); process.exit(1); }
code = code.replace(line, "const API_URL = '/api/messages'; // web build: answered inside the browser by src/ai/handler.js");
const target = path.join(path.dirname(fileURLToPath(import.meta.url)), '..', 'src', 'App.jsx');
fs.writeFileSync(target, code);
console.log('Updated ' + target);
