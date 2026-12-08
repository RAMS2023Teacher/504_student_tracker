// Builds dev/demo.html: the real App.html + Code.gs running against fake Google services.
// Usage: node dev/build-demo.js   then open dev/demo.html (add ?as=someone@school.example to switch user)
const fs = require('fs'), path = require('path');
const root = path.join(__dirname, '..');
const app = fs.readFileSync(path.join(root, 'App.html'), 'utf8');
const inject = '<script>' + fs.readFileSync(path.join(__dirname, 'mock-gas.js'), 'utf8') + '</script>\n<script>' +
  fs.readFileSync(path.join(root, 'Code.gs'), 'utf8') + '\nMOCK_INIT();</script>\n<script>\n\'use strict\';';
const marker = "<script>\n'use strict';";
if (!app.includes(marker)) throw new Error('marker not found');
fs.writeFileSync(path.join(__dirname, 'demo.html'), app.replace(marker, inject));
console.log('wrote dev/demo.html');
