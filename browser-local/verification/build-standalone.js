"use strict";
/* Run with Node.js: node browser-local/verification/build-standalone.js */
var fs = require('fs'), path = require('path'), crypto = require('crypto');
var dir = path.resolve(__dirname, '..');
var page = fs.readFileSync(path.join(dir, 'index.html'), 'utf8');
var css = fs.readFileSync(path.join(dir, 'styles.css'), 'utf8');
page = page.replace('  <link rel="stylesheet" href="styles.css">', function () { return '  <style>\n' + css.replace(/<\/style/gi, '<\\/style') + '\n  </style>'; });
['policy.js', 'vendor/jszip.min.js', 'xlsx-io.js', 'blank.js', 'core.js', 'data-tools.js', 'pipeline.js', 'app.js'].forEach(function (name) {
    var literal = '  <script src="' + name + '"></script>';
    if (page.indexOf(literal) < 0) throw new Error('Missing script reference: ' + name);
    var code = fs.readFileSync(path.join(dir, name), 'utf8');
    page = page.replace(literal, function () { return '  <script>\n/* bundled: ' + name + ' */\n' + code.replace(/<\/script/gi, '<\\/script') + '\n  </script>'; });
});
if (/<script[^>]+src=|<link[^>]+stylesheet/.test(page)) throw new Error('Standalone still contains external code resources');
var target = path.join(dir, 'ExcelWorkbench-Local.html');
fs.writeFileSync(target, page, 'utf8');
console.log(JSON.stringify({file:path.basename(target), bytes:Buffer.byteLength(page), sha256:crypto.createHash('sha256').update(page).digest('hex')}));
