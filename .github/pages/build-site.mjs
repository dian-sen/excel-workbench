import fs from 'node:fs';
import path from 'node:path';

const REPO_ROOT = process.argv[2] ? path.resolve(process.argv[2]) : process.cwd();
const SRC = path.join(REPO_ROOT, 'browser-local');
const OUT = path.join(REPO_ROOT, '_site');
const PROJECT_URL = process.env.PROJECT_URL || 'https://github.com/dian-sen/excel-workbench';
const PROJECT_LABEL = 'github.com/dian-sen/excel-workbench';

const SKIP_DIRS = new Set(['verification']);
const SKIP_FILES = new Set(['ExcelWorkbench-Local.html', 'SHA256SUMS']);
const log = [];

function copyDir(from, to, rel) {
  fs.mkdirSync(to, { recursive: true });
  for (const e of fs.readdirSync(from, { withFileTypes: true })) {
    const relPath = rel ? rel + '/' + e.name : e.name;
    if (e.isDirectory()) {
      if (SKIP_DIRS.has(e.name)) { log.push('skip dir  ' + relPath); continue; }
      copyDir(path.join(from, e.name), path.join(to, e.name), relPath);
    } else {
      if (SKIP_FILES.has(e.name)) { log.push('skip file ' + relPath); continue; }
      fs.copyFileSync(path.join(from, e.name), path.join(to, e.name));
      log.push('copy      ' + relPath);
    }
  }
}

const HEADER_LINK = '<a class="header-help header-project" href="' + PROJECT_URL + '" target="_blank" rel="noopener noreferrer" title="项目开源地址">项目地址 ↗</a>';
const BANNER = [
  '<section class="project-banner" aria-label="项目地址">',
  '        <div class="project-banner-main"><strong>ExcelWorkbench 网页版</strong><p>本页面是开源项目 ExcelWorkbench 的浏览器版，由 GitHub Pages 免费托管；所有工作簿只在你的浏览器内存内处理，不上传、不遥测。每次仓库更新后本页自动重新部署。</p></div>',
  '        <div class="project-banner-links"><a class="button button-secondary project-link" href="' + PROJECT_URL + '" target="_blank" rel="noopener noreferrer">项目地址：' + PROJECT_LABEL + ' ↗</a></div>',
  '      </section>'
].join('\n');
const FOOTER_EXTRA = '<span class="footer-project">项目地址 <a href="' + PROJECT_URL + '" target="_blank" rel="noopener noreferrer">' + PROJECT_LABEL + '</a> · 自动部署</span>';
const HELP_SECTION = '<h3>项目地址与线上部署</h3><p>本页面是开源项目 <a href="' + PROJECT_URL + '" target="_blank" rel="noopener noreferrer">ExcelWorkbench</a> 的浏览器版（browser-local），通过 GitHub Pages 免费静态托管；仓库 <code>main</code> 分支的 <code>browser-local/</code> 有改动时，GitHub Actions 会自动重新构建并部署本页，无需手动推送 gh-pages。页面不带任何后台接口，首次加载后即可离线使用。</p><p>源码、桌面版（.NET WinForms）、测试记录与发布包都在同一仓库：<a href="' + PROJECT_URL + '" target="_blank" rel="noopener noreferrer">' + PROJECT_LABEL + '</a>。</p>';
const CSS_BLOCK = [
  '',
  '/* pages-deploy: 线上版项目地址标识（自动注入） */',
  '.header-help.header-project { color: #1b6f66; font-weight: 600; }',
  '.project-banner { display: -webkit-flex; display: flex; -webkit-align-items: center; align-items: center; -webkit-justify-content: space-between; justify-content: space-between; -webkit-flex-wrap: wrap; flex-wrap: wrap; gap: 12px; margin: 0 0 22px; padding: 16px 20px; border: 1px solid #cfe4dc; border-left: 4px solid #167e74; border-radius: 8px; background: #f4faf7; }',
  '.project-banner-main { min-width: 0; -webkit-flex: 1 1 380px; flex: 1 1 380px; }',
  '.project-banner-main strong { display: block; color: #1d3f3a; font-size: 14px; }',
  '.project-banner-main p { margin: 5px 0 0; color: #5b7a70; font-size: 12px; line-height: 1.75; }',
  '.project-banner-links { -webkit-flex: 0 0 auto; flex: 0 0 auto; }',
  '.project-link { display: inline-block; padding: 8px 14px; min-height: 34px; font-size: 12px; }',
  '.app-footer a { color: #277f72; text-decoration: none; }',
  '.app-footer a:hover { text-decoration: underline; }',
  '.footer-project { white-space: normal; }',
  '@media (max-width: 680px) { .project-banner { padding: 13px 14px; margin-bottom: 16px; } .project-banner-main p { font-size: 11px; } .project-link { font-size: 11px; padding: 7px 11px; } .header-help.header-project { margin-right: 8px; font-size: 11px; } }',
  ''
].join('\n');

function inject(html) {
  let out = html;
  if (!out.includes('header-project')) {
    const anchor = '<div class="header-actions">';
    if (out.includes(anchor)) out = out.replace(anchor, anchor + HEADER_LINK);
    else log.push('WARN header anchor missing');
  }
  if (!out.includes('project-banner')) {
    const nav = out.indexOf('<nav class="task-tabs"');
    const fallback = out.indexOf('<div id="compatibilityNotice"');
    const at = nav >= 0 ? nav : fallback;
    if (at >= 0) {
      const lineStart = out.lastIndexOf('\n', at) + 1;
      out = out.slice(0, lineStart) + '      ' + BANNER + '\n' + out.slice(lineStart);
    } else log.push('WARN banner anchor missing');
  }
  if (!out.includes('footer-project')) {
    const f = out.indexOf('</footer>');
    if (f >= 0) out = out.slice(0, f) + FOOTER_EXTRA + out.slice(f);
    else log.push('WARN footer anchor missing');
  }
  if (!out.includes('项目地址与线上部署')) {
    const h3 = '<h3>格式、隐藏数据与容量边界</h3>';
    const helpOpen = '<div class="help-content">';
    if (out.includes(h3)) out = out.replace(h3, HELP_SECTION + h3);
    else if (out.includes(helpOpen)) out = out.replace(helpOpen, helpOpen + HELP_SECTION);
    else log.push('WARN help anchor missing');
  }
  return out;
}

fs.rmSync(OUT, { recursive: true, force: true });
copyDir(SRC, OUT, '');

const indexPath = path.join(OUT, 'index.html');
let html = fs.readFileSync(indexPath, 'utf8');
html = inject(html);
fs.writeFileSync(indexPath, html);

const cssPath = path.join(OUT, 'styles.css');
let css = fs.readFileSync(cssPath, 'utf8');
if (!css.includes('pages-deploy:')) { css = css + CSS_BLOCK; fs.writeFileSync(cssPath, css); } else log.push('css already injected');

fs.writeFileSync(path.join(OUT, '.nojekyll'), '');
fs.writeFileSync(path.join(OUT, 'deploy-info.txt'), [
  'ExcelWorkbench 网页版（自动部署）',
  '项目地址: ' + PROJECT_URL,
  '在线地址: https://dian-sen.github.io/excel-workbench/',
  '构建来源: 仓库 main 分支 browser-local/',
  '构建脚本: .github/pages/build-site.mjs',
  ''
].join('\n'));

log.push('wrote index.html ' + html.length + ' bytes');
log.push('markers: header=' + html.includes('header-project') + ' banner=' + html.includes('project-banner') + ' footer=' + html.includes('footer-project') + ' help=' + html.includes('项目地址与线上部署'));
console.log(log.join('\n'));