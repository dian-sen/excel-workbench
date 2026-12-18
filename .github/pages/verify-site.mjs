import fs from 'node:fs';
import path from 'node:path';

const SITE = path.resolve(process.argv[2] || '_site');
const PROJECT_URL = process.env.PROJECT_URL || 'https://github.com/dian-sen/excel-workbench';
const fail = (m) => { console.error('FAIL: ' + m); process.exit(1); };

if (!fs.existsSync(path.join(SITE, 'index.html'))) fail('_site/index.html 缺失');
const html = fs.readFileSync(path.join(SITE, 'index.html'), 'utf8');

const required = {
  '项目地址（顶栏）': 'header-project',
  '项目地址（首屏横幅）': 'project-banner',
  '项目地址（页脚）': 'footer-project',
  '项目地址（帮助说明）': '项目地址与线上部署'
};
for (const [label, marker] of Object.entries(required)) {
  if (!html.includes(marker)) fail('页面缺少 ' + label + ' 标注（marker=' + marker + '）');
}
if (!html.includes(PROJECT_URL)) fail('页面缺少项目地址链接 ' + PROJECT_URL);

// 本地脚本 / 样式必须真的存在于 _site，避免部署出缺文件的站点
const refs = [...html.matchAll(/<(?:script|link)[^>]*(?:src|href)="([^"]+)"/g)].map((m) => m[1]);
for (const ref of refs) {
  if (/^(https?:|data:|#|mailto:)/i.test(ref)) continue;
  const target = path.join(SITE, ref.split('?')[0]);
  if (!fs.existsSync(target)) fail('引用的本地资源不存在: ' + ref);
}
if (!html.includes('</html>')) fail('index.html 结尾异常');

// 标签配平检查
const tags = /<(\/?)(section|div|nav|main|header|footer|details|article|fieldset|span|p|a|button|strong|small|label|h1|h2|h3|ul|li)\b[^>]*?(\/?)>/g;
const stack = [];
let m;
while ((m = tags.exec(html))) {
  const closing = m[1] === '/', tag = m[2], selfClose = m[3] === '/';
  if (selfClose) continue;
  if (!closing) stack.push(tag);
  else if (stack.pop() !== tag) fail('HTML 标签不匹配: ' + tag);
}
if (stack.length) fail('存在未闭合标签: ' + stack.join(','));

const css = fs.readFileSync(path.join(SITE, 'styles.css'), 'utf8');
if (!css.includes('pages-deploy:')) fail('styles.css 未注入线上版样式');

console.log('verify ok: 标注齐全、' + refs.length + ' 个本地资源存在、标签配平');
