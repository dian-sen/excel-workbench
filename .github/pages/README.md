# 网页版自动部署说明

这里的文件负责把 browser-local/ 的静态网页版发布到 GitHub Pages：

- build-site.mjs：拷贝 browser-local/ 到 _site（跳过 verification/、单文件版与 SHA256SUMS），
  向 index.html 注入项目地址标注（顶栏、首屏横幅、页脚、帮助说明），向 styles.css 注入对应样式，
  生成 .nojekyll 与 deploy-info.txt。脚本可重复执行，已注入的内容不会重复插入。
- verify-site.mjs：部署前校验，缺标注、缺资源或标签不配平都会让流水线失败。
- ../workflows/pages.yml：push 到 main 且命中 browser-local/**、.github/pages/**、.github/workflows/pages.yml 时触发。

本地预览构建结果：

```bash
node .github/pages/build-site.mjs .
node .github/pages/verify-site.mjs _site
```

产物在 _site/，用任意静态服务器打开即可。
