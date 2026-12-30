# 《中医药文化》中英文排版与校对工作台（纯本地静态网页版）

让所有同事在**任何地点（无需局域网）**打开网址即可使用，同时 **100% 在各自浏览器内存中完成处理**——无服务器、无上传、无外部 CDN 依赖（`vendor/jszip.min.js` 已内置），断网也能运行。

## 功能概览
- **中文版《中医药文化》官方投稿模板**：套用宋体三号/小四、Times New Roman、1.5 倍行距、三级标题样式、三线表（`1.25 / 0.75 / 1.25 pt`）、结语/ORCID/中图分类号/作者贡献/GenAI 说明/GB/T 7714-2025 尾注体检。
- **英文版 *Chinese Medicine and Culture* 官方模板**：14/13/12 pt Bold 标题字号、三线表、`the lung/the kidney` 单复数提醒、`(Note 1)` 标点位置提醒、必备声明与参考文献检查。
- **GB/T 15834 标点与全角/半角校对**：上下文智能识别，保护 URL、DOI、Email、ORCID、小数、千分位与英文段。
- **易混词与搭配规则库**：`通信作者`、`截至/截止`、`必须/必需`、`反应/反映`、错别字、顿号连用、书名号嵌套等。
- **原生 Word 修订模式导出**：在 `word/settings.xml` 启用 `<w:trackRevisions/>`，写入真实 `<w:del>` / `<w:ins>` 修订与 `<w:comment>` 批注。

## 怎么发给同事在任意地方用？（任选一种，均免费）

1. **魔搭创空间（ModelScope Studio 静态网页）** — 国内访问最快
   - 新建静态应用空间，将本目录所有文件上传即可获得公开网址发给同事。
2. **GitHub Pages**
   - 推送本目录至 GitHub 仓库 → Settings → Pages → Deploy from branch (`main` / root)。
3. **Cloudflare Pages / Netlify Drop**
   - 直接把 `cmc-typeset-web` 文件夹拖进 Netlify Drop，几秒钟生成 HTTPS 网址。
4. **离线打包分发**
   - 压缩本文件夹发给同事，解压后**双击 `index.html`** 即可直接离线使用（Chrome / Edge / Safari 均支持）。
