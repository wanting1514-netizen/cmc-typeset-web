/* 《中医药文化》中英文刊官方模板与中文出版级校对规则库（纯本地运行） */
(function (root) {
  "use strict";

  const CJK_RE = /[\u4e00-\u9fff]/;
  const CJK_GLOBAL_RE = /[\u4e00-\u9fff]/g;
  const LATIN_GLOBAL_RE = /[A-Za-z]/g;
  const FW_ALNUM_RE = /[\uff10-\uff19\uff21-\uff3a\uff41-\uff5a]/g;

  // 保护白名单：避免误伤 URL / Email / DOI / ORCID / 小数 / 千分位 / 时间比值 / 章节编号
  const PROTECT_PATTERNS = [
    /https?:\/\/\S+/g,
    /www\.\S+/g,
    /[\w.\-+]+@[\w\-]+\.[\w.\-]+/g,
    /\b10\.\d{4,9}\/[^\s\u4e00-\u9fff]+/g,
    /\b\d{4}-\d{4}-\d{4}-\d{3}[\dX]\b/g,
    /\b(?:DOI|E-mail|Email|ORCID|ISBN|ISSN|URL)\s*:/gi,
    /\d+\.\d+/g,
    /\d{1,3}(?:,\d{3})+/g,
    /\b\d{1,2}:\d{2}\b/g,
    /(?:^|[\s(（;；])\d+(?:\.\d+)*\.(?=\s)/g
  ];

  // 中文高频易混词与搭配提示（默认以批注提醒，避免误伤古文或特定语境）
  const ZH_CONFUSABLE_RULES = [
    { pattern: /通讯作者/g, replace: "通信作者", action: "revise", message: "《中医药文化》模板规范用词为“通信作者”" },
    { pattern: /截止(\s*(?:\d{4}|目前|当前|至今|现在))/g, replace: "截至$1", action: "comment", message: "表示“到某时间为止”通常用“截至”（如“截至2026年”），请核对" },
    { pattern: /即然/g, replace: "既然", action: "revise", message: "错别字：“即然”应为“既然”" },
    { pattern: /做为/g, replace: "作为", action: "revise", message: "规范用词：“做为”应为“作为”" },
    { pattern: /以经/g, replace: "已经", action: "revise", message: "错别字：“以经”应为“已经”" },
    { pattern: /必需(要|须|先|在|加强|重视|坚持|做到)/g, replace: "必须$1", action: "comment", message: "副词位置（修饰动词）一般用“必须”，请核对" },
    { pattern: /反应出|反应了/g, replace: null, action: "comment", message: "表示“把客观情况表达/显现出来”通常用“反映”，请核对" },
    { pattern: /原因是.{1,25}造成的/g, replace: null, action: "comment", message: "疑似句式杂糅（“原因是……造成的”），建议保留其一" },
    { pattern: /通过.{1,25}使/g, replace: null, action: "comment", message: "疑似“通过……使……”导致句子缺主语，请核对" },
    { pattern: /和、|、和|、及|、与|、或|、以及/g, replace: null, action: "comment", message: "顿号通常不与“和/及/与/或/以及”连用，请核对" },
    { pattern: /《[^》]*《[^》]*》/g, replace: null, action: "comment", message: "书名号嵌套时内层应使用单书名号〈〉" },
    { pattern: /……[。]/g, replace: "……", action: "comment", message: "GB/T 15834：省略号后一般不再加句号，请核对" },
    { pattern: /蔵腑|藏腑/g, replace: null, action: "comment", message: "现代行文规范为“脏腑”（如系古籍原文请保留）" }
  ];

  // 英文版中医药术语提示规则
  const EN_TERM_RULES = [
    {
      pattern: /\bthe\s+(lungs|kidneys)\b/gi,
      action: "comment",
      message: "英文刊术语规范：中医意义上的“肺、肾”一律不加 s（the lung / the kidney）；西医解剖学意义才加 s（the lungs / the kidneys）。请按语境核对。"
    },
    {
      pattern: /[.,;:]\s*\(Note\s+\d+\)/g,
      action: "comment",
      message: "英文刊模板规定：(Note 1) 应放在标点符号之前（如 word (Note 1). 而非 word. (Note 1)）。"
    }
  ];

  // 出版级版式参数（使用通用中文字体名，兼容 Windows/macOS Word 与 WPS）
  const SPECS = {
    zh: {
      name: "《中医药文化》（中文版）",
      asciiFont: "Times New Roman",
      bodyEastAsia: "宋体",
      bodySizePt: 12,        // 小四
      bodyLineSpacing: 360,  // 1.5倍行距 (240 * 1.5)
      zhTitleSizePt: 16,     // 三号
      enTitleSizePt: 15,     // 小三
      h1EastAsia: "黑体",
      h1SizePt: 14,          // 四号
      h2EastAsia: "楷体",
      h2SizePt: 12,          // 小四
      h3EastAsia: "宋体",
      h3SizePt: 12,          // 小四
      captionSizePt: 10.5,   // 五号
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      pgSz: { w: 11906, h: 16838 }, // A4
      pgMar: { top: 1440, bottom: 1440, left: 1800, right: 1800, header: 851, footer: 992, gutter: 0 }
    },
    en: {
      name: "Chinese Medicine and Culture (英文版)",
      asciiFont: "Times New Roman",
      bodyEastAsia: "宋体",
      bodySizePt: 12,
      bodyLineSpacing: 360,
      titleSizePt: 16,
      h1SizePt: 14,
      h2SizePt: 13,
      h3SizePt: 12,
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      pgSz: { w: 11906, h: 16838 }, // A4
      pgMar: { top: 1440, bottom: 1440, left: 1800, right: 1800, header: 851, footer: 992, gutter: 0 }
    }
  };

  // 已出版样刊 PDF 终稿版式参数（实测自 2026 中文 21(6) 与英文 9(4) PDF）
  const SPECS_PUBLISHED = {
    zh: {
      name: "《中医药文化》（中文版 · 已出版样刊 PDF）",
      preset: "published",
      asciiFont: "Times New Roman",
      bodyEastAsia: "宋体",
      bodySizePt: 10.5,        // 五号（PDF 实测 10.5 pt）
      bodyLineSpacing: 310,    // PDF 实测行距 16.3 pt / 10.5 pt ≈ 1.55x -> 310 twips ≈ 15.5 pt auto
      zhTitleEastAsia: "黑体",
      zhTitleSizePt: 28,       // PDF 实测 FZSHK 28.46 pt
      zhAuthorEastAsia: "黑体",
      zhAuthorSizePt: 12,
      zhAffilSizePt: 11,
      zhAbstractEastAsia: "楷体",
      zhAbstractSizePt: 9,
      zhMetaSizePt: 9,
      enTitleSizePt: 18,       // PDF 实测 18 pt
      enAuthorSizePt: 11,
      enAffilSizePt: 9,
      enAbstractSizePt: 9,
      h1EastAsia: "黑体",
      h1SizePt: 12,            // PDF 实测 FZHTK 12 pt
      h2EastAsia: "楷体",
      h2SizePt: 10.5,          // PDF 实测 FZKTK 10.5 pt
      h3EastAsia: "宋体",
      h3SizePt: 10.5,
      captionSizePt: 9.5,
      backHeadingSizePt: 10.5,
      refHeadingSizePt: 11,
      refSizePt: 9.5,
      footnoteSizePt: 9,
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      cols: 1,
      pgSz: { w: 12246, h: 16498 }, // 21.60 x 29.10 cm
      pgMar: { top: 1417, bottom: 1304, left: 1304, right: 1304, header: 851, footer: 992, gutter: 0 }
    },
    en: {
      name: "Chinese Medicine and Culture (英文版 · 已出版样刊 PDF)",
      preset: "published",
      asciiFont: "Times New Roman",
      headingAsciiFont: "Arial",
      bodyEastAsia: "宋体",
      bodySizePt: 10,          // PDF 实测 SabonLTStd-Roman 10 pt
      bodyLineSpacing: 260,    // PDF 实测 12 pt 行距（接近单倍/1.08x）
      titleSizePt: 20,         // PDF 实测 20 pt
      titleJc: "left",
      zhSubtitleSizePt: 20,
      authorSizePt: 10.5,
      affilSizePt: 8,
      abstractSizePt: 9,
      abstractShading: "F2F2F2",
      h1SizePt: 12,            // PDF 实测 12 pt 暗红
      h1Color: "952B2C",
      h2SizePt: 10,
      h3SizePt: 10,
      backHeadingSizePt: 9.5,
      backHeadingColor: "952B2C",
      captionSizePt: 8.5,
      noteSizePt: 10,
      refSizePt: 8,
      footnoteSizePt: 8,
      tableTopPt: 1.25,
      tableMidPt: 0.75,
      tableBottomPt: 1.25,
      cols: 2,
      colSpace: 340,
      pgSz: { w: 12240, h: 16200 }, // 21.59 x 28.57 cm
      pgMar: { top: 1134, bottom: 1134, left: 1134, right: 1134, header: 680, footer: 680, gutter: 0 }
    }
  };

  function getSpec(edition, preset) {
    if (preset === "published" && SPECS_PUBLISHED[edition]) {
      return SPECS_PUBLISHED[edition];
    }
    return SPECS[edition];
  }

  function buildProtectedMask(text) {
    const mask = new Array(text.length).fill(false);
    for (const pat of PROTECT_PATTERNS) {
      pat.lastIndex = 0;
      let m;
      while ((m = pat.exec(text)) !== null) {
        for (let i = m.index; i < m.index + m[0].length; i++) {
          mask[i] = true;
        }
        if (m.index === pat.lastIndex) pat.lastIndex++;
      }
    }
    return mask;
  }

  function neighborHasCJK(text, idx, win) {
    const start = Math.max(0, idx - win);
    const end = Math.min(text.length, idx + win + 1);
    const snippet = text.slice(start, idx) + text.slice(idx + 1, end);
    return CJK_RE.test(snippet);
  }

  function shouldSkipPunctPara(text) {
    const s = text.trim();
    if (!s) return true;
    const cjk = (s.match(CJK_GLOBAL_RE) || []).length;
    const latin = (s.match(LATIN_GLOBAL_RE) || []).length;
    if (cjk === 0) return true;
    if (latin > cjk * 4 && !/^(摘|关键|图|表)/.test(s)) return true;
    return false;
  }

  function countChineseWords(text) {
    const cjk = (text.match(CJK_GLOBAL_RE) || []).length;
    const words = (text.match(/[A-Za-z0-9]+/g) || []).length;
    return cjk + words;
  }

  function detectHeadingLevel(text, edition) {
    const s = text.trim();
    if (!s || s.length > 80) return null;
    if (edition === "zh") {
      if (/^[一二三四五六七八九十]+、/.test(s)) return "h1";
      if (/^（[一二三四五六七八九十]+）/.test(s)) return "h2";
      if (/^\d+[.．]\s*[^\d]/.test(s)) return "h3";
      return null;
    }
    if (/^\d+\.\d+\.\d+\s+/.test(s)) return "h3";
    if (/^\d+\.\d+\s+/.test(s)) return "h2";
    if (/^\d+\.?\s+[A-Z]/.test(s) && s.split(/\s+/).length <= 16) return "h1";
    return null;
  }

  root.CMC_RULES = {
    CJK_RE,
    CJK_GLOBAL_RE,
    LATIN_GLOBAL_RE,
    FW_ALNUM_RE,
    ZH_CONFUSABLE_RULES,
    EN_TERM_RULES,
    SPECS,
    SPECS_PUBLISHED,
    getSpec,
    buildProtectedMask,
    neighborHasCJK,
    shouldSkipPunctPara,
    countChineseWords,
    detectHeadingLevel
  };
})(typeof window !== "undefined" ? window : globalThis);
