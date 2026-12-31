/* 纯浏览器端 OOXML (.docx) 解析、审计、排版与原生修订模式/批注写入引擎 */
(function (root) {
  "use strict";

  const W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main";
  const R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
  const XML_NS = "http://www.w3.org/XML/1998/namespace";
  const CT_NS = "http://schemas.openxmlformats.org/package/2006/content-types";
  const REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships";
  const COMMENTS_REL_TYPE =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/comments";
  const COMMENTS_CONTENT_TYPE =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.comments+xml";
  const FOOTNOTES_REL_TYPE =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes";
  const FOOTNOTES_CONTENT_TYPE =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml";
  const ENDNOTES_REL_TYPE =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/endnotes";
  const ENDNOTES_CONTENT_TYPE =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.endnotes+xml";
  const FOOTER_REL_TYPE =
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/footer";
  const FOOTER_CONTENT_TYPE =
    "application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml";

  function wEl(xmlDoc, localName) {
    return xmlDoc.createElementNS(W_NS, `w:${localName}`);
  }

  function wChildren(parent, localName) {
    const out = [];
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === localName) {
        out.push(n);
      }
    }
    return out;
  }

  function wFirst(parent, localName) {
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === localName) {
        return n;
      }
    }
    return null;
  }

  function getParagraphText(pEl) {
    const parts = [];
    const nodes = pEl.getElementsByTagNameNS(W_NS, "t");
    for (let i = 0; i < nodes.length; i++) {
      // Skip deleted text if document already has Track Changes
      let cur = nodes[i].parentNode;
      let inDel = false;
      while (cur && cur !== pEl) {
        if (cur.namespaceURI === W_NS && cur.localName === "del") {
          inDel = true;
          break;
        }
        cur = cur.parentNode;
      }
      if (!inDel) parts.push(nodes[i].textContent || "");
    }
    return parts.join("");
  }

  function hasComplexInline(pEl) {
    const tags = [
      "drawing",
      "pict",
      "object",
      "fldChar",
      "hyperlink",
      "ins",
      "del"
    ];
    for (const tag of tags) {
      if (pEl.getElementsByTagNameNS(W_NS, tag).length > 0) return true;
    }
    return false;
  }

  function snippetAround(text, start, end) {
    const s = Math.max(0, start - 10);
    const e = Math.min(text.length, end + 10);
    return {
      before: text.slice(s, start),
      after: text.slice(end, e)
    };
  }

  function parseXml(str) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(str, "application/xml");
    const err = doc.getElementsByTagName("parsererror")[0];
    if (err) {
      throw new Error("XML 解析失败：" + (err.textContent || "").slice(0, 120));
    }
    return doc;
  }

  function serializeXml(doc) {
    const raw = new XMLSerializer().serializeToString(doc);
    return raw.startsWith("<?xml")
      ? raw
      : `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n${raw}`;
  }

  function getOrCreateChild(xmlDoc, parent, localName, prepend) {
    let el = wFirst(parent, localName);
    if (!el) {
      el = wEl(xmlDoc, localName);
      if (prepend && parent.firstChild) {
        parent.insertBefore(el, parent.firstChild);
      } else {
        parent.appendChild(el);
      }
    }
    return el;
  }

  // Strict OOXML CT_RPr element ordering (required by Word/WPS so sz/b/rFonts are never ignored)
  const RPR_ORDER = [
    "rStyle",
    "rFonts",
    "b",
    "bCs",
    "i",
    "iCs",
    "caps",
    "smallCaps",
    "strike",
    "dstrike",
    "outline",
    "shadow",
    "emboss",
    "imprint",
    "noProof",
    "snapToGrid",
    "vanish",
    "webHidden",
    "color",
    "spacing",
    "w",
    "kern",
    "position",
    "sz",
    "szCs",
    "highlight",
    "u",
    "effect",
    "bdr",
    "shd",
    "fitText",
    "vertAlign",
    "rtl",
    "cs",
    "em",
    "lang",
    "eastAsianLayout",
    "specVanish",
    "oMath"
  ];

  // Strict OOXML CT_PPr element ordering
  const PPR_ORDER = [
    "pStyle",
    "keepNext",
    "keepLines",
    "pageBreakBefore",
    "framePr",
    "widowControl",
    "numPr",
    "suppressLineNumbers",
    "pBdr",
    "shd",
    "tabs",
    "suppressAutoHyphens",
    "kinsoku",
    "wordWrap",
    "overflowPunct",
    "topLinePunct",
    "autoSpaceDE",
    "autoSpaceDN",
    "bidi",
    "adjustRightInd",
    "snapToGrid",
    "spacing",
    "ind",
    "contextualSpacing",
    "mirrorIndents",
    "suppressOverlap",
    "jc",
    "textDirection",
    "textAlignment",
    "textboxTightWrap",
    "outlineLvl",
    "divId",
    "cnfStyle",
    "rPr",
    "sectPr",
    "pPrChange"
  ];

  // Strict OOXML CT_SectPr element ordering
  const SECTPR_ORDER = [
    "headerReference",
    "footerReference",
    "footnotePr",
    "endnotePr",
    "type",
    "pgSz",
    "pgMar",
    "paperSrc",
    "pgBorders",
    "lnNumType",
    "pgNumType",
    "cols",
    "formProt",
    "vAlign",
    "noEndnote",
    "titlePg",
    "textDirection",
    "bidi",
    "rtlGutter",
    "docGrid",
    "printerSettings",
    "sectPrChange"
  ];

  function sortChildrenByOrder(parent, order) {
    const rank = new Map();
    order.forEach((name, idx) => rank.set(name, idx));
    const nodes = [];
    for (let i = 0; i < parent.childNodes.length; i++) {
      const n = parent.childNodes[i];
      if (n.nodeType === 1) nodes.push(n);
    }
    nodes.sort((a, b) => {
      const ra = a.namespaceURI === W_NS && rank.has(a.localName) ? rank.get(a.localName) : 999;
      const rb = b.namespaceURI === W_NS && rank.has(b.localName) ? rank.get(b.localName) : 999;
      return ra - rb;
    });
    for (const n of nodes) parent.appendChild(n);
  }

  function isSymbolOrEmojiRun(rEl) {
    const rPr = wFirst(rEl, "rPr");
    if (rPr) {
      const rFonts = wFirst(rPr, "rFonts");
      if (rFonts) {
        const asc = rFonts.getAttributeNS(W_NS, "ascii") || rFonts.getAttribute("w:ascii") || "";
        const hAnsi = rFonts.getAttributeNS(W_NS, "hAnsi") || rFonts.getAttribute("w:hAnsi") || "";
        if (/Emoji|Symbol|Wingdings|Webdings/i.test(asc) || /Emoji|Symbol|Wingdings|Webdings/i.test(hAnsi)) {
          return true;
        }
      }
    }
    const tNodes = rEl.getElementsByTagNameNS(W_NS, "t");
    let txt = "";
    for (let i = 0; i < tNodes.length; i++) txt += tNodes[i].textContent || "";
    const trimmed = txt.trim();
    if (trimmed && /^[✉\u2709\u2600-\u27bf\ufe0f]+$/.test(trimmed)) return true;
    return false;
  }

  function setRunStyle(xmlDoc, rPr, opts, skipFonts) {
    if (!skipFonts && (opts.asciiFont || opts.eastAsiaFont)) {
      const rFonts = getOrCreateChild(xmlDoc, rPr, "rFonts", true);
      // 清除主题字体属性，避免 Word/WPS 用 Theme 字体覆盖显式设置的字体
      for (const themeAttr of ["asciiTheme", "hAnsiTheme", "eastAsiaTheme", "cstheme"]) {
        rFonts.removeAttributeNS(W_NS, themeAttr);
        rFonts.removeAttribute(`w:${themeAttr}`);
      }
      if (opts.asciiFont) {
        rFonts.setAttributeNS(W_NS, "w:ascii", opts.asciiFont);
        rFonts.setAttributeNS(W_NS, "w:hAnsi", opts.asciiFont);
        rFonts.setAttributeNS(W_NS, "w:cs", opts.asciiFont);
      }
      if (opts.eastAsiaFont) {
        rFonts.setAttributeNS(W_NS, "w:eastAsia", opts.eastAsiaFont);
      }
    }
    if (typeof opts.bold === "boolean") {
      for (const tag of ["b", "bCs"]) {
        const existing = wFirst(rPr, tag);
        if (opts.bold) {
          const el = existing || wEl(xmlDoc, tag);
          if (!existing) rPr.appendChild(el);
          el.removeAttributeNS(W_NS, "val");
          el.removeAttribute("w:val");
        } else {
          // 显式写 val="0" 以覆盖段落样式继承的加粗
          const el = existing || wEl(xmlDoc, tag);
          if (!existing) rPr.appendChild(el);
          el.setAttributeNS(W_NS, "w:val", "0");
        }
      }
    }
    if (opts.color) {
      const col = getOrCreateChild(xmlDoc, rPr, "color", false);
      col.setAttributeNS(W_NS, "w:val", opts.color.replace(/^#/, ""));
      col.removeAttributeNS(W_NS, "themeColor");
      col.removeAttribute("w:themeColor");
      col.removeAttributeNS(W_NS, "themeShade");
      col.removeAttribute("w:themeShade");
      col.removeAttributeNS(W_NS, "themeTint");
      col.removeAttribute("w:themeTint");
    }
    if (typeof opts.sizePt === "number") {
      const halfPt = String(Math.round(opts.sizePt * 2));
      for (const tag of ["sz", "szCs"]) {
        const el = getOrCreateChild(xmlDoc, rPr, tag, false);
        el.setAttributeNS(W_NS, "w:val", halfPt);
      }
    }
    sortChildrenByOrder(rPr, RPR_ORDER);
  }

  function setParaStyle(xmlDoc, pEl, opts) {
    const pPr = getOrCreateChild(xmlDoc, pEl, "pPr", true);
    if (opts.keepNext) {
      getOrCreateChild(xmlDoc, pPr, "keepNext", false);
    }
    if (opts.clearShading) {
      const oldShd = wFirst(pPr, "shd");
      if (oldShd) pPr.removeChild(oldShd);
    } else if (opts.shading) {
      const shd = getOrCreateChild(xmlDoc, pPr, "shd", false);
      shd.setAttributeNS(W_NS, "w:val", "clear");
      shd.setAttributeNS(W_NS, "w:color", "auto");
      shd.setAttributeNS(W_NS, "w:fill", opts.shading.replace(/^#/, ""));
    }
    if (opts.lineSpacing || opts.spaceBefore !== undefined || opts.spaceAfter !== undefined) {
      // 关闭文档网格对齐，避免行距被 linePitch 拉伸导致页数暴涨
      const snap = getOrCreateChild(xmlDoc, pPr, "snapToGrid", false);
      snap.setAttributeNS(W_NS, "w:val", "0");
      const spacing = getOrCreateChild(xmlDoc, pPr, "spacing", false);
      if (opts.lineSpacing) {
        spacing.setAttributeNS(W_NS, "w:line", String(opts.lineSpacing));
        spacing.setAttributeNS(W_NS, "w:lineRule", "auto");
      }
      if (opts.spaceBefore !== undefined) {
        spacing.setAttributeNS(W_NS, "w:before", String(opts.spaceBefore));
      }
      if (opts.spaceAfter !== undefined) {
        spacing.setAttributeNS(W_NS, "w:after", String(opts.spaceAfter));
      }
    }
    if (opts.jc) {
      const jc = getOrCreateChild(xmlDoc, pPr, "jc", false);
      jc.setAttributeNS(W_NS, "w:val", opts.jc);
    }
    if (opts.hangingTwips !== undefined && opts.hangingTwips > 0) {
      const ind = getOrCreateChild(xmlDoc, pPr, "ind", false);
      ind.removeAttributeNS(W_NS, "firstLine");
      ind.removeAttribute("w:firstLine");
      ind.removeAttributeNS(W_NS, "firstLineChars");
      ind.removeAttribute("w:firstLineChars");
      ind.removeAttributeNS(W_NS, "hangingChars");
      ind.removeAttribute("w:hangingChars");
      ind.setAttributeNS(W_NS, "w:left", String(opts.hangingTwips));
      ind.setAttributeNS(W_NS, "w:hanging", String(opts.hangingTwips));
    } else if (opts.firstLineChars !== undefined) {
      const ind = getOrCreateChild(xmlDoc, pPr, "ind", false);
      ind.removeAttributeNS(W_NS, "hanging");
      ind.removeAttribute("w:hanging");
      ind.removeAttributeNS(W_NS, "hangingChars");
      ind.removeAttribute("w:hangingChars");
      if (opts.firstLineChars === 0) {
        ind.removeAttributeNS(W_NS, "firstLineChars");
        ind.removeAttribute("w:firstLineChars");
        ind.setAttributeNS(W_NS, "w:firstLine", "0");
      } else {
        const pt = typeof opts.sizePt === "number" ? opts.sizePt : 10.5;
        const twips = opts.firstLineTwips || Math.round((opts.firstLineChars / 100) * pt * 20);
        ind.setAttributeNS(W_NS, "w:firstLineChars", String(opts.firstLineChars));
        ind.setAttributeNS(W_NS, "w:firstLine", String(twips));
      }
    } else if (opts.firstLineTwips !== undefined) {
      const ind = getOrCreateChild(xmlDoc, pPr, "ind", false);
      ind.removeAttributeNS(W_NS, "firstLineChars");
      ind.removeAttribute("w:firstLineChars");
      ind.removeAttributeNS(W_NS, "hanging");
      ind.removeAttribute("w:hanging");
      ind.removeAttributeNS(W_NS, "hangingChars");
      ind.removeAttribute("w:hangingChars");
      ind.setAttributeNS(W_NS, "w:firstLine", String(opts.firstLineTwips));
    }
    sortChildrenByOrder(pPr, PPR_ORDER);
  }

  function applyPageSetup(xmlDoc, body, spec) {
    if (!spec || !spec.pgMar) return;
    const sectList = [];
    const allSect = body.getElementsByTagNameNS(W_NS, "sectPr");
    for (let i = 0; i < allSect.length; i++) sectList.push(allSect[i]);
    if (sectList.length === 0) {
      const s = wEl(xmlDoc, "sectPr");
      body.appendChild(s);
      sectList.push(s);
    }
    for (const sect of sectList) {
      if (spec.pgSz) {
        const pgSz = getOrCreateChild(xmlDoc, sect, "pgSz", false);
        pgSz.setAttributeNS(W_NS, "w:w", String(spec.pgSz.w));
        pgSz.setAttributeNS(W_NS, "w:h", String(spec.pgSz.h));
      }
      const pgMar = getOrCreateChild(xmlDoc, sect, "pgMar", false);
      for (const [k, v] of Object.entries(spec.pgMar)) {
        pgMar.setAttributeNS(W_NS, `w:${k}`, String(v));
      }
      const cols = getOrCreateChild(xmlDoc, sect, "cols", false);
      const numCols = spec.cols && spec.cols > 1 ? spec.cols : 1;
      cols.setAttributeNS(W_NS, "w:num", String(numCols));
      if (numCols > 1) {
        cols.setAttributeNS(W_NS, "w:space", String(spec.colSpace || 340));
      } else {
        cols.setAttributeNS(W_NS, "w:space", "720");
      }
      sortChildrenByOrder(sect, SECTPR_ORDER);
    }
  }

  function applyThreeLineTable(xmlDoc, tblEl, topPt, midPt, bottomPt) {
    const sz = (pt) => String(Math.round(pt * 8));
    const tblPr = getOrCreateChild(xmlDoc, tblEl, "tblPr", true);
    const oldBorders = wFirst(tblPr, "tblBorders");
    if (oldBorders) tblPr.removeChild(oldBorders);
    const borders = wEl(xmlDoc, "tblBorders");
    const defs = [
      ["top", topPt],
      ["left", null],
      ["bottom", bottomPt],
      ["right", null],
      ["insideH", null],
      ["insideV", null]
    ];
    for (const [side, pt] of defs) {
      const el = wEl(xmlDoc, side);
      if (pt === null) {
        el.setAttributeNS(W_NS, "w:val", "none");
      } else {
        el.setAttributeNS(W_NS, "w:val", "single");
        el.setAttributeNS(W_NS, "w:sz", sz(pt));
        el.setAttributeNS(W_NS, "w:space", "0");
        el.setAttributeNS(W_NS, "w:color", "000000");
      }
      borders.appendChild(el);
    }
    tblPr.appendChild(borders);

    const rows = wChildren(tblEl, "tr");
    rows.forEach((tr, rIdx) => {
      const cells = wChildren(tr, "tc");
      cells.forEach((tc) => {
        const tcPr = getOrCreateChild(xmlDoc, tc, "tcPr", true);
        const old = wFirst(tcPr, "tcBorders");
        if (old) tcPr.removeChild(old);
        const cb = wEl(xmlDoc, "tcBorders");
        for (const side of ["top", "left", "bottom", "right"]) {
          const el = wEl(xmlDoc, side);
          if (rIdx === 0 && side === "bottom") {
            el.setAttributeNS(W_NS, "w:val", "single");
            el.setAttributeNS(W_NS, "w:sz", sz(midPt));
            el.setAttributeNS(W_NS, "w:space", "0");
            el.setAttributeNS(W_NS, "w:color", "000000");
          } else {
            el.setAttributeNS(W_NS, "w:val", "none");
          }
          cb.appendChild(el);
        }
        tcPr.appendChild(cb);
      });
    });
  }

  function scanParagraphPunct(text, pIdx, rules, addIssue) {
    if (rules.shouldSkipPunctPara(text)) return;
    const mask = rules.buildProtectedMask(text);

    // 1. 省略号 & 破折号（先检查并加入 mask，避免句点重复计数）
    const ellipsisRe = /\.{3,}|。{3,}/g;
    let m;
    while ((m = ellipsisRe.exec(text)) !== null) {
      if (!mask[m.index]) {
        const ctx = snippetAround(text, m.index, m.index + m[0].length);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: m.index,
          end: m.index + m[0].length,
          found: m[0],
          suggest: "……",
          before: ctx.before,
          after: ctx.after,
          message: "GB/T 15834：中文省略号应为占两格的“……”"
        });
        for (let i = m.index; i < m.index + m[0].length; i++) mask[i] = true;
      }
    }
    const dashRe = /--+/g;
    while ((m = dashRe.exec(text)) !== null) {
      if (!mask[m.index] && rules.neighborHasCJK(text, m.index, 3)) {
        const ctx = snippetAround(text, m.index, m.index + m[0].length);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: m.index,
          end: m.index + m[0].length,
          found: m[0],
          suggest: "——",
          before: ctx.before,
          after: ctx.after,
          message: "GB/T 15834：中文破折号应为占两格的“——”"
        });
        for (let i = m.index; i < m.index + m[0].length; i++) mask[i] = true;
      }
    }

    // 2. 中文语境半角标点与括号、直引号
    const hwMap = { ",": "，", ".": "。", ";": "；", ":": "：", "?": "？", "!": "！" };
    for (let i = 0; i < text.length; i++) {
      if (mask[i]) continue;
      const ch = text[i];
      if (hwMap[ch] && rules.neighborHasCJK(text, i, 2)) {
        if (ch === ".") {
          // 保护序号/单位编号后的半角小圆点（如 (1.山东...、（1. 山东...、；2.北京...、1.1.概述、1.未使用）
          if (i > 0 && /\d/.test(text[i - 1])) {
            let j = i - 1;
            while (j >= 0 && /[\d.]/.test(text[j])) j--;
            if (j < 0 || /[\s(（;；,，、:：\[【]/.test(text[j])) continue;
          }
          // 保护中文段落内的英文缩写句点（如 No. 2025、Vol. 5、et al.、Dr. Li、Fig. 1）
          if (i > 0 && /[A-Za-z]/.test(text[i - 1]) && i + 1 < text.length && /[A-Za-z0-9\s]/.test(text[i + 1])) {
            continue;
          }
        }
        if (ch === "," && i > 0 && i + 1 < text.length && /\d/.test(text[i - 1]) && /\d/.test(text[i + 1])) {
          continue; // 保护作者多单位角标如 张其成2,3* 或文献连引 [1,2] 中的半角逗号
        }
        const ctx = snippetAround(text, i, i + 1);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: i,
          end: i + 1,
          found: ch,
          suggest: hwMap[ch],
          before: ctx.before,
          after: ctx.after,
          message: `中文语境误用半角标点 “${ch}”，应改为全角 “${hwMap[ch]}”`
        });
      } else if ((ch === "(" || ch === ")") && rules.neighborHasCJK(text, i, 3)) {
        const rep = ch === "(" ? "（" : "）";
        const ctx = snippetAround(text, i, i + 1);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: i,
          end: i + 1,
          found: ch,
          suggest: rep,
          before: ctx.before,
          after: ctx.after,
          message: `中文语境误用半角括号 “${ch}”，应改为全角 “${rep}”`
        });
      } else if ((ch === '"' || ch === "'") && rules.neighborHasCJK(text, i, 3)) {
        const ctx = snippetAround(text, i, i + 1);
        addIssue({
          category: "punct",
          action: "comment",
          paraIdx: pIdx,
          start: i,
          end: i + 1,
          found: ch,
          suggest: "“” / ‘’",
          before: ctx.before,
          after: ctx.after,
          message: "中文正文建议使用弯引号（“” / ‘’），请检查左右配对闭合"
        });
      }
    }

    // 3. 连续重复标点
    const dupRe = /([，。；：？！、])\1+/g;
    while ((m = dupRe.exec(text)) !== null) {
      const ctx = snippetAround(text, m.index, m.index + m[0].length);
      addIssue({
        category: "punct",
        action: "revise",
        paraIdx: pIdx,
        start: m.index,
        end: m.index + m[0].length,
        found: m[0],
        suggest: m[1],
        before: ctx.before,
        after: ctx.after,
        message: `检测到重复标点 “${m[0]}”，建议保留单个 “${m[1]}”`
      });
    }

    // 4. 全角数字/字母
    rules.FW_ALNUM_RE.lastIndex = 0;
    while ((m = rules.FW_ALNUM_RE.exec(text)) !== null) {
      const hw = String.fromCharCode(m[0].charCodeAt(0) - 0xfee0);
      const ctx = snippetAround(text, m.index, m.index + 1);
      addIssue({
        category: "punct",
        action: "revise",
        paraIdx: pIdx,
        start: m.index,
        end: m.index + 1,
        found: m[0],
        suggest: hw,
        before: ctx.before,
        after: ctx.after,
        message: `检测到全角字符 “${m[0]}”，建议改为半角 “${hw}”`
      });
    }

    // 5. 配对检查（可确定性定位的重复/反向/冒号漏开引号直接修订，其余保留批注）
    const pairs = [
      ["“", "”", "双引号"],
      ["‘", "’", "单引号"],
      ["（", "）", "全角括号"],
      ["《", "》", "书名号"]
    ];
    for (const [openCh, closeCh, label] of pairs) {
      let oc = text.split(openCh).length - 1;
      let cc = text.split(closeCh).length - 1;
      if (oc === cc) continue;

      let fixedCount = 0;
      if (openCh === "“" && closeCh === "”") {
        // 5a. 连续重复的同向引号（如 ““ 或 ””）直接删除多余的一个
        const dupPositions = new Set();
        for (let i = 1; i < text.length && oc !== cc; i++) {
          if (text[i] === closeCh && text[i - 1] === closeCh && cc > oc) {
            dupPositions.add(i);
            const ctx = snippetAround(text, i, i + 1);
            addIssue({
              category: "punct",
              action: "revise",
              paraIdx: pIdx,
              start: i,
              end: i + 1,
              found: closeCh,
              suggest: "",
              before: ctx.before,
              after: ctx.after,
              message: `检测到连续重复的右双引号 “${closeCh}${closeCh}”，已自动删除多余的一个。`
            });
            cc--;
            fixedCount++;
          } else if (text[i] === openCh && text[i - 1] === openCh && oc > cc) {
            dupPositions.add(i);
            const ctx = snippetAround(text, i, i + 1);
            addIssue({
              category: "punct",
              action: "revise",
              paraIdx: pIdx,
              start: i,
              end: i + 1,
              found: openCh,
              suggest: "",
              before: ctx.before,
              after: ctx.after,
              message: `检测到连续重复的左双引号 “${openCh}${openCh}”，已自动删除多余的一个。`
            });
            oc--;
            fixedCount++;
          }
        }

        // 5b. 收集剩余引号序列，处理确定的反向引号或冒号后漏开左引号
        const qList = [];
        for (let i = 0; i < text.length; i++) {
          if (dupPositions.has(i)) continue;
          if (text[i] === openCh || text[i] === closeCh) qList.push({ pos: i, ch: text[i] });
        }

        // 若 cc - oc === 1，检查唯一的未配对右引号前是否有明确的冒号引出词（如 说：/载：/称：/云：/曰：/指出：）
        if (cc - oc === 1) {
          let depth = 0;
          let unmatchedClosePos = -1;
          for (const q of qList) {
            if (q.ch === openCh) depth++;
            else if (depth > 0) depth--;
            else {
              unmatchedClosePos = q.pos;
              break;
            }
          }
          if (unmatchedClosePos > 0) {
            // 在上一个引号之后、unmatchedClosePos 之前寻找最后一个中文冒号 “：”
            let searchStart = 0;
            for (const q of qList) {
              if (q.pos < unmatchedClosePos) searchStart = q.pos + 1;
            }
            const segBefore = text.slice(searchStart, unmatchedClosePos);
            const colonRel = segBefore.lastIndexOf("：");
            if (colonRel !== -1 && colonRel < segBefore.length - 1) {
              const colonPos = searchStart + colonRel;
              const prevChar = colonPos > 0 ? text[colonPos - 1] : "";
              if (/[\u4e00-\u9fff]/.test(prevChar)) {
                const ctx = snippetAround(text, colonPos, colonPos + 1);
                addIssue({
                  category: "punct",
                  action: "revise",
                  paraIdx: pIdx,
                  start: colonPos,
                  end: colonPos + 1,
                  found: "：",
                  suggest: "：“",
                  before: ctx.before,
                  after: ctx.after,
                  message: `本段双引号少 1 个左引号，已在冒号 “：” 后自动补齐 ““” 以匹配闭合引号。`
                });
                oc++;
                fixedCount++;
              }
            }
          }
        }

        // 5c. 偶数失配时（如 ”甲” 或 “甲“），直接将反向引号翻正
        if (oc !== cc && (oc + cc) % 2 === 0) {
          if (cc > oc) {
            let depth = 0;
            for (let qi = 0; qi < qList.length && cc > oc; qi++) {
              const q = qList[qi];
              if (q.ch === openCh) {
                depth++;
              } else if (depth > 0) {
                depth--;
              } else {
                const ctx = snippetAround(text, q.pos, q.pos + 1);
                addIssue({
                  category: "punct",
                  action: "revise",
                  paraIdx: pIdx,
                  start: q.pos,
                  end: q.pos + 1,
                  found: closeCh,
                  suggest: openCh,
                  before: ctx.before,
                  after: ctx.after,
                  message: `检测到反向右双引号 “${closeCh}”，已自动修正为左双引号 “${openCh}”。`
                });
                oc++;
                cc--;
                depth++;
                fixedCount++;
              }
            }
          } else if (oc > cc) {
            let depth = 0;
            for (let qi = qList.length - 1; qi >= 0 && oc > cc; qi--) {
              const q = qList[qi];
              if (q.ch === closeCh) {
                depth++;
              } else if (depth > 0) {
                depth--;
              } else {
                const ctx = snippetAround(text, q.pos, q.pos + 1);
                addIssue({
                  category: "punct",
                  action: "revise",
                  paraIdx: pIdx,
                  start: q.pos,
                  end: q.pos + 1,
                  found: openCh,
                  suggest: closeCh,
                  before: ctx.before,
                  after: ctx.after,
                  message: `检测到未闭合的反向左双引号 “${openCh}”，已自动修正为右双引号 “${closeCh}”。`
                });
                cc++;
                oc--;
                depth++;
                fixedCount++;
              }
            }
          }
        }
      }

      if (oc !== cc) {
        addIssue({
          category: "punct",
          action: "comment",
          paraIdx: pIdx,
          start: null,
          end: null,
          found: `${openCh}×${oc} / ${closeCh}×${cc}`,
          suggest: "检查配对闭合",
          before: text.slice(0, 32),
          after: text.length > 32 ? "…" : "",
          message: `本段${label}数量不匹配（${openCh}${oc}个，${closeCh}${cc}个）${fixedCount ? `（已自动修复 ${fixedCount} 处）` : ""}，因无法唯一确定其余闭合位置，请核对`
        });
      }
    }
  }

  function scanParagraphWords(text, pIdx, edition, rules, addIssue) {
    if (!text.trim()) return;
    if (edition === "zh") {
      for (const rule of rules.ZH_CONFUSABLE_RULES) {
        rule.pattern.lastIndex = 0;
        let m;
        while ((m = rule.pattern.exec(text)) !== null) {
          const replacement =
            rule.replace !== null
              ? m[0].replace(new RegExp(rule.pattern.source), rule.replace)
              : null;
          const ctx = snippetAround(text, m.index, m.index + m[0].length);
          addIssue({
            category: "term",
            action: rule.action === "revise" && replacement !== null ? "revise" : "comment",
            paraIdx: pIdx,
            start: replacement !== null ? m.index : null,
            end: replacement !== null ? m.index + m[0].length : null,
            found: m[0],
            suggest: replacement || "请人工核对",
            before: ctx.before,
            after: ctx.after,
            message: rule.message
          });
          if (m.index === rule.pattern.lastIndex) rule.pattern.lastIndex++;
        }
      }
      // 编辑部红线词表（只标红批注提醒，严禁自动替换）
      if (rules.ZH_REDLINE_RULES) {
        for (const rule of rules.ZH_REDLINE_RULES) {
          rule.pattern.lastIndex = 0;
          let m;
          while ((m = rule.pattern.exec(text)) !== null) {
            const ctx = snippetAround(text, m.index, m.index + m[0].length);
            addIssue({
              category: "term",
              action: "comment",
              paraIdx: pIdx,
              start: null,
              end: null,
              found: m[0],
              suggest: "人工把关（不自动替换）",
              before: ctx.before,
              after: ctx.after,
              message: rule.message
            });
            if (m.index === rule.pattern.lastIndex) rule.pattern.lastIndex++;
          }
        }
      }
    } else {
      for (const rule of rules.EN_TERM_RULES) {
        rule.pattern.lastIndex = 0;
        let m;
        while ((m = rule.pattern.exec(text)) !== null) {
          const ctx = snippetAround(text, m.index, m.index + m[0].length);
          addIssue({
            category: "term",
            action: "comment",
            paraIdx: pIdx,
            start: null,
            end: null,
            found: m[0],
            suggest: "请按语境核对",
            before: ctx.before,
            after: ctx.after,
            message: rule.message
          });
          if (m.index === rule.pattern.lastIndex) rule.pattern.lastIndex++;
        }
      }
      // 英文编校红线（PAP 责编审校表 + 禁用词表：只批注不自动替换）
      if (rules.EN_REDLINE_RULES) {
        for (const rule of rules.EN_REDLINE_RULES) {
          if (rule.skipIfParaHas && rule.skipIfParaHas.test(text)) continue;
          rule.pattern.lastIndex = 0;
          let m;
          while ((m = rule.pattern.exec(text)) !== null) {
            const ctx = snippetAround(text, m.index, m.index + m[0].length);
            addIssue({
              category: "term",
              action: "comment",
              paraIdx: pIdx,
              start: null,
              end: null,
              found: m[0],
              suggest: "人工把关（不自动替换）",
              before: ctx.before,
              after: ctx.after,
              message: rule.message
            });
            if (m.index === rule.pattern.lastIndex) rule.pattern.lastIndex++;
          }
        }
      }
    }
    // FMT-004：阿拉伯数字与计量单位间补 1 个半角空格（不触碰 % / ℃ / URL / DOI）
    const mask = rules.buildProtectedMask ? rules.buildProtectedMask(text) : [];
    const unitSpaceRe = /(\d)(mg|mL|min|kg|cm|mm|μg|μm|mmol|kPa)\b/g;
    let um;
    while ((um = unitSpaceRe.exec(text)) !== null) {
      if (mask[um.index] || mask[um.index + 1]) continue;
      const ctx = snippetAround(text, um.index, um.index + um[0].length);
      addIssue({
        category: "punct",
        action: "revise",
        paraIdx: pIdx,
        start: um.index,
        end: um.index + um[0].length,
        found: um[0],
        suggest: `${um[1]} ${um[2]}`,
        before: ctx.before,
        after: ctx.after,
        message: `量与单位规范（FMT-004）：数字与计量单位之间应留 1 个半角空格（${um[0]} → ${um[1]} ${um[2]}；不改动数值与单位本身）。`
      });
    }
  }

  // 全文用词一致性检查（源自编辑部《常见错字和术语表》）
  function scanDocConsistency(paragraphs, edition, addIssue) {
    const texts = paragraphs.map(getParagraphText);
    const full = texts.join("\n");
    if (edition === "zh") {
      if (full.includes("气血两亏") && full.includes("气血两虚")) {
        const idx = texts.findIndex((t) => t.includes("气血两亏"));
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: idx >= 0 ? idx : 0,
          found: "气血两亏 / 气血两虚",
          suggest: "全文统一（国标常用“气血两虚”）",
          before: "",
          after: "",
          message: "全文一致性提示：同时出现“气血两亏”与“气血两虚”，建议统一写法（中医证候国标常用“气血两虚”）。"
        });
      }
      if (full.includes("湿热下注症") && full.includes("湿热下注证")) {
        const idx = texts.findIndex((t) => t.includes("湿热下注症"));
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: idx >= 0 ? idx : 0,
          found: "湿热下注症 / 湿热下注证",
          suggest: "区分证候（证）与症状（症）",
          before: "",
          after: "",
          message: "全文一致性提示：同时出现“湿热下注症”与“湿热下注证”，请结合语境核对（证候用“证”，症状用“症”）。"
        });
      }
    } else {
      // 跳过引号内直引与参考文献后检查 meridian / channel 混用与世纪连字符混用
      let bodyOnly = "";
      let firstChannelIdx = -1;
      let firstCentIdx = -1;
      for (let i = 0; i < texts.length; i++) {
        const t = texts[i].trim();
        if (/^References?\s*$/i.test(t)) break;
        const stripped = t.replace(/["“][^"”]*["”]/g, " ");
        bodyOnly += stripped + "\n";
        if (firstChannelIdx === -1 && /\bchannel\b/i.test(stripped)) firstChannelIdx = i;
        if (firstCentIdx === -1 && /\b\d{1,2}(?:st|nd|rd|th)-century\b/i.test(stripped)) firstCentIdx = i;
      }
      if (/\bmeridians?\b/i.test(bodyOnly) && /\bchannels?\b/i.test(bodyOnly)) {
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: firstChannelIdx >= 0 ? firstChannelIdx : 0,
          found: "meridian / channel",
          suggest: "全文统一（WHO 2022 多用 meridian）",
          before: "",
          after: "",
          message: "英文刊一致性提示：正文同时出现 meridian 与 channel（直引原文除外），建议全文统一（WHO 2022 标准多用 meridian）。"
        });
      }
      if (/\b\d{1,2}(?:st|nd|rd|th)\s+century\b/i.test(bodyOnly) && /\b\d{1,2}(?:st|nd|rd|th)-century\b/i.test(bodyOnly)) {
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: firstCentIdx >= 0 ? firstCentIdx : 0,
          found: "XXth century / XXth-century",
          suggest: "名词前作定语加连字符，单讲时间不加",
          before: "",
          after: "",
          message: "英文刊一致性提示：文中同时出现不带与带连字符的世纪写法，请核对句法位置（如 in the 18th century vs. 18th-century text）。"
        });
      }
    }
  }

  function isInsideTableCell(pEl) {
    let cur = pEl.parentNode;
    while (cur) {
      if (cur.nodeType === 1 && cur.namespaceURI === W_NS && cur.localName === "tc") {
        return true;
      }
      cur = cur.parentNode;
    }
    return false;
  }

  function extractXmlText(zip, path) {
    const entry = zip.file(path);
    if (!entry) return Promise.resolve("");
    return entry.async("string").then((xmlStr) => {
      try {
        const doc = parseXml(xmlStr);
        if (path === "word/endnotes.xml") {
          const notes = doc.getElementsByTagNameNS(W_NS, "endnote");
          const lines = [];
          let seq = 0;
          for (let i = 0; i < notes.length; i++) {
            const n = notes[i];
            const type = n.getAttributeNS(W_NS, "type") || n.getAttribute("w:type") || "";
            if (type === "separator" || type === "continuationSeparator") continue;
            const ps = n.getElementsByTagNameNS(W_NS, "p");
            for (let pi = 0; pi < ps.length; pi++) {
              const txt = extractNoteParagraphText(ps[pi], () => String(++seq)).trim();
              if (txt) lines.push(txt);
            }
          }
          return lines.join("\n");
        }
        const nodes = doc.getElementsByTagNameNS(W_NS, "t");
        const parts = [];
        for (let i = 0; i < nodes.length; i++) parts.push(nodes[i].textContent || "");
        return parts.join(" ");
      } catch (_) {
        return "";
      }
    });
  }

  function extractNoteParagraphText(pEl, nextSeqFn) {
    const parts = [];
    function walk(node) {
      if (!node || node.nodeType !== 1) return;
      if (node.namespaceURI === W_NS) {
        if (node.localName === "del") return;
        if (node.localName === "t") {
          parts.push(node.textContent || "");
          return;
        }
        if (node.localName === "endnoteRef") {
          parts.push(nextSeqFn ? nextSeqFn() : "1");
          return;
        }
      }
      for (let i = 0; i < node.childNodes.length; i++) {
        walk(node.childNodes[i]);
      }
    }
    walk(pEl);
    return parts.join("");
  }

  function parseNumberingMap(zip) {
    const entry = zip.file("word/numbering.xml");
    if (!entry) return Promise.resolve({ numToAbs: new Map(), absLevels: new Map() });
    return entry.async("string").then((xmlStr) => {
      const numToAbs = new Map();
      const absLevels = new Map();
      try {
        const doc = parseXml(xmlStr);
        const absNodes = doc.getElementsByTagNameNS(W_NS, "abstractNum");
        for (let i = 0; i < absNodes.length; i++) {
          const absEl = absNodes[i];
          const absId =
            absEl.getAttributeNS(W_NS, "abstractNumId") ||
            absEl.getAttribute("w:abstractNumId");
          if (absId === null || absId === undefined || absId === "") continue;
          const lvls = wChildren(absEl, "lvl");
          const lvlMap = new Map();
          for (const lvl of lvls) {
            const ilvl = lvl.getAttributeNS(W_NS, "ilvl") || lvl.getAttribute("w:ilvl") || "0";
            const nfEl = wFirst(lvl, "numFmt");
            const ltEl = wFirst(lvl, "lvlText");
            const numFmt = nfEl ? nfEl.getAttributeNS(W_NS, "val") || nfEl.getAttribute("w:val") || "" : "";
            const lvlText = ltEl ? ltEl.getAttributeNS(W_NS, "val") || ltEl.getAttribute("w:val") || "" : "";
            lvlMap.set(String(ilvl), { numFmt, lvlText });
          }
          absLevels.set(String(absId), lvlMap);
        }
        const numNodes = doc.getElementsByTagNameNS(W_NS, "num");
        for (let i = 0; i < numNodes.length; i++) {
          const numEl = numNodes[i];
          const numId = numEl.getAttributeNS(W_NS, "numId") || numEl.getAttribute("w:numId");
          const absRef = wFirst(numEl, "abstractNumId");
          const absId = absRef ? absRef.getAttributeNS(W_NS, "val") || absRef.getAttribute("w:val") : null;
          if (numId && absId !== null) numToAbs.set(String(numId), String(absId));
        }
      } catch (_) {
        // ignore invalid numbering.xml
      }
      return { numToAbs, absLevels };
    });
  }

  function getAutoHeadingLevel(pEl, numberingMap, edition) {
    if (!pEl) return null;
    const text = getParagraphText(pEl).trim();
    if (!text || text.length > 60) return null;
    if (/^(?:\[|【)?\s*摘\s*要|^(?:\[|【)?\s*关\s*键\s*词|^DOI\s*[：:.]|^中图分类号\s*[：:.]/i.test(text)) {
      return null;
    }
    if (edition === "zh" && (/[。！？；：:]$/.test(text) || /https?:\/\//i.test(text))) {
      return null;
    }
    const pPr = wFirst(pEl, "pPr");
    if (!pPr) return null;

    // 1. 检查 Word 自动编号 w:numPr
    const numPr = wFirst(pPr, "numPr");
    if (numPr && numberingMap) {
      const nidEl = wFirst(numPr, "numId");
      const ilvlEl = wFirst(numPr, "ilvl");
      const numId = nidEl ? nidEl.getAttributeNS(W_NS, "val") || nidEl.getAttribute("w:val") : null;
      const ilvl = ilvlEl ? ilvlEl.getAttributeNS(W_NS, "val") || ilvlEl.getAttribute("w:val") || "0" : "0";
      if (numId && numberingMap.numToAbs && numberingMap.numToAbs.has(String(numId))) {
        const absId = numberingMap.numToAbs.get(String(numId));
        const lvlMap = numberingMap.absLevels.get(absId);
        const info = lvlMap && (lvlMap.get(String(ilvl)) || lvlMap.get("0"));
        if (info) {
          if (edition === "zh") {
            if (/、/.test(info.lvlText)) return "h1";
            if (/[（(]/.test(info.lvlText)) return "h2";
            if (/%1\./.test(info.lvlText)) return "h3";
          } else {
            if (/%1\.%2\.%3/.test(info.lvlText)) return "h3";
            if (/%1\.%2/.test(info.lvlText)) return "h2";
            if (/%1/.test(info.lvlText)) return "h1";
          }
        }
      }
    }

    // 2. 回退：pStyle / outlineLvl
    const pStyleEl = wFirst(pPr, "pStyle");
    const pStyle = pStyleEl ? pStyleEl.getAttributeNS(W_NS, "val") || pStyleEl.getAttribute("w:val") || "" : "";
    if (/^(?:Heading|标题\s*)1$/i.test(pStyle)) return "h1";
    if (/^(?:Heading|标题\s*)2$/i.test(pStyle)) return "h2";
    if (/^(?:Heading|标题\s*)3$/i.test(pStyle)) return "h3";

    const olEl = wFirst(pPr, "outlineLvl");
    if (olEl) {
      const ov = olEl.getAttributeNS(W_NS, "val") || olEl.getAttribute("w:val");
      if (ov === "0") return "h1";
      if (ov === "1") return "h2";
      if (ov === "2") return "h3";
    }
    return null;
  }

  // 冗余作者简介识别（已出版 PDF 严禁保留性别/学历/研究方向/联系方式/邮编/电话等长简介）
  const VERBOSE_BIO_RE = /(?:研究方向|联系方式|电话|手机|邮编|医学博士|博士后|硕士|[，,]\s*[男女]\s*[，,])/;
  const AUTHOR_BIO_PREFIX_RE = /^\s*[［\[]?\s*(?:作者简介|第一作者|通信作者|通讯作者)\s*[］\]]?\s*[：: ]/;

  // 识别中文稿件是否为学术论文（避免把《新版投稿系统启用通知》等短公文通知强行套用论文模板与声明）
  function isAcademicZhDocument(texts, extraText) {
    const bodyText = texts.join("\n");
    const extra = [
      (extraText && extraText.footnotes) || "",
      (extraText && extraText.endnotes) || "",
      (extraText && extraText.footers) || ""
    ].join("\n");
    const full = bodyText + "\n" + extra;
    if (/(?:^|\n)\s*(?:\[|【)?\s*(?:摘\s*要|关\s*键\s*词|Abstract|Keywords?|中图分类号|作者贡献|参考文献)\b/i.test(full)) {
      return true;
    }
    if (/^[一二三四五六七八九十]+、/m.test(bodyText)) return true;
    if (Boolean(((extraText && extraText.endnotes) || "").trim())) return true;
    return root.CMC_RULES.countChineseWords(bodyText) >= 1500;
  }

  function getZhLabelNorms() {
    return [
      {
        name: "zh_abstract",
        detect: /^(\s*(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?\s*[：:.;,、]?\s*)/,
        standard: "摘要：",
        isStandard: (prefix) => prefix === "摘要：",
        message: "中文摘要标签不规范，已规范为“摘要：”"
      },
      {
        name: "zh_keywords",
        detect: /^(\s*(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?\s*[：:.;,、]?\s*)/,
        standard: "关键词：",
        isStandard: (prefix) => prefix === "关键词：",
        message: "中文关键词标签不规范，已规范为“关键词：”"
      },
      {
        name: "doi",
        detect: /^(\s*(?:DOI|doi|Doi)\s*[：:.]?\s*)/,
        standard: "DOI：",
        isStandard: (prefix) => prefix === "DOI：",
        message: "DOI 标签建议规范为“DOI：”"
      },
      {
        name: "clc",
        detect: /^(\s*中图分类号\s*[：:.]?\s*)/,
        standard: "中图分类号：",
        isStandard: (prefix) => prefix === "中图分类号：",
        message: "中图分类号标签已规范为“中图分类号：”"
      },
      {
        name: "en_abstract",
        detect: /^(\s*(?:(?:\[|【)?\s*Abstract\s*(?:\]|】)?|英文摘要)\s*[：:.]?\s*)/i,
        standard: "【Abstract】",
        isStandard: (prefix) => /^【Abstract】\s?$/.test(prefix),
        message: "中文刊英文摘要标签不规范，已规范为“【Abstract】”"
      },
      {
        name: "en_keywords",
        detect: /^(\s*(?:(?:\[|【)?\s*Keywords?\s*(?:\]|】)?|英文关键词)\s*[：:.]?\s*)/i,
        standard: "【Keywords】 ",
        isStandard: (prefix) => /^【Keywords】\s?$/.test(prefix),
        message: "中文刊英文关键词标签不规范，已规范为“【Keywords】 ”"
      }
    ];
  }

  const EN_LABEL_NORMS = [
    {
      name: "en_abstract",
      detect: /^(\s*(?:\[|【)?\s*Abstract\s*(?:\]|】)?\s*[：:.]?\s*)/i,
      standard: "Abstract: ",
      isStandard: (prefix) => /^Abstract:\s+$/.test(prefix),
      message: "英文刊摘要标签不规范，已规范为“Abstract: ”"
    },
    {
      name: "en_keywords",
      detect: /^(\s*(?:\[|【)?\s*Keywords?\s*(?:\]|】)?\s*[：:.]?\s*)/i,
      standard: "Keywords: ",
      isStandard: (prefix) => /^Keywords:\s+$/.test(prefix),
      message: "英文刊关键词标签不规范，已规范为“Keywords: ”"
    }
  ];

  // 英文实词首字母大写辅助（跳过常见虚词；保留已有缩写/全大写词）
  const EN_MINOR_WORDS = new Set([
    "a", "an", "and", "as", "at", "but", "by", "for", "in", "nor",
    "of", "on", "or", "so", "the", "to", "up", "via", "with", "from", "into", "over"
  ]);

  function toEnTitleCase(str) {
    // 仅按空白分词，不拆连字符，避免把 Festival-related 改成 Festival-Related
    const parts = str.split(/(\s+)/);
    let wordIdx = 0;
    let prevEndedMajor = false;
    return parts
      .map((tok) => {
        if (/^\s+$/.test(tok)) return tok;
        const isFirst = wordIdx === 0 || prevEndedMajor;
        wordIdx++;
        prevEndedMajor = /[:?!—–]$/.test(tok);
        // 保留全大写缩写（如 TCM, AI, DOI）或驼峰专有名词
        if (/^[A-Z0-9]{2,}[:;,.)]?$/.test(tok) || /[a-z][A-Z]/.test(tok)) return tok;
        const cleanLower = tok.toLowerCase().replace(/[:;,.)]+$/, "");
        if (!isFirst && EN_MINOR_WORDS.has(cleanLower)) return tok.toLowerCase();
        if (/^[a-z]/.test(tok)) return tok[0].toUpperCase() + tok.slice(1);
        return tok;
      })
      .join("");
  }

  // 英文作者姓名“姓全大写、名首字母大写”（如 Wang Xukun -> WANG Xukun）
  function normalizeEnAuthorName(name) {
    const m = name.trim().match(/^([A-Z][a-z]+)(\s+[A-Z][a-zA-Z.\-]*(?:\s+[A-Z][a-zA-Z.\-]*)?)$/);
    if (!m) return name;
    return m[1].toUpperCase() + m[2];
  }

  function scanAndNormalizeLabels(text, pIdx, edition, addIssue) {
    const table = edition === "zh" ? getZhLabelNorms() : EN_LABEL_NORMS;
    for (const rule of table) {
      const m = text.match(rule.detect);
      if (!m) continue;
      const prefix = m[1];
      if (!rule.isStandard(prefix)) {
        const after = text.slice(prefix.length, prefix.length + 18);
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: prefix.length,
          found: prefix,
          suggest: rule.standard,
          before: "",
          after: after + (text.length > prefix.length + 18 ? "…" : ""),
          message: rule.message
        });
      }
      break;
    }

    const s = text.trim();

    if (edition === "zh") {
      // 0. 已出版样刊 PDF 严禁出现冗余作者简介（含性别/学历/研究方向/联系方式/邮编/电话且无 ORCID）→ 修订删除
      if (AUTHOR_BIO_PREFIX_RE.test(text) && VERBOSE_BIO_RE.test(text) && !/ORCID/i.test(text)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: "",
          before: "",
          after: "",
          message:
            "《中医药文化》定稿版式不应保留冗长作者简介（性别/学历/研究方向/联系方式/邮编/电话）；已用修订模式整段删除。"
        });
        return;
      }
      // 1. 中文刊不要“引言 / 前言 / 导言 / 绪论”标题 → 直接修订删除
      if (/^(?:[一二三四五六七八九十\d]+[、.．\s]*)?(?:引言|前言|导言|绪论)\s*$/.test(s)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: "",
          before: "",
          after: "",
          message: "《中医药文化》中文刊不用“引言”标题：将用修订模式删除该标题，并确保引言正文与上方英文摘要/关键词之间空出一行。"
        });
        return;
      }
      // 2. 中文刊不要“结语 / 结论 / 结束语”标题 → 直接修订删除
      if (/^(?:[一二三四五六七八九十\d]+[、.．\s]*)?(?:结语|结论|结束语)\s*$/.test(s)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: "",
          before: "",
          after: "",
          message: "《中医药文化》中文刊结语不用拟标题：将用修订模式删除该标题，并确保结语正文与上文之间空出一行。"
        });
        return;
      }
      // 3. 中文关键词分隔符规范为“；”并去掉末尾标点
      const kwMatch = text.match(/^(\s*(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?\s*[：:.;,、]?\s*)(.+)$/);
      if (kwMatch && text.length <= 200) {
        const kwBody = kwMatch[2];
        const normalized = kwBody
          .replace(/[，,、;]+/g, "；")
          .replace(/\s*；\s*/g, "；")
          .replace(/[。；;，,、.]+$/g, "");
        if (normalized !== kwBody) {
          addIssue({
            category: "meta",
            action: "revise",
            paraIdx: pIdx,
            start: kwMatch[1].length,
            end: text.length,
            found: kwBody,
            suggest: normalized,
            before: kwMatch[1],
            after: "",
            message: "中文关键词间应使用全角分号“；”分隔，且末尾不加标点。"
          });
        }
      }
      // 4. 中文刊英文关键词：分号后统一一空格、去末尾标点、实词首字母大写
      const enKwMatch = text.match(/^(\s*(?:\[|【)?\s*Keywords?\s*(?:\]|】)?\s*[：:.]?\s*)(.+)$/i);
      if (enKwMatch && text.length <= 300) {
        const body = enKwMatch[2];
        const normBody = body
          .split(/[;；]+/)
          .map((w) => toEnTitleCase(w.trim().replace(/[.,;。；]+$/g, "")))
          .filter(Boolean)
          .join("; ");
        if (normBody && normBody !== body) {
          addIssue({
            category: "meta",
            action: "revise",
            paraIdx: pIdx,
            start: enKwMatch[1].length,
            end: text.length,
            found: body,
            suggest: normBody,
            before: enKwMatch[1],
            after: "",
            message: "《中医药文化》模板要求英文关键词所有实词首字母大写、分号分隔、末尾无标点。"
          });
        }
      }
      // 5. 表题/图题编号后误用冒号/句点 → 规范为全角空格；末尾去掉句号
      const capMatch = text.match(/^((?:表|图)\s*\d+)(\s*[：:.．、]\s*)/);
      if (capMatch && text.length <= 100) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: capMatch[1].length,
          end: capMatch[1].length + capMatch[2].length,
          found: capMatch[2],
          suggest: "　",
          before: capMatch[1],
          after: text.slice(capMatch[0].length, capMatch[0].length + 14),
          message: "表题/图题编号与名称之间不加冒号或句点，已规范为全角空格。"
        });
      }
      if (/^(?:表|图)\s*\d+/.test(s) && s.length <= 100 && /[。；]$/.test(s)) {
        const trailIdx = text.lastIndexOf(s[s.length - 1]);
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: trailIdx,
          end: trailIdx + 1,
          found: s[s.length - 1],
          suggest: "",
          before: text.slice(Math.max(0, trailIdx - 12), trailIdx),
          after: "",
          message: "表题/图题末尾不加句号或分号。"
        });
      }
      // 6. 一级标题中文编号后误用点号 → 顿号“、”；去掉标题末尾句号
      const h1Match = text.match(/^([一二三四五六七八九十]+)([.．]\s*)/);
      if (h1Match && text.length <= 60) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: h1Match[1].length,
          end: h1Match[0].length,
          found: h1Match[2],
          suggest: "、",
          before: h1Match[1],
          after: text.slice(h1Match[0].length, h1Match[0].length + 16),
          message: "中文一级标题汉字数字后应使用顿号“、”。"
        });
      }
      // 7. 二级标题半角括号或多余顿号/句点：(一) / （一）、 → （一）
      const h2Match = text.match(/^([（(]\s*[一二三四五六七八九十]+\s*[）)][、.．：:]?)/);
      if (h2Match && text.length <= 60) {
        const num = h2Match[1].replace(/[^\u4e00-\u9fff]/g, "");
        const std = `（${num}）`;
        if (h2Match[1] !== std) {
          addIssue({
            category: "meta",
            action: "revise",
            paraIdx: pIdx,
            start: 0,
            end: h2Match[1].length,
            found: h2Match[1],
            suggest: std,
            before: "",
            after: text.slice(h2Match[1].length, h2Match[1].length + 16),
            message: "中文二级标题应统一为全角括号“（一）”，后面不加顿号/句点/冒号。"
          });
        }
      }
      // 8. 三级标题编号：1、 / 1． → 1.
      const h3Match = text.match(/^(\d+)([、．]\s*)/);
      if (h3Match && text.length <= 60 && !/^（/.test(s)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: h3Match[1].length,
          end: h3Match[0].length,
          found: h3Match[2],
          suggest: ". ",
          before: h3Match[1],
          after: text.slice(h3Match[0].length, h3Match[0].length + 16),
          message: "中文三级标题编号应统一为阿拉伯数字加半角点（如“1. ”）。"
        });
      }
      // 9. 文末小标题规范化：作者贡献度声明 / 生成式人工智能使用说明 / 参考文献
      if (/^作者贡献(?!度声明)(?:声明|度[：:]?)?\s*$/.test(s)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: "作者贡献度声明",
          before: "",
          after: "",
          message: "模板规范标题为“作者贡献度声明”。"
        });
      }
      if (/^(?:AI|AIGC|人工智能)使用说明[：:]?\s*$/i.test(s)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: "生成式人工智能使用说明",
          before: "",
          after: "",
          message: "模板规范标题为“生成式人工智能使用说明”。"
        });
      }
      if (/^参考文献\s*[：:.。]\s*$/.test(s)) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: "参考文献",
          before: "",
          after: "",
          message: "“参考文献”标题末尾不加冒号或句号。"
        });
      }
      // 10. 一/二/三级标题末尾误加句号
      if (
        (/^[一二三四五六七八九十]+[、.．]/.test(s) || /^（[一二三四五六七八九十]+）/.test(s)) &&
        s.length <= 60 &&
        /[。；]$/.test(s)
      ) {
        const trailIdx = text.lastIndexOf(s[s.length - 1]);
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: trailIdx,
          end: trailIdx + 1,
          found: s[s.length - 1],
          suggest: "",
          before: text.slice(Math.max(0, trailIdx - 12), trailIdx),
          after: "",
          message: "各级标题末尾不加句号或分号。"
        });
      }
      // 11. 英文作者姓全大写检测（如 Wang Xukun -> WANG Xukun）
      if (/^[A-Z][a-z]+\s+[A-Z][a-z]+(?:[,\s，]+\s*[A-Z][a-z]+\s+[A-Z][a-z]+)*[\d,\s✉]*$/.test(s) && s.length <= 120) {
        const fixed = s.replace(/([A-Z][a-z]+)(\s+[A-Z][a-z]+)/g, (all, ln, fn) => ln.toUpperCase() + fn);
        if (fixed !== s) {
          addIssue({
            category: "meta",
            action: "revise",
            paraIdx: pIdx,
            start: text.indexOf(s),
            end: text.indexOf(s) + s.length,
            found: s,
            suggest: fixed,
            before: "",
            after: "",
            message: "《中医药文化》模板要求英文作者“姓氏全大写，名首字母大写”。"
          });
        }
      }
      // 12. “文献标识码”与“文献标志码”均保留（Word 排版样稿使用“文献标识码：A”）
      // 13. 中文刊英文摘要/关键词内含《书名》时提醒格式：拼音（《中文》 英文）
      if (/^(?:\[|【)?\s*(?:Abstract|Keywords?)\s*(?:\]|】)?/i.test(s) && /《[^》]+》/.test(s)) {
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: pIdx,
          found: (s.match(/《[^》]+》/) || [""])[0],
          suggest: "拼音（《中文》 英文）",
          before: "",
          after: "",
          message: "模板要求英文摘要/关键词中的书名格式为：拼音（《中文》 英文），如 Huang Di Nei Jing（《黄帝内经》 The Yellow Emperor’s Inner Classic）；中药材格式为：拼音（中文名 拉丁名）。"
        });
      }
      // 14. 中文刊英文题目实词首字母大写（仅针对不含中文且长度合理的行，排除 Abstract/Keywords/单位行）
      if (
        pIdx > 0 &&
        pIdx <= 20 &&
        /^[A-Za-z]/.test(s) &&
        !/[\u4e00-\u9fff]/.test(s) &&
        !/^(?:Abstract|Keywords?|DOI|ORCID|http)/i.test(s) &&
        !/(?:University|College|School|Department|Institute|Hospital|China|USA)\b/i.test(s) &&
        s.length >= 15 &&
        s.length <= 220 &&
        !/[.。]$/.test(s)
      ) {
        const tc = toEnTitleCase(s);
        if (tc !== s) {
          addIssue({
            category: "meta",
            action: "revise",
            paraIdx: pIdx,
            start: text.indexOf(s),
            end: text.indexOf(s) + s.length,
            found: s,
            suggest: tc,
            before: "",
            after: "",
            message: "《中医药文化》模板要求英文题目所有实词首字母大写。"
          });
        }
      }
      return;
    }

    // ===== 英文版（Chinese Medicine and Culture）自动规范化 =====
    // 1. Keywords: 分隔符统一为 "; "，去末尾句号
    const enKwMatch = text.match(/^(\s*(?:\[|【)?\s*Keywords?\s*(?:\]|】)?\s*[：:.]?\s*)(.+)$/i);
    if (enKwMatch && text.length <= 360) {
      const body = enKwMatch[2];
      const normBody = body
        .split(/[;；]+/)
        .map((w) => w.trim().replace(/[.,;。；]+$/g, ""))
        .filter(Boolean)
        .join("; ");
      if (normBody && normBody !== body) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: enKwMatch[1].length,
          end: text.length,
          found: body,
          suggest: normBody,
          before: enKwMatch[1],
          after: "",
          message: "英文刊 Keywords 应以“; ”分隔，且末尾不加标点。"
        });
      }
    }
    // 2. (Note N) 误放在标点后 → 自动修订挪到标点前
    const noteAfterPunctRe = /([.,;:])(\s*)(\(Note\s+\d+\))/g;
    let nm;
    while ((nm = noteAfterPunctRe.exec(text)) !== null) {
      const fixed = ` ${nm[3]}${nm[1]}`;
      addIssue({
        category: "meta",
        action: "revise",
        paraIdx: pIdx,
        start: nm.index,
        end: nm.index + nm[0].length,
        found: nm[0],
        suggest: fixed,
        before: text.slice(Math.max(0, nm.index - 10), nm.index),
        after: text.slice(nm.index + nm[0].length, nm.index + nm[0].length + 10),
        message: "英文刊模板规定：(Note N) 须置于标点符号之前。"
      });
    }
    // 3. 文末区块规范标题（References / Reference、Author contributions / Author Contributions 均视为合法）
    const enBackNorms = [
      [/^Acknowleg(?:e)?ments?[：:]?\s*$/i, "Acknowledgments"],
      [/^Acknowledg(?:e)?ments?[：:]\s*$/i, "Acknowledgments"],
      [/^Ethics?\s+approval[：:]?\s*$/i, "Ethical approval"],
      [/^Ethical\s+approval[：:]\s*$/i, "Ethical approval"],
      [/^Author\s+contribution[：:]?\s*$/i, "Author contributions"],
      [/^Author\s+contributions[：:]\s*$/i, "Author contributions"],
      [/^Conflicts?\s+of\s+interests[：:]?\s*$/i, "Conflicts of interest"],
      [/^Conflict\s+of\s+interest[：:]?\s*$/i, "Conflicts of interest"],
      [/^Conflicts\s+of\s+interest[：:]\s*$/i, "Conflicts of interest"],
      [/^Funding[：:]\s*$/i, "Funding"],
      [/^References?[：:]\s*$/i, "References"]
    ];
    for (const [re, std] of enBackNorms) {
      if (re.test(s) && s !== std) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: 0,
          end: text.length,
          found: text,
          suggest: std,
          before: "",
          after: "",
          message: `英文刊文末规范标题为 “${std}”。`
        });
        break;
      }
    }
    // 4. Figure / Table 题注缺少版权来源提示（放宽至 900 字以覆盖长图题）
    if (/^(?:Figure|Table)\s+\d+/i.test(s) && !/source\s+with\s+permission\s+from/i.test(s) && s.length <= 900) {
      addIssue({
        category: "meta",
        action: "comment",
        paraIdx: pIdx,
        found: s.slice(0, 30),
        suggest: "补充 (source with permission from: ...)",
        before: "",
        after: "",
        message: "英文刊已出版标准规定 Figure/Table 题注须标明来源：(source with permission from: taken by the author(s) / ***Library / picture made by the author(s) / source)。"
      });
    }
    // 6. 标题 / 摘要 / 关键词内不宜出现中文字符（括号内规范标注由 scanEnTcmTerms 精准自动修订，此处仅提醒括号外裸中文）
    if (/^(?:Abstract|Keywords?)\s*[：:]/i.test(s) && /[\u4e00-\u9fff]/.test(s.replace(/[（(][^()（）]*[)）]/g, ""))) {
      const outside = s.replace(/[（(][^()（）]*[)）]/g, "");
      addIssue({
        category: "term",
        action: "comment",
        paraIdx: pIdx,
        found: (outside.match(/[\u4e00-\u9fff《》]+/) || [""])[0],
        suggest: "仅保留拼音/英文/拉丁名/穴位代码",
        before: "",
        after: "",
        message: "官方术语指南：Title / Abstract / Keywords 中不写中文——人名仅用 pinyin；书名用 pinyin (English title)；中药材用 pinyin (Latin)；方剂仅用 pinyin；穴位用 pinyin (code)。"
      });
    }
    // 7. 英文作者姓全大写检测
    if (/^[A-Z][a-z]+\s+[A-Z][a-z]+(?:[,\s]+\s*[A-Z][a-z]+\s+[A-Z][a-z]+)*[\d,\s✉]*$/.test(s) && s.length <= 120) {
      const fixed = normalizeEnAuthorName(s);
      if (fixed !== s) {
        addIssue({
          category: "meta",
          action: "revise",
          paraIdx: pIdx,
          start: text.indexOf(s),
          end: text.indexOf(s) + s.length,
          found: s,
          suggest: fixed,
          before: "",
          after: "",
          message: "英文刊要求作者姓名“姓全大写，名首字母大写”。"
        });
      }
    }
  }

  function classifyEnParagraph(text, ctx) {
    const s = text.trim();
    if (!s) return "empty";
    if (/^(?:\[|【)\s*Abstract\s*(?:\]|】)/i.test(s) || /^Abstract(?:\s|[：:.]|$)/i.test(s)) {
      ctx.expectAbstractBody = /^(?:\[|【)?\s*Abstract\s*(?:\]|】)?\s*[:：.]?\s*$/i.test(s);
      return "en_abstract";
    }
    if (/^(?:\[|【)\s*Keywords?\s*(?:\]|】)/i.test(s) || /^Keywords?(?:\s|[：:.]|$)/i.test(s)) {
      ctx.expectAbstractBody = false;
      return "en_keywords";
    }
    if (/^(?:First\s+and\s+Corresponding|First|Corresponding)\s+author\s*[：:]/i.test(s)) return "en_author_meta";
    if (/^ORCID\s*[：:]/i.test(s)) return "en_author_meta";
    if (/^Figure\s+\d+/i.test(s) && s.length <= 900) return "en_figure_caption";
    if (/^Table\s+\d+/i.test(s) && s.length <= 900) return "en_table_caption";
    if (/^Notes\s*$/i.test(s)) return "en_notes_heading";
    // 仅匹配独立成行的文末标题（不误伤包含软换行的混合段）
    if (
      !/\n/.test(s) &&
      s.length <= 100 &&
      /^(Funding|Ethical approval|Author contributions?|Declaration of generative AI.*|Conflicts? of interest|Acknowledgments?|References?)\s*$/i.test(s)
    ) {
      return "en_back_heading";
    }
    if (/^Note\s+\d+\./i.test(s) || (ctx.inNotes && /^\d+\.\s+/.test(s))) return "en_note_item";
    if (/^\d+\.\d+\.\d+\s+/.test(s) && s.length <= 120) {
      ctx.expectAbstractBody = false;
      return "h3";
    }
    if (/^\d+\.\d+\s+/.test(s) && s.length <= 120) {
      ctx.expectAbstractBody = false;
      return "h2";
    }
    if (/^\d+\.?\s+[A-Z]/.test(s) && s.split(/\s+/).length <= 18 && s.length <= 140) {
      ctx.expectAbstractBody = false;
      return "h1";
    }
    if (ctx.expectAbstractBody) {
      ctx.expectAbstractBody = false;
      return "en_abstract";
    }

    if (!ctx.inBody) {
      if (!ctx.seenEnTitle && /[A-Za-z]/.test(s) && s.length <= 220) {
        ctx.seenEnTitle = true;
        // 若标题段内通过软换行已包含中文副题名，同步标记 seenZhTitle，防止作者行被误判为副题名
        if (/[\u4e00-\u9fff]/.test(s)) ctx.seenZhTitle = true;
        return "en_title";
      }
      if (!ctx.seenZhTitle && /[\u4e00-\u9fff]/.test(s) && !/[A-Za-z]{4,}/.test(s) && s.length <= 80) {
        ctx.seenZhTitle = true;
        return "zh_subtitle";
      }
      if (!ctx.seenAbstract && /^[A-Z]{2,}\s+[A-Z]/.test(s) && s.length <= 140) {
        return "en_author";
      }
      if (!ctx.seenAbstract && /(Department|School|University|College|Institute|Hospital|USA|China|\d{5,6})/i.test(s)) {
        return "en_affil";
      }
    }
    return "body";
  }

  function classifyZhParagraph(text, ctx, pEl, numberingMap) {
    const s = text.trim();
    if (!s) return "empty";
    if (/^(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?(?:\s|[：:.;,、]|$)/.test(s)) {
      ctx.expectZhAbstractBody = /^(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?\s*[：:.;,、]?\s*$/.test(s);
      ctx.expectZhKeywordsBody = false;
      ctx.expectEnAbstractBody = false;
      ctx.expectEnKeywordsBody = false;
      return "zh_abstract";
    }
    if (/^(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?(?:\s|[：:.;,、]|$)/.test(s)) {
      ctx.expectZhKeywordsBody = /^(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?\s*[：:.;,、]?\s*$/.test(s);
      ctx.expectZhAbstractBody = false;
      ctx.expectEnAbstractBody = false;
      ctx.expectEnKeywordsBody = false;
      return "zh_keywords";
    }
    if (/^\s*DOI\s*[：:.]?/i.test(s)) return "meta_line";
    if (/^\s*中图分类号\s*[：:.]?/.test(s)) return "meta_line";
    if (/^(?:\[|【)\s*Abstract\s*(?:\]|】)/i.test(s) || /^(?:Abstract|英文摘要)(?:\s|[：:.]|$)/i.test(s)) {
      ctx.expectEnAbstractBody = /^(?:(?:\[|【)?\s*Abstract\s*(?:\]|】)?|英文摘要)\s*[：:.]?\s*$/i.test(s);
      ctx.expectZhAbstractBody = false;
      ctx.expectZhKeywordsBody = false;
      ctx.expectEnKeywordsBody = false;
      return "en_abstract";
    }
    if (/^(?:\[|【)\s*Keywords?\s*(?:\]|】)/i.test(s) || /^(?:Keywords?|英文关键词)(?:\s|[：:.]|$)/i.test(s)) {
      ctx.expectEnKeywordsBody = /^(?:(?:\[|【)?\s*Keywords?\s*(?:\]|】)?|英文关键词)\s*[：:.]?\s*$/i.test(s);
      ctx.expectZhAbstractBody = false;
      ctx.expectZhKeywordsBody = false;
      ctx.expectEnAbstractBody = false;
      return "en_keywords";
    }
    if (/^\s*表\s*\d+/.test(s) && s.length <= 80) return "table_caption";
    if (/^\s*图\s*\d+/.test(s) && s.length <= 80) return "figure_caption";
    if (/^作者贡献(度)?声明\s*$/.test(s)) return "back_heading";
    if (/^生成式人工智能使用说明/.test(s)) return "back_heading";
    if (/^参考文献\s*$/.test(s)) return "back_heading";
    if (/^[一二三四五六七八九十]+、/.test(s) && s.length <= 60) return "h1";
    if (/^（[一二三四五六七八九十]+）/.test(s) && s.length <= 60) return "h2";
    // 消费上一行独立标签（如单独成行的“摘要”“关键词”“Abstract”“Keywords”）
    if (ctx.expectZhAbstractBody) {
      ctx.expectZhAbstractBody = false;
      return "zh_abstract";
    }
    if (ctx.expectZhKeywordsBody) {
      ctx.expectZhKeywordsBody = false;
      return "zh_keywords";
    }
    if (ctx.expectEnAbstractBody) {
      ctx.expectEnAbstractBody = false;
      return "en_abstract";
    }
    if (ctx.expectEnKeywordsBody) {
      ctx.expectEnKeywordsBody = false;
      return "en_keywords";
    }
    // 在进入正文前，优先识别多行英文单位（防止 "2. Beijing University..." 被误判为三级标题 h3）
    if (
      !ctx.inBody &&
      ctx.seenZhAbstract &&
      !ctx.seenEnAbstract &&
      (/China\s*$/i.test(s) ||
        /^\s*[（(]?\s*\d+\.?\s*[A-Z]/.test(s) ||
        /(?:University|College|Institute|Hospital|School|Department)\b/i.test(s))
    ) {
      return "en_affil";
    }
    if (ctx.inBackDecl && /^\d+[.．]/.test(s)) return "body";
    if (/^\d+[.．]\s*[^\d]/.test(s) && s.length <= 60 && !/[。！？；：:]$/.test(s) && !/https?:\/\//i.test(s)) return "h3";

    // 识别 Word 自动编号标题（w:numPr）及标题样式 / 大纲级别
    const autoLevel = getAutoHeadingLevel(pEl, numberingMap, "zh");
    if (autoLevel) return autoLevel;

    // 首页头部区域（正文一级标题与英文摘要之前）
    if (!ctx.inBody) {
      if (ctx.isAcademic === false) {
        if (!ctx.seenZhTitle && s.length <= 40 && !/[。！？：:]$/.test(s)) {
          ctx.seenZhTitle = true;
          return "zh_title";
        }
        return "body";
      }
      if (!ctx.seenZhTitle && s.length <= 80) {
        ctx.seenZhTitle = true;
        return "zh_title";
      }
      if (!ctx.seenZhAbstract && /^\s*[（(]\s*\d+/.test(s)) {
        return "zh_affil";
      }
      if (!ctx.seenZhAbstract && !ctx.seenZhAuthor && s.length <= 45 && !/[。！？；：:]$/.test(s)) {
        ctx.seenZhAuthor = true;
        return "zh_author";
      }
      if (ctx.seenZhAbstract && !ctx.seenEnAbstract) {
        if (
          /China\s*$/i.test(s) ||
          /^\s*[（(]?\s*\d+\.?\s*[A-Z]/.test(s) ||
          /(?:University|College|Institute|Hospital|School|Department)\b/i.test(s)
        ) {
          return "en_affil";
        }
        if (/^[A-Z]{2,}\s+[A-Z]/.test(s) && s.length <= 120) return "en_author";
        if (/^[A-Za-z]/.test(s) && s.length <= 220 && !/[。；]/.test(s)) return "en_title";
      }
    }
    return "body";
  }

  // GB/T 7714-2025 合法文献类型标识（含 2025 新增 PP/DS/AH/MAP）
  const GBT_TYPE_RE = /\[(?:J|M|C|D|R|N|P|S|G|A|Z|DB|CP|EB|PP|DS|AH|MAP)(?:\/(?:OL|MT|DK|CD))?\]/;

  // 收集段落中可直接编辑的 <w:r>（仅含 rPr/t，跳过 endnoteRef/footnoteRef/tab/br/drawing 等特殊节点）
  function isEditableTextRun(node) {
    if (!node || node.nodeType !== 1 || node.namespaceURI !== W_NS || node.localName !== "r") {
      return false;
    }
    let hasT = false;
    for (let i = 0; i < node.childNodes.length; i++) {
      const c = node.childNodes[i];
      if (c.nodeType !== 1) continue;
      if (c.namespaceURI !== W_NS) return false;
      if (c.localName === "rPr" || c.localName === "lastRenderedPageBreak") continue;
      if (c.localName === "t") {
        hasT = true;
        continue;
      }
      return false;
    }
    return hasT;
  }

  function collectEditableRuns(pEl) {
    const items = [];
    const textParts = [];
    let cursor = 0;
    const pPr = wFirst(pEl, "pPr");
    for (let i = 0; i < pEl.childNodes.length; i++) {
      const child = pEl.childNodes[i];
      if (child === pPr) continue;
      if (isEditableTextRun(child)) {
        const tNodes = child.getElementsByTagNameNS(W_NS, "t");
        let rt = "";
        for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
        const rPrNode = wFirst(child, "rPr");
        items.push({
          kind: "edit",
          start: cursor,
          end: cursor + rt.length,
          text: rt,
          rPr: rPrNode ? rPrNode.cloneNode(true) : null
        });
        textParts.push(rt);
        cursor += rt.length;
      } else {
        items.push({ kind: "pinned", node: child });
      }
    }
    return { pPr, items, rawText: textParts.join("") };
  }

  // 在保留特殊 run（endnoteRef/footnoteRef/tab/br 等）的前提下，将字符区间修订写入 <w:del>/<w:ins>
  function applySpanRevisionsPreservingSpecialRuns(xmlDoc, pEl, list, revIdObj, author, dateIso) {
    const { pPr, items, rawText } = collectEditableRuns(pEl);
    const editItems = items.filter((it) => it.kind === "edit");
    if (!editItems.length) return 0;

    const sorted = list
      .slice()
      .filter((it) => it.start !== null && it.end !== null && it.start >= 0 && it.end <= rawText.length)
      .sort((a, b) => a.start - b.start || b.end - a.end);

    const clean = [];
    let lastEnd = 0;
    for (const it of sorted) {
      if (it.start < lastEnd) continue;
      if (rawText.slice(it.start, it.end) !== it.found) continue;
      clean.push(it);
      lastEnd = it.end;
    }
    if (!clean.length) return 0;

    while (pEl.firstChild) pEl.removeChild(pEl.firstChild);
    if (pPr) pEl.appendChild(pPr);

    let revIdx = 0;
    for (const seg of items) {
      if (seg.kind === "pinned") {
        pEl.appendChild(seg.node);
        continue;
      }
      let segPos = seg.start;
      while (segPos < seg.end) {
        while (revIdx < clean.length && clean[revIdx].end <= segPos) revIdx++;
        const cur = revIdx < clean.length ? clean[revIdx] : null;
        if (!cur || cur.start >= seg.end) {
          appendRunText(xmlDoc, pEl, rawText.slice(segPos, seg.end), seg.rPr);
          segPos = seg.end;
        } else {
          if (cur.start > segPos) {
            appendRunText(xmlDoc, pEl, rawText.slice(segPos, cur.start), seg.rPr);
            segPos = cur.start;
          }
          // 在修订起始所在的 editable run 位置一次性插入 <w:del>/<w:ins>
          if (cur.start >= seg.start && cur.start < seg.end) {
            appendDel(xmlDoc, pEl, cur.found, revIdObj.value++, author, dateIso, seg.rPr);
            if (cur.suggest) {
              appendIns(xmlDoc, pEl, cur.suggest, revIdObj.value++, author, dateIso, seg.rPr);
            }
          }
          segPos = Math.min(seg.end, cur.end);
          if (segPos >= cur.end) revIdx++;
        }
      }
    }
    return clean.length;
  }

  function extractEndnoteEntries(zip) {
    const entry = zip.file("word/endnotes.xml");
    if (!entry) return Promise.resolve([]);
    return entry.async("string").then((xmlStr) => {
      try {
        const doc = parseXml(xmlStr);
        const notes = doc.getElementsByTagNameNS(W_NS, "endnote");
        const out = [];
        let seq = 0;
        for (let i = 0; i < notes.length; i++) {
          const n = notes[i];
          const id = n.getAttributeNS(W_NS, "id") || n.getAttribute("w:id") || String(i);
          const type = n.getAttributeNS(W_NS, "type") || n.getAttribute("w:type") || "";
          // 跳过 Word 内置分隔符 endnote (separator / continuationSeparator)
          if (type === "separator" || type === "continuationSeparator") continue;
          const ps = n.getElementsByTagNameNS(W_NS, "p");
          let assigned = false;
          const noteParas = [];
          for (let pi = 0; pi < ps.length; pi++) {
            const pText = extractNoteParagraphText(ps[pi], () => {
              if (!assigned) {
                seq++;
                assigned = true;
              }
              return String(seq);
            }).trim();
            if (!pText) continue;
            // 跳过仅写“参考文献”/“References”的尾注标题段
            if (/^(?:参考文献|References?)\s*[：:.。]?$/i.test(pText)) continue;
            const { rawText } = collectEditableRuns(ps[pi]);
            noteParas.push({ endnoteParaIdx: pi, text: pText, rawText });
          }
          if (noteParas.length) {
            const first = noteParas[0];
            const last = noteParas[noteParas.length - 1];
            out.push({
              source: "endnote",
              id,
              endnoteId: id,
              endnoteParaIdx: first.endnoteParaIdx,
              lastEndnoteParaIdx: last.endnoteParaIdx,
              seq: assigned ? seq : i + 1,
              text: noteParas.map((np) => np.text).join(" ").trim(),
              rawText: first.rawText,
              lastRawText: last.rawText
            });
          }
        }
        return out;
      } catch (_) {
        return [];
      }
    });
  }

  function extractBodyRefEntries(paragraphs) {
    const out = [];
    let inRefs = false;
    paragraphs.forEach((pEl, pIdx) => {
      const rawText = getParagraphText(pEl);
      const t = rawText.trim();
      if (!t) return;
      if (/^参考文献\s*[：:.。]?$/.test(t) || /^References?\s*[：:]?$/i.test(t)) {
        inRefs = true;
        return;
      }
      if (inRefs) {
        if (/^(?:作者贡献|生成式人工智能|致谢|附录|（本文编辑)/.test(t)) {
          inRefs = false;
          return;
        }
        // 遇到后置英文摘要块（【Abstract】/【Keywords】）即停止收集参考文献
        if (/^(?:\[|【)?\s*(?:Abstract|Keywords?)\s*(?:\]|】)?/i.test(t)) {
          inRefs = false;
          return;
        }
        // 遇到纯英文标题/作者行（不含文献类型标识、无句末句点、无年份页码）也停止
        if (
          !/[\u4e00-\u9fff]/.test(t) &&
          !GBT_TYPE_RE.test(t) &&
          !/^\[\d*\]/.test(t) &&
          !/\b(18|19|20)\d{2}\b/.test(t) &&
          !/[.。]$/.test(t)
        ) {
          inRefs = false;
          return;
        }
        out.push({ source: "body", paraIdx: pIdx, id: String(out.length + 1), text: t, rawText });
      }
    });
    return out;
  }

  // 英文版五类术语（人名/书名/药材/方剂/穴位）三语境校验与自动修订
  function scanEnTcmTerms(paragraphs, rules, addIssue) {
    const LATIN_HERB_RE = new RegExp(`\\b${rules.EN_LATIN_HERB_PREFIXES}\\b`);
    const ACU_RE = rules.EN_ACUPOINT_CODE_RE;
    const ACU_GLOBAL_RE = new RegExp(ACU_RE.source, "g");
    const FORMULA_RE = rules.EN_FORMULA_SUFFIX_RE;
    const STOP_WORDS = new Set([
      "a", "an", "the", "by", "of", "in", "on", "at", "to", "for", "with", "from",
      "like", "and", "or", "as", "into", "called", "termed", "named", "awarded",
      "recorded", "such", "both", "about", "through", "including", "that", "this",
      "these", "those", "not", "only", "also", "is", "was", "are", "were", "be",
      "been", "being", "than", "between", "among", "via", "per", "after", "before",
      "over", "under", "during", "upon", "their", "his", "her", "its", "our", "your",
      "see", "cf", "vs", "no", "fig", "table", "note", "eq", "vol", "chapter", "section",
      "study", "examines", "cites", "cited", "repeats", "repeated", "second", "first",
      "third", "mention", "mentions", "classical", "work", "works", "book", "books",
      "title", "titles", "herb", "herbs", "formula", "formulas", "acupoint", "acupoints",
      "missing", "english", "chinese", "later", "earlier", "using", "used", "uses",
      "shows", "shown", "showed", "describes", "described", "compares", "compared",
      "analyzes", "analyzed", "includes", "included", "contains", "contained",
      "refers", "referred", "known", "written", "wrote", "writes", "published",
      "authored", "drawn", "draws", "took", "takes", "explains", "explained",
      "found", "made", "makes", "studied", "studies", "term", "terms", "text", "texts"
    ]);
    const NON_TERM_RE = /^(?:fig|figs|table|tables|note|notes|eq|no|vol|pp|chapter|section|appendix|see|eg|ie|etc|cf|vs|al|mr|dr|prof|st)$/i;
    const SKIP_TYPES = new Set([
      "empty", "en_author", "en_affil", "en_author_meta", "zh_subtitle",
      "en_back_heading", "en_notes_heading"
    ]);
    const BACK_SKIP_HEADING_RE =
      /^(Funding|Ethical approval|Author contributions?|Declaration of generative AI.*|Conflicts? of interest|Acknowledgments?|References?)\s*$/i;

    const findEnTitleEnd = (text) => {
      let depth = 0;
      for (let i = 0; i < text.length - 1; i++) {
        const ch = text[i];
        if (ch === "(" || ch === "（") depth++;
        else if ((ch === ")" || ch === "）") && depth > 0) depth--;
        else if (depth === 0 && /[\u4e00-\u9fff]/.test(ch) && /[\u4e00-\u9fff]/.test(text[i + 1])) {
          return i;
        }
      }
      return text.length;
    };

    const trimLeadingStops = (phrase) => {
      const tokens = phrase.trim().split(/\s+/).filter(Boolean);
      while (tokens.length > 1) {
        const low = tokens[0].toLowerCase().replace(/[^a-z]/g, "");
        if (STOP_WORDS.has(low)) {
          tokens.shift();
        } else if (/^[a-z]/.test(tokens[0]) && tokens.slice(1).some((t) => /^[A-Z]/.test(t))) {
          // 跳过首字母小写的英文修饰动词/名词（如 "missing ... Ben Cao"）
          tokens.shift();
        } else {
          break;
        }
      }
      return tokens.join(" ");
    };
    const normalizeKey = (term) => term.toLowerCase().replace(/[\s\x27’\-]+/g, "");
    const findSeenTerm = (seenMap, term) => {
      const tokens = term.trim().split(/\s+/).filter(Boolean);
      for (let i = 0; i < tokens.length; i++) {
        // 仅允许完整词匹配（i === 0），或 ≥2 个词的专名后缀匹配（防止单字通名 Tu 误伤 Ming Tang Tu / Bei Bu Xue Wei Tu）
        if (i > 0 && tokens.length - i < 2) continue;
        const sufKey = normalizeKey(tokens.slice(i).join(" "));
        if (sufKey.length >= 2 && seenMap.has(sufKey)) {
          return { key: sufKey, term: tokens.slice(i).join(" "), prev: seenMap.get(sufKey) };
        }
      }
      return null;
    };
    const normalizeAcuCode = (code) => {
      if (/^EX-/i.test(code)) return code;
      return code.replace(/[\s-]+/g, "").replace(/^([A-Z]+)0+(\d)$/, "$1$2");
    };
    const glossary = rules.EN_STANDARD_GLOSSARY || { books: {}, herbs: {}, formulas: {}, acupoints: {} };
    const normTitleCompare = (str) =>
      (str || "")
        .toLowerCase()
        .replace(/[\x27’‘`]/g, "'")
        .replace(/^the\s+/, "")
        .replace(/[^a-z0-9']+/g, " ")
        .trim();

    const clsCtx = { seenEnTitle: false, seenZhTitle: false, seenAbstract: false, expectAbstractBody: false, inBody: false, inNotes: false };
    const seenTerms = new Map(); // normalizedKey -> { category, firstParaIdx, term }
    const learnedPinyinMap = new Map(); // lowercase merged token -> Title-Cased split pinyin
    const coveredSpansByPara = new Map(); // pIdx -> Array<[start, end]>
    const glossaryHerbCjk = new Set(Object.keys(glossary.herbs || {}));
    const seenWhoTermHints = new Set();
    const markCovered = (pIdx, s, e) => {
      if (!coveredSpansByPara.has(pIdx)) coveredSpansByPara.set(pIdx, []);
      coveredSpansByPara.get(pIdx).push([s, e]);
    };
    const isCovered = (pIdx, s, e) => {
      const spans = coveredSpansByPara.get(pIdx);
      if (!spans) return false;
      return spans.some(([a, b]) => s < b && e > a);
    };
    const recordLearnedPinyin = (oldTerm, newPinyin) => {
      if (!oldTerm || !newPinyin || oldTerm === newPinyin) return;
      const oldTokens = oldTerm.trim().split(/[\s\-]+/).filter(Boolean);
      const newTokens = newPinyin.trim().split(/\s+/).filter(Boolean);
      if (oldTokens.length === 1 && /^[A-Za-z]{4,}$/.test(oldTokens[0])) {
        const key = oldTokens[0].toLowerCase();
        if (newTokens.length >= 2 || oldTokens[0] !== newPinyin) {
          learnedPinyinMap.set(key, newPinyin);
        }
        return;
      }
      // 多词炮制品（如 Qing Banxia -> Qing Ban Xia）：提取发生切分的单个连写词（banxia -> Ban Xia）
      if (oldTokens.length >= 2 && newTokens.length > oldTokens.length) {
        let prefixMatch = 0;
        while (
          prefixMatch < oldTokens.length &&
          prefixMatch < newTokens.length &&
          oldTokens[prefixMatch].toLowerCase() === newTokens[prefixMatch].toLowerCase()
        ) {
          prefixMatch++;
        }
        let suffixMatch = 0;
        while (
          suffixMatch < oldTokens.length - prefixMatch &&
          suffixMatch < newTokens.length - prefixMatch &&
          oldTokens[oldTokens.length - 1 - suffixMatch].toLowerCase() ===
            newTokens[newTokens.length - 1 - suffixMatch].toLowerCase()
        ) {
          suffixMatch++;
        }
        const remOld = oldTokens.slice(prefixMatch, oldTokens.length - suffixMatch);
        const remNew = newTokens.slice(prefixMatch, newTokens.length - suffixMatch);
        if (remOld.length === 1 && /^[A-Za-z]{4,}$/.test(remOld[0]) && remNew.length >= 2) {
          learnedPinyinMap.set(remOld[0].toLowerCase(), remNew.join(" "));
        }
      }
    };
    const addIssueTracked = (item) => {
      if (item.action === "revise" && item.start != null && item.end != null) {
        markCovered(item.paraIdx, item.start, item.end);
      }
      addIssue(item);
    };
    let inSkipBack = false;

    const TERM_PAREN_RE =
      /([A-Za-z][A-Za-z\x27’\-]*(?:\s+[A-Za-z][A-Za-z\x27’\-]*){0,5})(\s*)([（(])([^()（）]{1,160})([)）])/g;
    const REVERSED_PINYIN_PAREN_RE =
      /[（(]([A-Za-z][A-Za-z\s\-]{1,36})\s*[,，;；、]\s*([\u4e00-\u9fff]{2,10})[)）]/g;

    paragraphs.forEach((pEl, pIdx) => {
      if (isInsideTableCell(pEl)) {
        // 表格单元格内按 body 语境检查术语
      }
      const { rawText } = collectEditableRuns(pEl);
      if (!rawText || !rawText.trim()) return;
      const trimmed = rawText.trim();
      const inTable = isInsideTableCell(pEl);
      const pType = inTable ? "body" : classifyEnParagraph(rawText, clsCtx);

      if (pType === "en_abstract" || pType === "en_keywords") clsCtx.seenAbstract = true;
      if (pType === "h1" || pType === "h2" || pType === "h3") clsCtx.inBody = true;
      if (pType === "en_notes_heading") {
        clsCtx.inNotes = true;
        inSkipBack = false;
        return;
      }
      if (pType === "en_back_heading" || (!inTable && BACK_SKIP_HEADING_RE.test(trimmed))) {
        clsCtx.inNotes = false;
        inSkipBack = true;
        return;
      }
      if (SKIP_TYPES.has(pType) || inSkipBack) return;

      const zone =
        pType === "en_title" || pType === "en_abstract" || pType === "en_keywords"
          ? "front"
          : "body";

      // 若标题段内软换行混有中文副题名，仅扫描英文标题前半部分（跳过括号内的中文标注）
      let scanLimit = rawText.length;
      if (pType === "en_title") {
        scanLimit = findEnTitleEnd(rawText);
      }
      const scanText = rawText.slice(0, scanLimit);

      // 检测英文释义后倒置的 (tangxi, 汤洗) 写法（仅批注建议，不篡改英译）
      REVERSED_PINYIN_PAREN_RE.lastIndex = 0;
      let rpm;
      while ((rpm = REVERSED_PINYIN_PAREN_RE.exec(scanText)) !== null) {
        const pyCand = rpm[1].trim();
        const cjkCand = rpm[2].trim();
        const splitPy = rules.splitPinyinSyllables ? rules.splitPinyinSyllables(pyCand, cjkCand.length) : null;
        if (!splitPy) continue;
        const rSn = snippetAround(rawText, rpm.index, rpm.index + rpm[0].length);
        markCovered(pIdx, rpm.index, rpm.index + rpm[0].length);
        addIssue({
          category: "term",
          stage: "galley",
          action: "comment",
          paraIdx: pIdx,
          found: rpm[0],
          suggest: `${splitPy} (${cjkCand} ...)`,
          before: rSn.before,
          after: rSn.after,
          message: `英文刊术语规范：检测到“英文释义 (pinyin, 中文)”倒置写法，按本刊规范应为“Pinyin (中文 English)”，建议改为 “${splitPy} (${cjkCand} ...)”。`
        });
      }

      TERM_PAREN_RE.lastIndex = 0;
      let m;
      while ((m = TERM_PAREN_RE.exec(scanText)) !== null) {
        const fullPrefix = m[1];
        const ws = m[2];
        const open = m[3];
        const inner = m[4];
        const close = m[5];

        const hasCJK = /[\u4e00-\u9fff]/.test(inner);
        const hasBookMarks = /[《〈][^》〉]+[》〉]/.test(inner);
        const acuMatch = inner.match(ACU_RE);
        const isPureAcu = acuMatch && /^[\s\u4e00-\u9fff,，;；/]*$/.test(inner.replace(ACU_GLOBAL_RE, ""));
        // 跳过普通英文括号注释（既无中文、也无书名号、也非纯穴位代码）
        if (!hasCJK && !hasBookMarks && !isPureAcu) continue;
        // 跳过 (Fan She Zhong Shu 反射中枢) 这类括号开头为英文拼音的释义
        if (!isPureAcu && !hasBookMarks && /^[A-Z][a-z]+(?:\s+[A-Z]?[a-z]+)+/.test(inner.trim())) continue;
        // 跳过 Note / Fig / Table / 普通词
        if (/^(?:Note|Fig|Table)\s*\d+/i.test(inner.trim())) continue;

        const cleanTerm = trimLeadingStops(fullPrefix);
        if (!cleanTerm || NON_TERM_RE.test(cleanTerm)) continue;
        const termOffset = fullPrefix.length - cleanTerm.length;
        const termStart = m.index + termOffset;
        const parenStart = m.index + fullPrefix.length; // 含 ws
        const parenEnd = m.index + m[0].length;
        const key = normalizeKey(cleanTerm);
        if (!key || key.length < 2) continue;
        const hasYears = /\b(?:1\d{3}|20\d{2})\b/.test(inner);

        // 判定五类术语类别（herb 同时识别药典拉丁名正/倒序及植物学二名法如 Pinellia ternata；formula 同时识别中文尾字如 汤/丸/散/饮）
        const innerNoCjk = inner.replace(/[\u4e00-\u9fff]+/g, "").replace(/^[;；,，:：、·\s]+|[;；,，:：、·\s]+$/g, "").trim();
        const leadingCjk = (inner.match(/^[\u4e00-\u9fff]+/) || [""])[0];
        const hasFormulaCjkSuffix = /[汤丸散饮膏煎丹片方剂露酒茶]$/.test(leadingCjk);
        const isFormula = hasCJK && (FORMULA_RE.test(cleanTerm) || hasFormulaCjkSuffix);
        const hasPharmacopoeiaLatin = hasCJK && LATIN_HERB_RE.test(inner);
        const hasBotanicalBinomial =
          hasCJK &&
          !hasBookMarks &&
          !hasPharmacopoeiaLatin &&
          !isFormula &&
          /^[A-Z][a-z]{2,}\s+[a-z]{3,}(?:\s+[a-z]{2,})?$/.test(innerNoCjk) &&
          !/(?:\s+(?:chart|charts|image|images|diagram|diagrams|figure|map|maps|view|views|book|books|text|texts|body|part|parts|form|forms|line|lines|type|types|name|names|work|works|site|sites|area|zone|note|notes|term|terms|word|words|marrow|organ|organs|nerve|nerves|pulse|point|points|meridian|meridians|classic|canon|history|study|theory|method|record|system|center|vessel|channel|flavor|nature|effect|origin|source|factor|status|model|level|order|value|power|force|stage|phase|cycle|layer|field|group|class|scale|range|ratio|index|style|genre|plate|table|graph|sheet|frame|space|place|story|essay|guide|draft|print|piece|sense|state|world|house|press|medicine|diagnosis|treatment|therapy|practice|science|culture|concept|process|meaning|writing|reading|edition|version|section|chapter|passage|comment|summary|context|pattern|feature|quality|emotion|healing|harming|rhyming|opening|closing|disease|illness|symptom|syndrome|passage|caption|heading|library|archive|museum))$/i.test(innerNoCjk);
        let category = "name_or_term";
        if (hasBookMarks) {
          category = "book";
        } else if (isPureAcu) {
          category = "acupoint";
        } else if (hasPharmacopoeiaLatin || hasBotanicalBinomial) {
          category = "herb";
        } else if (isFormula) {
          category = "formula";
        }

        const sn = snippetAround(rawText, termStart, parenEnd);

        const countCjk = (str) => (str.match(/[\u4e00-\u9fff]/g) || []).length;
        const fixMergedPinyin = (term, cjkCount) => {
          if (!rules.splitPinyinSyllables || !cjkCount) return term;
          const words = term.trim().split(/[\s\-]+/).filter(Boolean);
          if (words.length >= cjkCount) return term;
          const split = rules.splitPinyinSyllables(term, cjkCount);
          return split || term;
        };
        // 若前缀混入句首英文词（如 "Botanical example uses Chuanxiong"），从右侧定位实际拼音词起始偏移
        const narrowTermToPinyin = (fullTermStr, startOff, cjkCount) => {
          if (!rules.splitPinyinSyllables || !cjkCount) {
            return { term: fullTermStr, start: startOff, fixed: fullTermStr };
          }
          const tokens = fullTermStr.trim().split(/[\s\-]+/).filter(Boolean);
          // 词数已与汉字数完全一致时绝不向内截断（避免把 "Fan Xie Ye" 误拆为 "Xi E Ye"）
          if (tokens.length === cjkCount) {
            return { term: fullTermStr, start: startOff, fixed: fullTermStr };
          }
          const direct = fixMergedPinyin(fullTermStr, cjkCount);
          if (direct !== fullTermStr) {
            return { term: fullTermStr, start: startOff, fixed: direct };
          }
          const mWords = [];
          const wr = /\S+/g;
          let wm;
          while ((wm = wr.exec(fullTermStr)) !== null) {
            mWords.push({ word: wm[0], idx: wm.index });
          }
          // 仅当存在比汉字数更多词、或最后一个词确实是待切分的连写拼音（>1音节）时才从右侧收窄
          if (mWords.length >= 2 && mWords.length > cjkCount) {
            const sliceIdx = mWords[mWords.length - 1].idx;
            const lastCand = fullTermStr.slice(sliceIdx);
            const splitLast = rules.splitPinyinSyllables(lastCand, cjkCount);
            if (splitLast && splitLast !== lastCand) {
              return { term: lastCand, start: startOff + sliceIdx, fixed: splitLast };
            }
          }
          return { term: fullTermStr, start: startOff, fixed: fullTermStr };
        };

        if (zone === "front") {
          // 标题/摘要/关键词语境：按 PAP_格式.docx 规则去中文与非法分隔符、重排倒序药典拉丁名、切分连写拼音
          if (category === "book") {
            const bmInner = inner.match(/[《〈]([^》〉]+)[》〉]/);
            const cjkBookLen = bmInner ? countCjk(bmInner[1]) : 0;
            const fixedTerm = fixMergedPinyin(cleanTerm, cjkBookLen);
            const stripped = inner
              .replace(/[《〈][^》〉]+[》〉][\s;；,，:：、·]*/g, "")
              .trim();
            if (stripped && /[A-Za-z]/.test(stripped)) {
              const foundSpan = rawText.slice(termStart, parenEnd);
              const suggestSpan = `${fixedTerm} (${stripped})`;
              if (fixedTerm !== cleanTerm) recordLearnedPinyin(cleanTerm, fixedTerm);
              if (foundSpan !== suggestSpan) {
                addIssueTracked({
                  category: "term",
                  action: "revise",
                  paraIdx: pIdx,
                  start: termStart,
                  end: parenEnd,
                  found: foundSpan,
                  suggest: suggestSpan,
                  before: sn.before,
                  after: sn.after,
                  message:
                    fixedTerm !== cleanTerm
                      ? "英文刊书名规范：标题/摘要/关键词中书名须逐字分写拼音并使用 pinyin (English title)，不带《中文》及多余分号。"
                      : "英文刊书名规范：标题/摘要/关键词中书名须用 pinyin (English title)，不带《中文》。"
                });
              }
            } else {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: rawText.slice(termStart, parenEnd),
                suggest: `${fixedTerm} (English title)`,
                before: sn.before,
                after: sn.after,
                message: "英文刊书名规范：标题/摘要/关键词中书名须为 pinyin (English title)，请补充英文译名并删去《中文》。"
              });
            }
          } else if (category === "herb") {
            const cjkM = inner.match(/[\u4e00-\u9fff]+/);
            const cjkLen = cjkM ? cjkM[0].length : 0;
            const fixedTerm = fixMergedPinyin(cleanTerm, cjkLen);
            let stripped = inner
              .replace(/[\u4e00-\u9fff]+[\s;；,，:：、·]*/g, "")
              .replace(/^[;；,，:：、·\s]+/, "")
              .trim();
            const notes = [];
            if (fixedTerm !== cleanTerm) {
              recordLearnedPinyin(cleanTerm, fixedTerm);
              notes.push(`拼音逐字分写（${cleanTerm} → ${fixedTerm}）`);
            }
            if (stripped && /[;；,，:：、]/.test(inner)) notes.push("去除非法分隔符");
            if (stripped && rules.reorderHerbLatin) {
              const reord = rules.reorderHerbLatin(stripped);
              if (reord.changed) {
                notes.push(`药典拉丁名语序（${stripped} → ${reord.fixed}）`);
                stripped = reord.fixed;
              }
            }
            if (stripped && /[A-Za-z]/.test(stripped)) {
              const foundSpan = rawText.slice(termStart, parenEnd);
              const suggestSpan = `${fixedTerm} (${stripped})`;
              if (foundSpan !== suggestSpan) {
                addIssueTracked({
                  category: "term",
                  action: "revise",
                  paraIdx: pIdx,
                  start: termStart,
                  end: parenEnd,
                  found: foundSpan,
                  suggest: suggestSpan,
                  before: sn.before,
                  after: sn.after,
                  message: `英文刊药材规范：标题/摘要/关键词中药材须用 pinyin (Latin)，不带中文名${notes.length ? "；同时" + notes.join("、") : ""}。`
                });
              }
            }
          } else if (category === "acupoint") {
            const normCode = normalizeAcuCode(acuMatch[1]);
            const suggest = ` (${normCode})`;
            if (rawText.slice(parenStart, parenEnd) !== suggest) {
              addIssueTracked({
                category: "term",
                action: "revise",
                paraIdx: pIdx,
                start: parenStart,
                end: parenEnd,
                found: rawText.slice(parenStart, parenEnd),
                suggest,
                before: sn.before,
                after: sn.after,
                message: "英文刊穴位规范：标题/摘要/关键词中穴位须用 pinyin (code)，不带中文且代码无空格/连字符（如 LI5）。"
              });
            }
          } else if (category === "formula") {
            const cjkM = inner.match(/[\u4e00-\u9fff]+/);
            const fixedTerm = fixMergedPinyin(cleanTerm, cjkM ? cjkM[0].length : 0);
            if (fixedTerm !== cleanTerm) recordLearnedPinyin(cleanTerm, fixedTerm);
            addIssueTracked({
              category: "term",
              action: "revise",
              paraIdx: pIdx,
              start: termStart,
              end: parenEnd,
              found: rawText.slice(termStart, parenEnd),
              suggest: fixedTerm,
              before: sn.before,
              after: sn.after,
              message:
                fixedTerm !== cleanTerm
                  ? `英文刊方剂规范：标题/摘要/关键词中方剂仅保留逐字分写 pinyin（${cleanTerm} → ${fixedTerm}），不带括号内中文及英译。`
                  : "英文刊方剂规范：标题/摘要/关键词中方剂仅保留 pinyin，不带括号内中文及英译。"
            });
          } else if (hasCJK) {
            if (hasYears) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: rawText.slice(termStart, parenEnd),
                suggest: `${cleanTerm}`,
                before: sn.before,
                after: sn.after,
                message: "英文刊人名/术语规范：标题/摘要/关键词中人名及术语仅保留 pinyin，不带中文（此处含生卒年份，请人工确认是否保留年份）。"
              });
            } else {
              const cjkFront = (inner.match(/^[\u4e00-\u9fff]+/) || [""])[0];
              const frontNar =
                cjkFront.length >= 2 && !/[-]/.test(cleanTerm) && rules.splitPinyinSyllables
                  ? narrowTermToPinyin(cleanTerm, termStart, cjkFront.length)
                  : { term: cleanTerm, start: termStart, fixed: cleanTerm };
              const effFrontTerm = frontNar.term;
              const effFrontStart = frontNar.start;
              const effFrontTokens = effFrontTerm.trim().split(/[\s\-]+/).filter(Boolean);
              const shouldSplitFront =
                cjkFront.length >= 2 &&
                !/[-]/.test(effFrontTerm) &&
                rules.splitPinyinSyllables &&
                (effFrontTokens.length === 1 ||
                  (effFrontTokens.some((t) => /^[a-z]+$/.test(t)) && effFrontTokens.length <= cjkFront.length) ||
                  (effFrontTokens.length < cjkFront.length &&
                    (glossaryHerbCjk.has(cjkFront.slice(-2)) ||
                      glossaryHerbCjk.has(cjkFront.slice(-3)) ||
                      learnedPinyinMap.has(effFrontTokens[effFrontTokens.length - 1].toLowerCase()))));
              const fixedFront = shouldSplitFront
                ? rules.splitPinyinSyllables(effFrontTerm, cjkFront.length) || effFrontTerm
                : effFrontTerm;
              if (fixedFront !== effFrontTerm) {
                const fSn = snippetAround(rawText, effFrontStart, parenEnd);
                recordLearnedPinyin(effFrontTerm, fixedFront);
                addIssueTracked({
                  category: "term",
                  stage: "galley",
                  action: "revise",
                  paraIdx: pIdx,
                  start: effFrontStart,
                  end: parenEnd,
                  found: rawText.slice(effFrontStart, parenEnd),
                  suggest: fixedFront,
                  before: fSn.before,
                  after: fSn.after,
                  message: `英文刊术语拼音规范：标题/摘要/关键词中仅保留逐字分写且首字母大写的 pinyin（${effFrontTerm} → ${fixedFront}），并删去括号内中文与释义。`
                });
              } else {
                addIssueTracked({
                  category: "term",
                  action: "revise",
                  paraIdx: pIdx,
                  start: parenStart,
                  end: parenEnd,
                  found: rawText.slice(parenStart, parenEnd),
                  suggest: "",
                  before: sn.before,
                  after: sn.after,
                  message: "英文刊人名/术语规范：标题/摘要/关键词中仅保留 pinyin，删去括号内中文。"
                });
              }
            }
          }
          continue;
        }

        // 正文/图/表/Notes 语境：区分首次出现与重复出现（支持词尾后缀匹配避免前缀英文词漏检）
        const matchedPrev = findSeenTerm(seenTerms, cleanTerm);
        if (matchedPrev) {
          const { prev, term: matchedName } = matchedPrev;
          if (hasYears && hasCJK) {
            // 仅删中文与紧随逗号，保留 (1925–2008) 生卒年份
            const cleaned = inner.replace(/[\u4e00-\u9fff]+\s*[,，;；、]?\s*/g, "").trim();
            addIssueTracked({
              category: "term",
              action: "revise",
              paraIdx: pIdx,
              start: parenStart,
              end: parenEnd,
              found: rawText.slice(parenStart, parenEnd),
              suggest: cleaned ? ` (${cleaned})` : "",
              before: sn.before,
              after: sn.after,
              message: `英文刊术语规范：“${matchedName}”已在第 ${prev.firstParaIdx + 1} 段首次出现并加注，后续出现仅保留 pinyin（已保留年份）。`
            });
          } else {
            addIssueTracked({
              category: "term",
              action: "revise",
              paraIdx: pIdx,
              start: parenStart,
              end: parenEnd,
              found: rawText.slice(parenStart, parenEnd),
              suggest: "",
              before: sn.before,
              after: sn.after,
              message: `英文刊术语规范：“${matchedName}”已在第 ${prev.firstParaIdx + 1} 段首次出现并加注，后续出现仅保留 pinyin，删除重复注释。`
            });
          }
          continue;
        }

        // 正文首次出现：记录并校验格式完整性（同时记录标准空格版 key 以匹配后续不同写法）
        seenTerms.set(key, { category, firstParaIdx: pIdx, term: cleanTerm });
        if (category === "acupoint") {
          const normCode = normalizeAcuCode(acuMatch[1]);
          const suggest = ` (${normCode})`;
          if (hasCJK || acuMatch[1] !== normCode || open === "（" || close === "）") {
            addIssueTracked({
              category: "term",
              severity: "MAJOR",
              action: "revise",
              paraIdx: pIdx,
              start: parenStart,
              end: parenEnd,
              found: rawText.slice(parenStart, parenEnd),
              suggest,
              before: sn.before,
              after: sn.after,
              message: "英文刊穴位规范：正文首次出现格式为 pinyin (code)，如 Yangxi (LI5)，不带中文且代码无空格/连字符。"
            });
          }
          // 经穴全量知识库代码交叉核验（391 穴：检测穴名与国际代码不匹配，如 Hegu (合谷 ST36)）
          const acuCjk = (inner.match(/[\u4e00-\u9fff]{2,5}/) || [""])[0];
          const gAcu = acuCjk && glossary.acupoints ? glossary.acupoints[acuCjk] : null;
          if (gAcu && gAcu.code && normalizeAcuCode(gAcu.code) !== normCode) {
            addIssue({
              category: "term",
              severity: "CRITICAL",
              stage: "galley",
              action: "comment",
              paraIdx: pIdx,
              found: `${acuCjk} ${normCode}`,
              suggest: `${gAcu.pinyin} (${gAcu.code})`,
              before: sn.before,
              after: sn.after,
              message: `穴位代码核验错误（GB/T 12346-2021）：“${acuCjk}” 的国际标准代码应为 ${gAcu.code}，当前写为 ${normCode}，请务必核对！`
            });
          }
        } else if (category === "book") {
          const bmInner = inner.match(/([《〈]([^》〉]+)[》〉])([\s;；,，:：、·]*)(.*)/);
          if (bmInner) {
            const cjkTitle = bmInner[1];
            const cjkTitleBare = bmInner[2].trim();
            const sep = bmInner[3];
            const afterMark = bmInner[4].trim();
            const cjkLen = countCjk(cjkTitle);
            const fixedTerm = fixMergedPinyin(cleanTerm, cjkLen);
            const gBook = glossary.books ? glossary.books[cjkTitleBare] : null;
            if (!/[A-Za-z]{2,}/.test(afterMark)) {
              const suggestTitle = gBook ? `${gBook.pinyin} (${cjkTitle} ${gBook.en})` : `${fixedTerm} (${cjkTitle} English title)`;
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: rawText.slice(termStart, parenEnd),
                suggest: suggestTitle,
                before: sn.before,
                after: sn.after,
                message: gBook
                  ? `英文刊书名规范：正文首次出现须为 pinyin (《中文》 English title)；本刊已刊常用标准译名为 “${suggestTitle}”。`
                  : "英文刊书名规范：正文首次出现须为 pinyin (《中文》 English title)，请补充英文译名。"
              });
            } else {
              const badSep = /[;；,，:：、]/.test(sep);
              const badPinyin = fixedTerm !== cleanTerm;
              const badParen = open === "（" || close === "）" || ws !== " ";
              if (badPinyin) recordLearnedPinyin(cleanTerm, fixedTerm);
              if (badSep || badPinyin || badParen) {
                const reasons = [];
                if (badPinyin) reasons.push(`拼音逐字分写（${cleanTerm} → ${fixedTerm}）`);
                if (badSep) reasons.push("书名号与英文之间用空格、不加分号/逗号");
                if (badParen) reasons.push("使用半角圆括号且左括号前留 1 个空格");
                seenTerms.set(normalizeKey(fixedTerm), { category, firstParaIdx: pIdx, term: fixedTerm });
                addIssueTracked({
                  category: "term",
                  action: "revise",
                  paraIdx: pIdx,
                  start: termStart,
                  end: parenEnd,
                  found: rawText.slice(termStart, parenEnd),
                  suggest: `${fixedTerm} (${cjkTitle} ${afterMark})`,
                  before: sn.before,
                  after: sn.after,
                  message: `英文刊书名规范：${reasons.join("；")}（例：Huang Di Nei Jing (《黄帝内经》 The Yellow Emperor's Inner Classic)）。`
                });
              }
              if (gBook && normTitleCompare(afterMark) !== normTitleCompare(gBook.en)) {
                addIssue({
                  category: "term",
                  action: "comment",
                  paraIdx: pIdx,
                  found: afterMark,
                  suggest: `${gBook.pinyin} (${cjkTitle} ${gBook.en})`,
                  before: sn.before,
                  after: sn.after,
                  message: `标准译名参考：本刊已刊常用译名为 “${gBook.pinyin} (${cjkTitle} ${gBook.en})”，请核对是否需统一（不自动替换）。`
                });
              }
            }
          }
        } else if (category === "herb") {
          const hm = inner.match(/^([\u4e00-\u9fff]+)([\s;；,，:：、·]+)(.+)$/);
          if (hm) {
            const cjkPart = hm[1];
            const sep = hm[2];
            let latinPart = hm[3].trim();
            const gHerb = glossary.herbs ? glossary.herbs[cjkPart] : null;
            const nar = narrowTermToPinyin(cleanTerm, termStart, cjkPart.length);
            const effTerm = nar.term;
            const effStart = nar.start;
            const effWords = effTerm.trim().split(/[\s\-]+/).filter(Boolean);
            const fixedTerm = nar.fixed;
            const badPinyin = fixedTerm !== effTerm;
            const unsplitPinyin = effWords.length < cjkPart.length && !badPinyin;
            const badSep = /[;；,，:：、]/.test(sep);
            const reord = rules.reorderHerbLatin ? rules.reorderHerbLatin(latinPart) : { changed: false, fixed: latinPart };
            if (reord.changed) latinPart = reord.fixed;
            const badParen = open === "（" || close === "）" || ws !== " ";

            if (badPinyin || badSep || reord.changed || badParen) {
              const reasons = [];
              if (badPinyin) {
                recordLearnedPinyin(effTerm, fixedTerm);
                reasons.push(`拼音逐字分写并首字母大写（${effTerm} → ${fixedTerm}）`);
              }
              if (badSep) reasons.push(`中文名与拉丁名间仅用单个空格、不加“${sep.trim()}”`);
              if (reord.changed) reasons.push(`药典拉丁名语序改为药用部位在前（${hm[3].trim()} → ${latinPart}）`);
              if (badParen) reasons.push("使用半角圆括号且左括号前留 1 个空格");
              seenTerms.set(normalizeKey(effTerm), { category, firstParaIdx: pIdx, term: effTerm });
              seenTerms.set(normalizeKey(fixedTerm), { category, firstParaIdx: pIdx, term: fixedTerm });
              const effSn = snippetAround(rawText, effStart, parenEnd);
              addIssueTracked({
                category: "term",
                action: "revise",
                paraIdx: pIdx,
                start: effStart,
                end: parenEnd,
                found: rawText.slice(effStart, parenEnd),
                suggest: `${fixedTerm} (${cjkPart} ${latinPart})`,
                before: effSn.before,
                after: effSn.after,
                message: `英文刊药材规范：${reasons.join("；")}（官方示例：Fan Xie Ye (番泻叶 Folium Sennae)）。`
              });
            }
            if (unsplitPinyin) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: effTerm,
                suggest: gHerb ? `${gHerb.pinyin} (${cjkPart} ${gHerb.latin})` : "逐字分写拼音并首字母大写",
                before: sn.before,
                after: sn.after,
                message: `英文刊药材规范：“${effTerm}”对应 ${cjkPart.length} 个汉字，请核对是否应逐字分写拼音并首字母大写（例：Fan Xie Ye）。`
              });
            }
            if (hasBotanicalBinomial) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: hm[3].trim(),
                suggest: gHerb ? `${gHerb.pinyin} (${cjkPart} ${gHerb.latin})` : "药典拉丁名（如 Folium Sennae / Herba Ephedrae / Rhizoma Pinelliae）",
                before: sn.before,
                after: sn.after,
                message: gHerb
                  ? `英文刊药材规范：当前为植物学二名法，本刊/《中国药典》标准拉丁名为 “${gHerb.pinyin} (${cjkPart} ${gHerb.latin})”，请确认。`
                  : "英文刊药材规范：PAP_格式.docx 要求使用药典拉丁名（如 Folium Sennae、Herba Ephedrae、Rhizoma Pinelliae），当前为植物学二名法，请确认。"
              });
            } else if (gHerb && normTitleCompare(latinPart) !== normTitleCompare(gHerb.latin)) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: latinPart,
                suggest: `${gHerb.pinyin} (${cjkPart} ${gHerb.latin})`,
                before: sn.before,
                after: sn.after,
                message: `药典标准译名参考：“${cjkPart}”在本刊/《中国药典》常用标准写法为 “${gHerb.pinyin} (${cjkPart} ${gHerb.latin})”，请核对（不自动替换）。`
              });
            }
          } else {
            const cjkOnly = (inner.match(/^[\u4e00-\u9fff]+$/) || [""])[0];
            const gHerb = cjkOnly && glossary.herbs ? glossary.herbs[cjkOnly] : null;
            const withoutCjk = inner.replace(/[\u4e00-\u9fff]+/g, "").trim();
            if (!LATIN_HERB_RE.test(withoutCjk)) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: rawText.slice(termStart, parenEnd),
                suggest: gHerb ? `${gHerb.pinyin} (${cjkOnly} ${gHerb.latin})` : `${cleanTerm} (中文 Latin)`,
                before: sn.before,
                after: sn.after,
                message: gHerb
                  ? `英文刊药材规范：正文首次出现须为 pinyin (中文 Latin)，标准写法参考 “${gHerb.pinyin} (${cjkOnly} ${gHerb.latin})”。`
                  : "英文刊药材规范：正文首次出现须为 pinyin (中文 Latin)，如 Fan Xie Ye (番泻叶 Folium Sennae)。"
              });
            }
          }
        } else if (category === "formula") {
          const fm = inner.match(/^([\u4e00-\u9fff]+)([\s;；,，:：、·]+)(.+)$/);
          if (fm) {
            const cjkPart = fm[1];
            const sep = fm[2];
            const engPart = fm[3].trim();
            const gForm = glossary.formulas ? glossary.formulas[cjkPart] : null;
            const fixedTerm = fixMergedPinyin(cleanTerm, cjkPart.length);
            const badPinyin = fixedTerm !== cleanTerm;
            const badSep = /[;；,，:：、]/.test(sep);
            const badParen = open === "（" || close === "）" || ws !== " ";
            if (badPinyin || badSep || badParen) {
              const reasons = [];
              if (badPinyin) {
                recordLearnedPinyin(cleanTerm, fixedTerm);
                reasons.push(`拼音逐字分写（${cleanTerm} → ${fixedTerm}）`);
              }
              if (badSep) reasons.push(`中文名与英译间仅用空格、不加“${sep.trim()}”`);
              if (badParen) reasons.push("使用半角圆括号且左括号前留 1 个空格");
              seenTerms.set(normalizeKey(fixedTerm), { category, firstParaIdx: pIdx, term: fixedTerm });
              addIssueTracked({
                category: "term",
                action: "revise",
                paraIdx: pIdx,
                start: termStart,
                end: parenEnd,
                found: rawText.slice(termStart, parenEnd),
                suggest: `${fixedTerm} (${cjkPart} ${engPart})`,
                before: sn.before,
                after: sn.after,
                message: `英文刊方剂规范：${reasons.join("；")}（官方示例：Zhi Gan Cao Tang (炙甘草汤 Honey-fried Licorice Decoction)）。`
              });
            }
            if (gForm && normTitleCompare(engPart) !== normTitleCompare(gForm.en)) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: engPart,
                suggest: `${gForm.pinyin} (${cjkPart} ${gForm.en})`,
                before: sn.before,
                after: sn.after,
                message: `标准译名参考：方剂“${cjkPart}”常用译名为 “${gForm.pinyin} (${cjkPart} ${gForm.en})”，请核对（不自动替换）。`
              });
            }
          } else {
            const cjkOnly = (inner.match(/^[\u4e00-\u9fff]+$/) || [""])[0];
            const gForm = cjkOnly && glossary.formulas ? glossary.formulas[cjkOnly] : null;
            const withoutCjk = inner.replace(/[\u4e00-\u9fff]+/g, "").trim();
            if (!/[A-Za-z]{2,}/.test(withoutCjk)) {
              addIssue({
                category: "term",
                action: "comment",
                paraIdx: pIdx,
                found: rawText.slice(termStart, parenEnd),
                suggest: gForm ? `${gForm.pinyin} (${cjkOnly} ${gForm.en})` : `${cleanTerm} (中文 English)`,
                before: sn.before,
                after: sn.after,
                message: gForm
                  ? `英文刊方剂规范：正文首次出现须为 pinyin (中文 English)，常用译名参考 “${gForm.pinyin} (${cjkOnly} ${gForm.en})”。`
                  : "英文刊方剂规范：正文首次出现须为 pinyin (中文 English)，如 Zhi Gan Cao Tang (炙甘草汤 Honey-fried Licorice Decoction)。"
              });
            }
          }
        } else if (category === "name_or_term" && !hasYears) {
          // 通用中医药术语/炮制饮片拼音逐字分写与首字母大写（先查全量知识库 persons/acupoints/terms，保护历代名医姓名）
          const cjkHead = (inner.match(/^[\u4e00-\u9fff]+/) || [""])[0];
          const cjkOnly = (inner.match(/^[\u4e00-\u9fff]+$/) || [""])[0];
          const gHerbOnly = cjkOnly && glossary.herbs ? glossary.herbs[cjkOnly] : null;
          const gPerson = cjkHead && glossary.persons ? glossary.persons[cjkHead] : null;
          const gAcuOnly = cjkOnly && glossary.acupoints ? glossary.acupoints[cjkOnly] : null;
          const gWhoTerm =
            !gPerson && !gHerbOnly && !gAcuOnly && cjkHead && glossary.terms
              ? glossary.terms[cjkHead]
              : null;

          // A. 历代名医/作者（全量 181+ 人）：严格按 CMC Surname Givenname 规范，不按汉字数拆成三节
          if (gPerson) {
            const stdName = gPerson.pinyin;
            const stdKey = normalizeKey(stdName);
            const pTokens = cleanTerm.trim().split(/\s+/).filter(Boolean);
            let matchedSpan = null;
            let matchedStart = termStart;
            for (let ti = 0; ti < pTokens.length; ti++) {
              const cand = pTokens.slice(ti).join(" ");
              if (normalizeKey(cand) === stdKey) {
                matchedSpan = cand;
                const off = cleanTerm.indexOf(cand, ti === 0 ? 0 : cleanTerm.indexOf(pTokens[ti]));
                matchedStart = termStart + (off >= 0 ? off : 0);
                break;
              }
            }
            if (matchedSpan && matchedSpan !== stdName) {
              const pSn = snippetAround(rawText, matchedStart, parenEnd);
              seenTerms.set(stdKey, { category: "person", firstParaIdx: pIdx, term: stdName });
              addIssueTracked({
                category: "term",
                severity: "MAJOR",
                stage: "galley",
                action: "revise",
                paraIdx: pIdx,
                start: matchedStart,
                end: parenEnd,
                found: rawText.slice(matchedStart, parenEnd),
                suggest: `${stdName} (${inner.trim()})`,
                before: pSn.before,
                after: pSn.after,
                message: `英文刊人名规范：“${cjkHead}” 按 CMC 规范应拼写为 “${stdName}”（姓与名两词分开，名不拆字）。`
              });
            }
            continue;
          }

          // B. 经穴缺国际标准代码（391 穴）：如 Zusanli (足三里) -> Zusanli (ST36)
          if (gAcuOnly) {
            addIssue({
              category: "term",
              severity: "MAJOR",
              stage: "galley",
              action: "comment",
              paraIdx: pIdx,
              found: rawText.slice(termStart, parenEnd),
              suggest: `${gAcuOnly.pinyin} (${gAcuOnly.code})`,
              before: sn.before,
              after: sn.after,
              message: `英文刊穴位规范（GB/T 12346-2021）：穴位 “${cjkOnly}” 正文首次出现应标国际标准代码，建议写作 “${gAcuOnly.pinyin} (${gAcuOnly.code})”。`
            });
            continue;
          }

          const termTokens = cleanTerm.trim().split(/[\s\-]+/).filter(Boolean);
          const hasHerbSuffix =
            cjkHead.length >= 2 &&
            (glossaryHerbCjk.has(cjkHead.slice(-2)) ||
              glossaryHerbCjk.has(cjkHead.slice(-3)) ||
              learnedPinyinMap.has(termTokens[termTokens.length - 1].toLowerCase()));
          const isTcmPinyinTrigger =
            cjkHead.length >= 2 &&
            !/[-]/.test(cleanTerm) &&
            rules.splitPinyinSyllables &&
            (termTokens.length === 1 ||
              (termTokens.some((t) => /^[a-z]+$/.test(t)) && termTokens.length <= cjkHead.length) ||
              (termTokens.length < cjkHead.length && hasHerbSuffix));

          let fixedTerm = cleanTerm;
          let effStart = termStart;
          if (isTcmPinyinTrigger) {
            const nar = narrowTermToPinyin(cleanTerm, termStart, cjkHead.length);
            if (nar.fixed && nar.fixed !== nar.term) {
              fixedTerm = nar.fixed;
              effStart = nar.start;
              recordLearnedPinyin(nar.term, nar.fixed);
              seenTerms.set(normalizeKey(nar.term), { category, firstParaIdx: pIdx, term: nar.term });
              seenTerms.set(normalizeKey(nar.fixed), { category, firstParaIdx: pIdx, term: nar.fixed });
            }
          }

          const tm = inner.match(/^([\u4e00-\u9fff]+)([;；,，:：、]\s*)([A-Za-z].+)$/);
          const badPinyin = effStart !== termStart || fixedTerm !== cleanTerm;
          const badSep = Boolean(tm);
          const badParen = open === "（" || close === "）" || ws !== " ";

          if (badPinyin || (badSep && !gHerbOnly) || (badPinyin && badParen)) {
            const newInner = tm ? `${tm[1]} ${tm[3].trim()}` : inner.trim();
            const suggestStr = `${fixedTerm} (${newInner})`;
            const foundStr = rawText.slice(effStart, parenEnd);
            if (foundStr !== suggestStr) {
              const effSn = snippetAround(rawText, effStart, parenEnd);
              const reasons = [];
              if (badPinyin) reasons.push(`拼音逐字分写并首字母大写（${rawText.slice(effStart, termStart + cleanTerm.length)} → ${fixedTerm}）`);
              if (badSep) reasons.push(`中文与英译之间仅用单个空格、不加“${tm[2].trim()}”`);
              if (badParen) reasons.push("使用半角圆括号且左括号前留 1 个空格");
              addIssueTracked({
                category: "term",
                severity: "MAJOR",
                stage: "galley",
                action: "revise",
                paraIdx: pIdx,
                start: effStart,
                end: parenEnd,
                found: foundStr,
                suggest: suggestStr,
                before: effSn.before,
                after: effSn.after,
                message: `英文刊术语拼音规范：${reasons.join("；")}（如 Pao Zhi (炮制)、Qing Ban Xia (清半夏)）。`
              });
            }
          }

          // 已知中药仅写 (半夏) 缺拉丁名时，保留批注提醒补齐（不与上面的拼音修订冲突）
          if (gHerbOnly) {
            addIssue({
              category: "term",
              severity: "MAJOR",
              action: "comment",
              paraIdx: pIdx,
              found: rawText.slice(termStart, parenEnd),
              suggest: `${gHerbOnly.pinyin} (${cjkOnly} ${gHerbOnly.latin})`,
              before: sn.before,
              after: sn.after,
              message: `英文刊药材规范：药材“${cjkOnly}”正文首次出现建议补齐药典拉丁名 “${gHerbOnly.pinyin} (${cjkOnly} ${gHerbOnly.latin})”。`
            });
          } else if (tm && !badPinyin) {
            const suggest = ` (${tm[1]} ${tm[3].trim()})`;
            addIssueTracked({
              category: "term",
              severity: "MINOR",
              action: "revise",
              paraIdx: pIdx,
              start: parenStart,
              end: parenEnd,
              found: rawText.slice(parenStart, parenEnd),
              suggest,
              before: sn.before,
              after: sn.after,
              message: `英文刊术语规范：括号内中文与英译之间应使用单个空格，不加“${tm[2].trim()}”。`
            });
          }

          // C. WHO 2022 + CMC 核心术语（3,407+ 条）：全文每词最多 1 条 STYLE 标准译名参考
          if (gWhoTerm && !seenWhoTermHints.has(cjkHead)) {
            const authorGloss = inner
              .replace(/^[\u4e00-\u9fff]+[\s;；,，:：、·]*/, "")
              .trim();
            if (!authorGloss || normTitleCompare(authorGloss) !== normTitleCompare(gWhoTerm.en)) {
              seenWhoTermHints.add(cjkHead);
              addIssue({
                category: "term",
                severity: "STYLE",
                stage: "galley",
                action: "comment",
                paraIdx: pIdx,
                found: authorGloss ? `${cjkHead} (${authorGloss})` : cjkHead,
                suggest: `${gWhoTerm.pinyin} (${cjkHead} ${gWhoTerm.en})`,
                before: sn.before,
                after: sn.after,
                message: `WHO 2022 / CMC 标准译名参考：“${cjkHead}” 标准英译为 “${gWhoTerm.en}”（拼音：${gWhoTerm.pinyin}，来源：${gWhoTerm.src || "WHO2022"}），供核对（不自动替换）。`
              });
            }
          }
        }
      }
    });

    // Pass 2：全文拼音一致性统一（如裸出现的 Banxia / Paozhi）+ 独立倒序药典拉丁名重排
    const learnedKeys = [...learnedPinyinMap.keys()].sort((a, b) => b.length - a.length);
    const barePinyinRe = learnedKeys.length
      ? new RegExp(`\\b(${learnedKeys.map((k) => k.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")).join("|")})\\b`, "gi")
      : null;
    const standaloneHerbRe = rules.EN_HERB_REVERSED_STANDALONE_RE
      ? new RegExp(rules.EN_HERB_REVERSED_STANDALONE_RE.source, "g")
      : null;

    if (barePinyinRe || standaloneHerbRe) {
      const ctx2 = { seenEnTitle: false, seenZhTitle: false, seenAbstract: false, expectAbstractBody: false, inBody: false, inNotes: false };
      let inSkip2 = false;
      paragraphs.forEach((pEl, pIdx) => {
        const { rawText } = collectEditableRuns(pEl);
        if (!rawText || !rawText.trim()) return;
        const trimmed = rawText.trim();
        const inTable = isInsideTableCell(pEl);
        const pType = inTable ? "body" : classifyEnParagraph(rawText, ctx2);
        if (pType === "en_abstract" || pType === "en_keywords") ctx2.seenAbstract = true;
        if (pType === "h1" || pType === "h2" || pType === "h3") ctx2.inBody = true;
        if (pType === "en_notes_heading") {
          ctx2.inNotes = true;
          inSkip2 = false;
          return;
        }
        if (pType === "en_back_heading" || (!inTable && BACK_SKIP_HEADING_RE.test(trimmed))) {
          ctx2.inNotes = false;
          inSkip2 = true;
          return;
        }
        if (SKIP_TYPES.has(pType) || inSkip2) return;

        let scanLimit = rawText.length;
        if (pType === "en_title") scanLimit = findEnTitleEnd(rawText);
        const scanText = rawText.slice(0, scanLimit);
        const protMask = rules.buildProtectedMask(rawText);

        // 2a. 全文裸连写/小写拼音统一
        if (barePinyinRe) {
          barePinyinRe.lastIndex = 0;
          let bm;
          while ((bm = barePinyinRe.exec(scanText)) !== null) {
            const s = bm.index;
            const e = s + bm[0].length;
            if (protMask[s] || isCovered(pIdx, s, e)) continue;
            const prevCh = s > 0 ? rawText[s - 1] : "";
            const nextCh = e < rawText.length ? rawText[e] : "";
            if (prevCh === "/" || nextCh === "/") continue;
            const targetPinyin = learnedPinyinMap.get(bm[0].toLowerCase());
            if (!targetPinyin || bm[0] === targetPinyin) continue;
            const sn2 = snippetAround(rawText, s, e);
            addIssueTracked({
              category: "term",
              stage: "galley",
              action: "revise",
              paraIdx: pIdx,
              start: s,
              end: e,
              found: bm[0],
              suggest: targetPinyin,
              before: sn2.before,
              after: sn2.after,
              message: `清样全文拼音一致性规范：文中已规范为逐字分写拼音 “${targetPinyin}”，此处 “${bm[0]}” 同步统一。`
            });
          }
        }

        // 2b. 独立倒序药典拉丁名重排（如 Keywords 或正文括号外的 Pinelliae Rhizoma）
        if (standaloneHerbRe && rules.isLikelyReversedHerbLatin && rules.reorderHerbLatin) {
          standaloneHerbRe.lastIndex = 0;
          let hm;
          while ((hm = standaloneHerbRe.exec(scanText)) !== null) {
            const s = hm.index;
            const e = s + hm[0].length;
            if (protMask[s] || isCovered(pIdx, s, e)) continue;
            if (!rules.isLikelyReversedHerbLatin(hm[1])) continue;
            const reord = rules.reorderHerbLatin(hm[0]);
            if (!reord.changed || reord.fixed === hm[0]) continue;
            const sn2 = snippetAround(rawText, s, e);
            addIssueTracked({
              category: "term",
              stage: "galley",
              action: "revise",
              paraIdx: pIdx,
              start: s,
              end: e,
              found: hm[0],
              suggest: reord.fixed,
              before: sn2.before,
              after: sn2.after,
              message: `英文刊药典拉丁名语序规范：药用部位应置于属/种加词之前（${hm[0]} → ${reord.fixed}）。`
            });
          }
        }
      });
    }
  }

  // 英文版标点（全角误用/括号空格）、Fig/Table/Note 位置与顺序交叉核对、ORCID 格式校验
  function scanEnPunctAndCitations(paragraphs, rules, addIssue) {
    const FW_MAP = {
      "，": ",", "；": ";", "：": ":", "。": ".",
      "？": "?", "！": "!", "（": "(", "）": ")"
    };
    const FW_RE = /[，；：。？！（）]/g;
    const LATIN_HERB_RE = new RegExp(`\\b${rules.EN_LATIN_HERB_PREFIXES}\\b`);
    const ACU_RE = rules.EN_ACUPOINT_CODE_RE;
    const SKIP_TYPES = new Set(["empty", "en_author", "en_affil", "en_author_meta", "zh_subtitle", "en_back_heading", "en_notes_heading"]);
    const BACK_SKIP_RE = /^(Funding|Ethical approval|Author contributions?|Declaration of generative AI.*|Conflicts? of interest|Acknowledgments?|References?)\s*$/i;

    const clsCtx = { seenEnTitle: false, seenZhTitle: false, seenAbstract: false, expectAbstractBody: false, inBody: false, inNotes: false };
    let inSkipBack = false;

    const noteCites = [];     // { num, paraIdx, snippet }
    const noteDefNums = new Set();
    const figCites = new Set();
    const tableCites = new Set();
    const figCaptions = new Set();
    const tableCaptions = new Set();

    paragraphs.forEach((pEl, pIdx) => {
      const { rawText } = collectEditableRuns(pEl);
      if (!rawText || !rawText.trim()) return;
      const trimmed = rawText.trim();
      const inTable = isInsideTableCell(pEl);
      const pType = inTable ? "body" : classifyEnParagraph(rawText, clsCtx);

      if (pType === "en_abstract" || pType === "en_keywords") clsCtx.seenAbstract = true;
      if (pType === "h1" || pType === "h2" || pType === "h3") clsCtx.inBody = true;
      if (pType === "en_notes_heading") {
        clsCtx.inNotes = true;
        inSkipBack = false;
        return;
      }
      if (pType === "en_back_heading" || (!inTable && BACK_SKIP_RE.test(trimmed))) {
        clsCtx.inNotes = false;
        inSkipBack = true;
        return;
      }

      // ORCID 校验（允许在作者元数据行检测）
      const orcidM = rawText.match(/ORCID\s*[:：]\s*([^\s,;\]]+)/i);
      if (orcidM) {
        const val = orcidM[1].replace(/^https?:\/\/orcid\.org\//i, "").trim();
        if (val && !/^\[?0000-0000-0000-0000\]?$/.test(val) && !/^\d{4}-\d{4}-\d{4}-\d{3}[\dX]$/.test(val)) {
          const sn = snippetAround(rawText, orcidM.index, orcidM.index + orcidM[0].length);
          addIssue({
            category: "meta",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: orcidM[1],
            suggest: "0000-0000-0000-0000（16位数字）",
            before: sn.before,
            after: sn.after,
            message: `ORCID 格式不正确（应为 4-4-4-4 共 16 位，末位可为 X），当前为“${orcidM[1]}”。`
          });
        }
      }

      // 统计图/表题与 Note 定义
      if (pType === "en_figure_caption") {
        const fm = trimmed.match(/^Figure\s+(\d+)/i);
        if (fm) figCaptions.add(parseInt(fm[1], 10));
      } else if (pType === "en_table_caption") {
        const tm = trimmed.match(/^Table\s+(\d+)/i);
        if (tm) tableCaptions.add(parseInt(tm[1], 10));
      } else if (pType === "en_note_item") {
        const nm = trimmed.match(/^(?:Note\s+)?(\d+)\./i);
        if (nm) noteDefNums.add(parseInt(nm[1], 10));
      }

      if (SKIP_TYPES.has(pType) || inSkipBack) return;

      // 若标题段内软换行混有中文副题名，仅扫描英文标题前半部分（忽略括号内中文）
      let scanLimit = rawText.length;
      if (pType === "en_title") {
        let depth = 0;
        for (let i = 0; i < rawText.length - 1; i++) {
          const ch = rawText[i];
          if (ch === "(" || ch === "（") depth++;
          else if ((ch === ")" || ch === "）") && depth > 0) depth--;
          else if (depth === 0 && /[\u4e00-\u9fff]/.test(ch) && /[\u4e00-\u9fff]/.test(rawText[i + 1])) {
            scanLimit = i;
            break;
          }
        }
      }
      const scanText = rawText.slice(0, scanLimit);

      // 构造《...》保护掩码与含中文括号掩码，避免误改中文书名号内及已由 scanEnTcmTerms 整段修订的全角标点
      const bookMask = new Array(scanText.length).fill(false);
      const bookRe = /[《〈][^》〉]*[》〉]/g;
      let bm;
      while ((bm = bookRe.exec(scanText)) !== null) {
        for (let k = bm.index; k < bm.index + bm[0].length; k++) bookMask[k] = true;
      }
      const cjkParenRe = /[（(][^()（）]*[\u4e00-\u9fff][^()（）]*[)）]/g;
      let cpm;
      while ((cpm = cjkParenRe.exec(scanText)) !== null) {
        for (let k = cpm.index; k < cpm.index + cpm[0].length; k++) bookMask[k] = true;
      }
      const labelColonEnd =
        pType === "en_abstract" || pType === "en_keywords"
          ? (scanText.match(/^\s*(?:\[|【)?\s*(?:Abstract|Keywords?)\s*(?:\]|】)?\s*[:：]/i) || [""])[0].length
          : 0;

      // A. 英文正文全角标点修订
      FW_RE.lastIndex = 0;
      let fm;
      while ((fm = FW_RE.exec(scanText)) !== null) {
        const idx = fm.index;
        if (bookMask[idx]) continue;
        if (idx < labelColonEnd) continue;
        // 保护夹在两个汉字之间的全角标点
        const prevCh = idx > 0 ? scanText[idx - 1] : "";
        const nextCh = idx + 1 < scanText.length ? scanText[idx + 1] : "";
        if (/[\u4e00-\u9fff]/.test(prevCh) && /[\u4e00-\u9fff]/.test(nextCh)) continue;
        // 保护括号紧贴中文的全角左/右括号？（若由 scanEnTcmTerms 整括号修订则不会重叠）
        const repl = FW_MAP[fm[0]];
        const sn = snippetAround(rawText, idx, idx + 1);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: idx,
          end: idx + 1,
          found: fm[0],
          suggest: repl,
          before: sn.before,
          after: sn.after,
          message: `英文稿件中误用全角标点“${fm[0]}”，应改为半角“${repl}”。`
        });
      }

      // B. 英文/拼音后紧跟左括号缺空格（仅限括号内含中文/《/拉丁药名/穴位代码）
      const noSpaceRe = /([A-Za-z])(\(([^()]{1,120})\))/g;
      let nsm;
      while ((nsm = noSpaceRe.exec(scanText)) !== null) {
        const inner = nsm[3];
        if (!/[\u4e00-\u9fff《〈]/.test(inner) && !LATIN_HERB_RE.test(inner) && !ACU_RE.test(inner)) continue;
        const parenPos = nsm.index + 1;
        const sn = snippetAround(rawText, nsm.index, parenPos + 1);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: parenPos,
          end: parenPos + 1,
          found: "(",
          suggest: " (",
          before: sn.before,
          after: sn.after,
          message: "英文/拼音与左括号之间应保留 1 个半角空格。"
        });
      }

      // C. (Fig 1) / (fig. 1) 规范化与标点前移（若紧跟标点则由下方规则一次合并修订，避免重叠）
      const figBadRe = /\(([Ff]ig(?!s\.?)\.?\s*(\d+))\)/g;
      let fbm;
      while ((fbm = figBadRe.exec(scanText)) !== null) {
        const num = parseInt(fbm[2], 10);
        figCites.add(num);
        const want = `(Fig. ${num})`;
        const precededByPunct = /[.,;:]\s*$/.test(scanText.slice(Math.max(0, fbm.index - 4), fbm.index));
        if (fbm[0] !== want && !precededByPunct) {
          const sn = snippetAround(rawText, fbm.index, fbm.index + fbm[0].length);
          addIssue({
            category: "punct",
            action: "revise",
            paraIdx: pIdx,
            start: fbm.index,
            end: fbm.index + fbm[0].length,
            found: fbm[0],
            suggest: want,
            before: sn.before,
            after: sn.after,
            message: `英文刊图引用规范应为 “${want}”。`
          });
        }
      }
      const tblCiteRe = /\(Table\.?\s*(\d+)\)/gi;
      let tcm;
      while ((tcm = tblCiteRe.exec(scanText)) !== null) {
        tableCites.add(parseInt(tcm[1], 10));
      }
      const figTblAfterPunctRe = /([.,;:])(\s*)(\((?:[Ff]ig\.?\s*\d+|Table\.?\s*\d+)\))/g;
      let ftp;
      while ((ftp = figTblAfterPunctRe.exec(scanText)) !== null) {
        let normRef = ftp[3].replace(/\(([Ff]ig\.?\s*(\d+))\)/, "(Fig. $2)");
        const suggest = ` ${normRef}${ftp[1]}`;
        const sn = snippetAround(rawText, ftp.index, ftp.index + ftp[0].length);
        addIssue({
          category: "punct",
          action: "revise",
          paraIdx: pIdx,
          start: ftp.index,
          end: ftp.index + ftp[0].length,
          found: ftp[0],
          suggest,
          before: sn.before,
          after: sn.after,
          message: `英文刊规范：${normRef} 应置于标点符号之前（如 word ${normRef}${ftp[1]}）。`
        });
      }

      // D. 收集正文 (Note N) 引用序号用于顺序与定义核对（标点前移修订已由 scanAndNormalizeLabels 统一执行，避免重复）
      if (pType !== "en_note_item") {
        const noteRe = /\(Note\s+(\d+)\)/g;
        let nm;
        while ((nm = noteRe.exec(scanText)) !== null) {
          const num = parseInt(nm[1], 10);
          noteCites.push({
            num,
            paraIdx: pIdx,
            snippet: snippetAround(rawText, nm.index, nm.index + nm[0].length)
          });
        }
      }
    });

    // 校验 (Note N) 顺序
    let maxNoteSeen = 0;
    const seenNoteSet = new Set();
    for (const nc of noteCites) {
      if (nc.num < maxNoteSeen) {
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: nc.paraIdx,
          found: `(Note ${nc.num})`,
          suggest: `按顺序编号（前文已出现 Note ${maxNoteSeen}）`,
          before: nc.snippet.before,
          after: nc.snippet.after,
          message: `英文刊 Notes 规范：正文 (Note ${nc.num}) 顺序倒置（前文已出现 Note ${maxNoteSeen}），请核对并按数字顺序编排。`
        });
      } else if (seenNoteSet.has(nc.num)) {
        addIssue({
          category: "term",
          action: "comment",
          paraIdx: nc.paraIdx,
          found: `(Note ${nc.num})`,
          suggest: "核查是否重复引用同一注释",
          before: nc.snippet.before,
          after: nc.snippet.after,
          message: `英文刊 Notes 规范：(Note ${nc.num}) 在正文中重复引用，请确认是否需要合并或重新编号。`
        });
      }
      if (nc.num > maxNoteSeen) maxNoteSeen = nc.num;
      seenNoteSet.add(nc.num);
    }
    if (noteCites.length > 0 && noteDefNums.size > 0) {
      const missingDefs = [...seenNoteSet].filter((n) => !noteDefNums.has(n)).sort((a, b) => a - b);
      if (missingDefs.length) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: noteCites[0].paraIdx,
          found: `引用未定义 Note: ${missingDefs.join(", ")}`,
          suggest: "补齐文末 Notes 条目",
          before: "",
          after: "",
          message: `正文引用了 (Note ${missingDefs.join(" / ")})，但在文末 Notes 中未检测到对应条目。`
        });
      }
    }

    // 校验 Fig / Table 引用与图题表题一致性
    const missingFigs = [...figCites].filter((n) => !figCaptions.has(n)).sort((a, b) => a - b);
    if (missingFigs.length) {
      addIssue({
        category: "meta",
        action: "comment",
        paraIdx: 0,
        found: `缺少 Figure ${missingFigs.join(", ")} 图题`,
        suggest: "补齐图题",
        before: "",
        after: "",
        message: `正文引用了 Fig. ${missingFigs.join(", ")}，但未检测到对应 Figure 图题。`
      });
    }
    const missingTbls = [...tableCites].filter((n) => !tableCaptions.has(n)).sort((a, b) => a - b);
    if (missingTbls.length) {
      addIssue({
        category: "meta",
        action: "comment",
        paraIdx: 0,
        found: `缺少 Table ${missingTbls.join(", ")} 表题`,
        suggest: "补齐表题",
        before: "",
        after: "",
        message: `正文引用了 Table ${missingTbls.join(", ")}，但未检测到对应 Table 表题。`
      });
    }
  }

  // awesome-paper-proofreading 学术深层审校引擎（两阶段检测：CRITICAL / MAJOR / MINOR / STYLE）
  function scanAcademicProofread(paragraphs, edition, rules, addIssue) {
    if (edition !== "en") return;
    const typos = rules.EN_COMMON_TYPOS || {};
    const etAlVerbs = rules.EN_ET_AL_SINGULAR_VERBS || {};
    const lyList = rules.EN_LY_ADVERB_WHITELIST || [];
    const cliches = rules.EN_STYLE_CLICHES || [];
    const lyRe = lyList.length
      ? new RegExp(`\\b(${lyList.join("|")})-([a-z]{3,})\\b`, "gi")
      : null;
    const ACR_SKIP = new Set([
      "USA", "UK", "EU", "WHO", "UNESCO", "ORCID", "DOI", "URL", "HTTP", "HTTPS",
      "PDF", "XML", "HTML", "ISSN", "ISBN", "CNKI", "FDA", "NMPA", "NIH", "CDC",
      "COVID", "SARS", "HIV", "AIDS", "BC", "AD", "CE", "BCE", "AM", "PM",
      "II", "III", "IV", "VI", "VII", "VIII", "IX", "XI", "XII", "XIII", "XIV", "XV",
      "CMC", "PAP", "GB", "ISO", "US", "UN", "IT", "AI", "OK", "TV", "PHD", "MD",
      "MA", "BA", "MS", "BS", "DR", "MR", "MS", "ST", "NO", "EQ", "FIG", "TBL", "VOL",
      "CHN", "JPN", "KOR", "VNM", "USA", "ENG", "REF", "REFS", "NOTE", "NOTES", "TABLE"
    ]);
    const ACU_PREFIX_RE = /^(?:LU|LI|ST|SP|HT|SI|BL|KI|KD|PC|TE|SJ|TB|GB|LR|LV|GV|DU|CV|RN)\d{1,2}$/;
    const AN_NEEDED_RE =
      /\b([Aa])\s+(algorithm|analysis|approach|article|author|effect|element|empirical|enzyme|error|essential|evidence|example|excerpt|experiment|extract|hour|honor|honest|idea|image|index|indicator|infant|ingredient|injury|instance|instrument|interface|intervention|issue|item|observation|occurrence|option|organ|organism|outcome|overview|uncertainty|undergraduate|update|urban|urgent)\b/g;
    const A_NEEDED_RE =
      /\b([Aa]n)\s+(clinical|chinese|chemical|common|comparative|complex|comprehensive|control|conventional|decoction|detailed|different|direct|dose|drug|early|formula|general|good|herbal|high|historical|important|key|large|local|low|major|medical|method|minor|modern|new|novel|patient|pharmacological|plant|potential|practical|processed|processing|proper|quality|random|raw|recent|review|safety|sample|scientific|second|short|significant|simple|single|small|specific|standard|strong|study|system|systematic|traditional|treatment|typical|useful|valid|wide)\b/g;
    const OVERCLAIM_RE = /\b(outperforms?\s+all|superior\s+to\s+all|state-of-the-art|proves?\s+that)\b/gi;
    const STAT_HINT_RE =
      /\b(?:p\s*[<=>≤≥]|ci\b|confidence\s+interval|anova|t-test|chi-square|mann-whitney|wilcoxon|statistical|meta-analysis|\d+%)\b/i;

    const getSupMask = (items, len) => {
      const m = new Array(len).fill(false);
      for (const seg of items) {
        if (seg.kind !== "edit" || !seg.rPr) continue;
        const va = seg.rPr.getElementsByTagNameNS(W_NS, "vertAlign")[0];
        const val = va && (va.getAttributeNS(W_NS, "val") || va.getAttribute("w:val"));
        if (val === "superscript") {
          for (let i = seg.start; i < seg.end && i < len; i++) m[i] = true;
        }
      }
      return m;
    };
    const buildQuoteMask = (text) => {
      const m = new Array(text.length).fill(false);
      const qRe = /"[^"\n]{1,400}"|“[^”\n]{1,400}”/g;
      let qm;
      while ((qm = qRe.exec(text)) !== null) {
        for (let i = qm.index; i < qm.index + qm[0].length; i++) m[i] = true;
      }
      return m;
    };

    const clsCtx = { seenEnTitle: false, seenZhTitle: false, seenAbstract: false, expectAbstractBody: false, inBody: false, inNotes: false };
    let inRefs = false;
    let absBodyCount = 0;
    let prevRole = "";
    let prevParaIdx = -1;
    const frontExpanded = new Set();
    const frontFlagged = new Set();
    const bodyExpanded = new Set();
    const bodyFlagged = new Set();
    const figCapParas = new Map();   // num -> paraIdx
    const tblCapParas = new Map();   // num -> paraIdx
    const figCiteOrder = [];         // { num, paraIdx }
    const tblCiteOrder = [];
    const seenFigCite = new Set();
    const seenTblCite = new Set();
    const SKIP_TYPES = new Set(["en_author", "en_affil", "en_author_meta", "zh_subtitle", "en_back_heading", "en_notes_heading"]);

    paragraphs.forEach((pEl, pIdx) => {
      const { items, rawText } = collectEditableRuns(pEl);
      if (!rawText || !rawText.trim()) return;
      const trimmed = rawText.trim();
      const inTable = isInsideTableCell(pEl);
      if (!inTable && /^References?\s*[：:.]?$/i.test(trimmed)) {
        inRefs = true;
        return;
      }
      if (inRefs) return;

      const pType = inTable ? "body" : classifyEnParagraph(rawText, clsCtx);
      if (pType === "en_abstract" || pType === "en_keywords") clsCtx.seenAbstract = true;
      if (pType === "h1" || pType === "h2" || pType === "h3") clsCtx.inBody = true;
      if (pType === "en_notes_heading") clsCtx.inNotes = true;
      if (pType === "en_back_heading") clsCtx.inNotes = false;

      // Heading glue check (Category D): H1 immediately followed by H2
      if (!inTable && prevRole === "h1" && pType === "h2") {
        addIssue({
          category: "meta",
          severity: "STYLE",
          stage: "galley",
          action: "comment",
          paraIdx: prevParaIdx,
          found: "一级标题后直接紧跟二级标题",
          suggest: "补充 1–2 句引导概述",
          before: "",
          after: "",
          message: "章节过渡提示（awesome-paper-proofreading Category D）：一级标题后建议先补充 1–2 句总体概述，再展开二级小节。"
        });
      }
      if (!inTable) {
        prevRole = pType;
        prevParaIdx = pIdx;
      }

      if (SKIP_TYPES.has(pType)) return;
      const protMask = rules.buildProtectedMask(rawText);
      const supMask = getSupMask(items, rawText.length);
      const quoteMask = buildQuoteMask(rawText);

      // 1. Abstract 结构检查（Category G）
      if (pType === "en_abstract") {
        const absBodyOnly = trimmed.replace(/^(?:\[|【)?\s*Abstract\s*(?:\]|】)?\s*[:：.]?\s*/i, "").trim();
        if (absBodyOnly.length >= 25) {
          absBodyCount++;
          if (absBodyCount === 2) {
            addIssue({
              category: "meta",
              severity: "CRITICAL",
              stage: "galley",
              action: "comment",
              paraIdx: pIdx,
              found: "Abstract 包含多个自然段",
              suggest: "合并为单个自然段",
              before: absBodyOnly.slice(0, 32),
              after: "…",
              message: "摘要规范（awesome-paper-proofreading Category G）：英文摘要应为单个完整自然段，当前检测到多段，请合并。"
            });
          }
          // 摘要内禁引文献
          const absCiteM = rawText.match(/\[\s*\d+(?:\s*[,–-]\s*\d+)*\s*\]/);
          const hasSupDigit = items.some((seg) => {
            if (seg.kind !== "edit" || !seg.rPr) return false;
            const va = seg.rPr.getElementsByTagNameNS(W_NS, "vertAlign")[0];
            const val = va && (va.getAttributeNS(W_NS, "val") || va.getAttribute("w:val"));
            return val === "superscript" && /^\d/.test(seg.text.trim());
          });
          if (absCiteM || hasSupDigit) {
            addIssue({
              category: "ref",
              severity: "CRITICAL",
              stage: "galley",
              action: "comment",
              paraIdx: pIdx,
              found: absCiteM ? absCiteM[0] : "上标引文",
              suggest: "删除摘要中的参考文献引用",
              before: "",
              after: "",
              message: "摘要规范（awesome-paper-proofreading Category G）：英文摘要中不应包含参考文献引用。"
            });
          }
        }
      }

      // 2. 图表题注登记 & meta-opener 检查（Category E）
      if (pType === "en_figure_caption") {
        const fm = trimmed.match(/^Figure\s+(\d+)/i);
        if (fm) figCapParas.set(parseInt(fm[1], 10), pIdx);
        if (/\b(?:This\s+figure\s+(?:shows|illustrates|depicts|presents))\b/i.test(trimmed)) {
          addIssue({
            category: "term",
            severity: "MINOR",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: "This figure shows...",
            suggest: "直接描述图内容，删去元表述开头",
            before: "",
            after: "",
            message: "图题规范（awesome-paper-proofreading Category E）：图题应直接说明对象与要点，避免以 “This figure shows...” 开头。"
          });
        }
      } else if (pType === "en_table_caption") {
        const tm = trimmed.match(/^Table\s+(\d+)/i);
        if (tm) tblCapParas.set(parseInt(tm[1], 10), pIdx);
        if (/\b(?:This\s+table\s+(?:shows|summarizes|presents|lists))\b/i.test(trimmed)) {
          addIssue({
            category: "term",
            severity: "MINOR",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: "This table shows...",
            suggest: "直接描述表内容，删去元表述开头",
            before: "",
            after: "",
            message: "表题规范（awesome-paper-proofreading Category E）：表题应直接说明对象与要点，避免以 “This table shows...” 开头。"
          });
        }
      } else {
        // 正文图表引用顺序登记
        const fRefRe = /\b(?:Fig\.?|Figure)\s*(\d+)\b/g;
        let fr;
        while ((fr = fRefRe.exec(rawText)) !== null) {
          const n = parseInt(fr[1], 10);
          if (!seenFigCite.has(n)) {
            seenFigCite.add(n);
            figCiteOrder.push({ num: n, paraIdx: pIdx });
          }
        }
        const tRefRe = /\bTable\.?\s*(\d+)\b/g;
        let tr;
        while ((tr = tRefRe.exec(rawText)) !== null) {
          const n = parseInt(tr[1], 10);
          if (!seenTblCite.has(n)) {
            seenTblCite.add(n);
            tblCiteOrder.push({ num: n, paraIdx: pIdx });
          }
        }
      }

      // 3. 高置信度拼写错误（CRITICAL 自动修订，Category B）
      const wordRe = /\b([A-Za-z]{3,})\b/g;
      let wm;
      while ((wm = wordRe.exec(rawText)) !== null) {
        const s = wm.index;
        const e = s + wm[0].length;
        if (protMask[s] || supMask[s] || quoteMask[s]) continue;
        const w = wm[1];
        const low = w.toLowerCase();
        if (!Object.prototype.hasOwnProperty.call(typos, low)) continue;
        const base = typos[low];
        const fixed =
          w === w.toUpperCase()
            ? base.toUpperCase()
            : w[0] === w[0].toUpperCase()
            ? base[0].toUpperCase() + base.slice(1)
            : base;
        const sn = snippetAround(rawText, s, e);
        addIssue({
          category: "term",
          severity: "CRITICAL",
          stage: "galley",
          action: "revise",
          paraIdx: pIdx,
          start: s,
          end: e,
          found: w,
          suggest: fixed,
          before: sn.before,
          after: sn.after,
          message: `学术拼写纠错（awesome-paper-proofreading Category B）：疑似拼写错误 “${w}” → “${fixed}”。`
        });
      }

      // 4. et al. 后误接单数动词 & 漏句点（Categories B & F）
      const etAlVerbRe = /\bet\s+al\.\s+([a-z]+)\b/g;
      let evm;
      while ((evm = etAlVerbRe.exec(rawText)) !== null) {
        const v = evm[1];
        if (!Object.prototype.hasOwnProperty.call(etAlVerbs, v)) continue;
        const vStart = evm.index + evm[0].length - v.length;
        const vEnd = vStart + v.length;
        if (protMask[vStart] || quoteMask[vStart]) continue;
        const sn = snippetAround(rawText, evm.index, vEnd);
        addIssue({
          category: "term",
          severity: "MAJOR",
          stage: "galley",
          action: "revise",
          paraIdx: pIdx,
          start: vStart,
          end: vEnd,
          found: v,
          suggest: etAlVerbs[v],
          before: sn.before,
          after: sn.after,
          message: `主谓一致（awesome-paper-proofreading Category B）：“et al.” 表示多位作者，谓语动词应使用复数 “${etAlVerbs[v]}”。`
        });
      }
      const etAlNoDotRe = /\bet\s+al\b(?!\.)/g;
      let enbm;
      while ((enbm = etAlNoDotRe.exec(rawText)) !== null) {
        if (protMask[enbm.index] || quoteMask[enbm.index]) continue;
        const sn = snippetAround(rawText, enbm.index, enbm.index + enbm[0].length);
        addIssue({
          category: "punct",
          severity: "MINOR",
          stage: "galley",
          action: "revise",
          paraIdx: pIdx,
          start: enbm.index,
          end: enbm.index + enbm[0].length,
          found: enbm[0],
          suggest: "et al.",
          before: sn.before,
          after: sn.after,
          message: "学术格式规范：“et al” 后须加句点（et al.）。"
        });
      }

      // 5. i.e. / e.g. 后缺逗号（Category F）
      const ieEgRe = /\b(i\.e\.|e\.g\.)(\s+)(?=[A-Za-z0-9])/gi;
      let iem;
      while ((iem = ieEgRe.exec(rawText)) !== null) {
        const s = iem.index;
        const e = s + iem[1].length;
        if (protMask[s] || quoteMask[s]) continue;
        const sn = snippetAround(rawText, s, e + 4);
        addIssue({
          category: "punct",
          severity: "MINOR",
          stage: "galley",
          action: "revise",
          paraIdx: pIdx,
          start: s,
          end: e,
          found: iem[1],
          suggest: `${iem[1]},`,
          before: sn.before,
          after: sn.after,
          message: `美式学术标点规范：“${iem[1]}” 后通常须加逗号（${iem[1]},）。`
        });
      }

      // 6. 确定性冠词 a/an 纠错（Category B）
      AN_NEEDED_RE.lastIndex = 0;
      let anm;
      while ((anm = AN_NEEDED_RE.exec(rawText)) !== null) {
        const s = anm.index;
        const e = s + anm[1].length;
        if (protMask[s] || quoteMask[s]) continue;
        const want = anm[1] === "A" ? "An" : "an";
        const sn = snippetAround(rawText, s, s + anm[0].length);
        addIssue({
          category: "term",
          severity: "MAJOR",
          stage: "galley",
          action: "revise",
          paraIdx: pIdx,
          start: s,
          end: e,
          found: anm[1],
          suggest: want,
          before: sn.before,
          after: sn.after,
          message: `冠词用法（awesome-paper-proofreading Category B）：元音音素开头词 “${anm[2]}” 前应使用 “${want}”。`
        });
      }
      A_NEEDED_RE.lastIndex = 0;
      let am;
      while ((am = A_NEEDED_RE.exec(rawText)) !== null) {
        const s = am.index;
        const e = s + am[1].length;
        if (protMask[s] || quoteMask[s]) continue;
        const want = am[1] === "An" ? "A" : "a";
        const sn = snippetAround(rawText, s, s + am[0].length);
        addIssue({
          category: "term",
          severity: "MAJOR",
          stage: "galley",
          action: "revise",
          paraIdx: pIdx,
          start: s,
          end: e,
          found: am[1],
          suggest: want,
          before: sn.before,
          after: sn.after,
          message: `冠词用法（awesome-paper-proofreading Category B）：辅音音素开头词 “${am[2]}” 前应使用 “${want}”。`
        });
      }

      // 7. -ly 副词禁接连字符（Category I Rule 2）
      if (lyRe) {
        lyRe.lastIndex = 0;
        let lym;
        while ((lym = lyRe.exec(rawText)) !== null) {
          const hyPos = lym.index + lym[1].length;
          if (protMask[hyPos] || quoteMask[hyPos]) continue;
          const sn = snippetAround(rawText, lym.index, lym.index + lym[0].length);
          addIssue({
            category: "punct",
            severity: "MINOR",
            stage: "galley",
            action: "revise",
            paraIdx: pIdx,
            start: hyPos,
            end: hyPos + 1,
            found: "-",
            suggest: " ",
            before: sn.before,
            after: sn.after,
            message: `连字符规范（awesome-paper-proofreading Category I）：“-ly” 副词修饰形容词/分词时不应加连字符（${lym[0]} → ${lym[1]} ${lym[2]}）。`
          });
        }
      }

      // 8. 缩写首现展开核查（摘要与正文分别统计，Categories C & G）
      if (pType !== "en_title" && pType !== "en_keywords") {
        const expSet = pType === "en_abstract" ? frontExpanded : bodyExpanded;
        const flgSet = pType === "en_abstract" ? frontFlagged : bodyFlagged;
        // 先登记本段括号内已定义的缩写，如 (HPLC)
        const defRe = /[A-Za-z][a-z\s\-]{3,}\(([A-Z][A-Z0-9-]{1,5})\)/g;
        let dfm;
        while ((dfm = defRe.exec(rawText)) !== null) expSet.add(dfm[1]);
        const acrRe = /\b([A-Z][A-Z0-9]{1,5}(?:-[A-Z0-9]{1,4})?)\b/g;
        let acm;
        while ((acm = acrRe.exec(rawText)) !== null) {
          const acr = acm[1];
          const s = acm.index;
          if (protMask[s] || supMask[s] || quoteMask[s]) continue;
          if ((acr.match(/[A-Z]/g) || []).length < 2) continue;
          if (ACR_SKIP.has(acr) || ACU_PREFIX_RE.test(acr)) continue;
          if (expSet.has(acr) || flgSet.has(acr)) continue;
          // 若紧挨括号释义也视为已展开
          if (/^\s*\(/.test(rawText.slice(s + acr.length, s + acr.length + 4))) {
            expSet.add(acr);
            continue;
          }
          flgSet.add(acr);
          const sn = snippetAround(rawText, s, s + acr.length);
          addIssue({
            category: "term",
            severity: "MAJOR",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: acr,
            suggest: `首次出现给出英文全称 (${acr})`,
            before: sn.before,
            after: sn.after,
            message: `缩略语规范（awesome-paper-proofreading Category C/G）：${pType === "en_abstract" ? "摘要" : "正文"}中 “${acr}” 首次出现前未检测到英文全称展开，请核对。`
          });
        }
      }

      // 9. 夸大表述 / 无统计检验的 "significantly"（Category C）
      if (/\bsignificantly\b/i.test(rawText) && !STAT_HINT_RE.test(rawText) && pType !== "en_title") {
        const sm = rawText.match(/\bsignificantly\b/i);
        const sn = snippetAround(rawText, sm.index, sm.index + sm[0].length);
        addIssue({
          category: "term",
          severity: "MAJOR",
          stage: "galley",
          action: "comment",
          paraIdx: pIdx,
          found: sm[0],
          suggest: "substantially / markedly（或补充 P 值/统计检验）",
          before: sn.before,
          after: sn.after,
          message: "科学严谨性提示（awesome-paper-proofreading Category C）：本段使用 “significantly” 但未见 P 值/置信区间等统计检验，建议补数据或改用 “substantially / markedly”。"
        });
      }
      OVERCLAIM_RE.lastIndex = 0;
      let ocm;
      while ((ocm = OVERCLAIM_RE.exec(rawText)) !== null) {
        if (quoteMask[ocm.index]) continue;
        const sn = snippetAround(rawText, ocm.index, ocm.index + ocm[0].length);
        addIssue({
          category: "term",
          severity: "MAJOR",
          stage: "galley",
          action: "comment",
          paraIdx: pIdx,
          found: ocm[0],
          suggest: "改用更审慎客观的定量表述",
          before: sn.before,
          after: sn.after,
          message: `科学严谨性提示（awesome-paper-proofreading Category C）：“${ocm[0]}” 属绝对化/强结论表述，请核对是否有充分证据支撑。`
        });
      }

      // 10. 学术文风与 AI 腔提示（STYLE 批注，绝不自动替换，Categories A/B）
      const emDashRe = /[A-Za-z0-9]\s*—\s*[A-Za-z0-9]/g;
      let emm;
      while ((emm = emDashRe.exec(rawText)) !== null) {
        if (protMask[emm.index] || quoteMask[emm.index]) continue;
        const sn = snippetAround(rawText, emm.index, emm.index + emm[0].length);
        addIssue({
          category: "punct",
          severity: "STYLE",
          stage: "galley",
          action: "comment",
          paraIdx: pIdx,
          found: emm[0],
          suggest: "改用逗号、冒号或分号",
          before: sn.before,
          after: sn.after,
          message: "学术文风/AI 写作信号（awesome-paper-proofreading Category A）：检测到英文破折号 “—”，建议改为逗号、冒号或分号。"
        });
      }
      for (const cl of cliches) {
        cl.pattern.lastIndex = 0;
        let cm;
        while ((cm = cl.pattern.exec(rawText)) !== null) {
          if (quoteMask[cm.index]) continue;
          const sn = snippetAround(rawText, cm.index, cm.index + cm[0].length);
          addIssue({
            category: "term",
            severity: "STYLE",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: cm[0],
            suggest: cl.suggest,
            before: sn.before,
            after: sn.after,
            message: cl.message
          });
        }
      }
      if (pType === "body" && !inTable) {
        const conjStartRe = /(?:^|[.!?]\s+)(And|But|So)\s+[a-z]/g;
        let csm;
        while ((csm = conjStartRe.exec(rawText)) !== null) {
          if (quoteMask[csm.index]) continue;
          const sn = snippetAround(rawText, csm.index, csm.index + csm[0].length);
          addIssue({
            category: "term",
            severity: "STYLE",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: csm[1],
            suggest: "改用 Moreover / However / Therefore 或并入前句",
            before: sn.before,
            after: sn.after,
            message: `正式学术语体提示（awesome-paper-proofreading Category A）：避免以并列连词 “${csm[1]}” 开启句子。`
          });
        }
      }
    });

    // 11. 图表首引顺序与孤立图表核查（Category E）
    const checkOrder = (arr, label) => {
      let maxSeen = 0;
      for (const it of arr) {
        if (it.num < maxSeen) {
          addIssue({
            category: "meta",
            severity: "MAJOR",
            stage: "galley",
            action: "comment",
            paraIdx: it.paraIdx,
            found: `${label} ${it.num} 出现在 ${label} ${maxSeen} 之后`,
            suggest: "按升序调整首次引用顺序",
            before: "",
            after: "",
            message: `图表引用顺序异常（awesome-paper-proofreading Category E）：正文中 ${label} ${it.num} 首次出现在 ${label} ${maxSeen} 之后，请核对编号。`
          });
        }
        if (it.num > maxSeen) maxSeen = it.num;
      }
    };
    checkOrder(figCiteOrder, "Fig.");
    checkOrder(tblCiteOrder, "Table");
    for (const [num, cpIdx] of figCapParas.entries()) {
      if (!seenFigCite.has(num)) {
        addIssue({
          category: "meta",
          severity: "CRITICAL",
          stage: "galley",
          action: "comment",
          paraIdx: cpIdx,
          found: `孤立图题：Figure ${num} 正文未引用`,
          suggest: `在正文中补充 (Fig. ${num}) 引用`,
          before: "",
          after: "",
          message: `孤立图表（awesome-paper-proofreading Category E）：检测到 Figure ${num} 图题，但正文中从未引用该图。`
        });
      }
    }
    for (const [num, cpIdx] of tblCapParas.entries()) {
      if (!seenTblCite.has(num)) {
        addIssue({
          category: "meta",
          severity: "CRITICAL",
          stage: "galley",
          action: "comment",
          paraIdx: cpIdx,
          found: `孤立表题：Table ${num} 正文未引用`,
          suggest: `在正文中补充 (Table ${num}) 引用`,
          before: "",
          after: "",
          message: `孤立图表（awesome-paper-proofreading Category E）：检测到 Table ${num} 表题，但正文中从未引用该表。`
        });
      }
    }
  }

  // 清样全面审校扫描器（阶段 1）：标题句点与连续编号、重复词、标点空格、英美拼写、引文与参考文献交叉核对、占位符残留
  function scanGalleyProofread(paragraphs, edition, rules, refEntries, hasEndnotes, addIssue) {
    const CN_NUM_MAP = { 一: 1, 二: 2, 三: 3, 四: 4, 五: 5, 六: 6, 七: 7, 八: 8, 九: 9, 十: 10 };
    const CN_DIGITS = ["", "一", "二", "三", "四", "五", "六", "七", "八", "九"];
    const toCnNum = (n) => {
      if (!n || n < 1 || n > 99) return null;
      if (n < 10) return CN_DIGITS[n];
      if (n === 10) return "十";
      if (n < 20) return "十" + CN_DIGITS[n - 10];
      return CN_DIGITS[Math.floor(n / 10)] + "十" + CN_DIGITS[n % 10];
    };
    const parseCnNum = (str) => {
      if (!str) return null;
      if (CN_NUM_MAP[str]) return CN_NUM_MAP[str];
      if (str.startsWith("十")) return 10 + (CN_NUM_MAP[str.slice(1)] || 0);
      if (str.includes("十")) {
        const [a, b] = str.split("十");
        return (CN_NUM_MAP[a] || 1) * 10 + (CN_NUM_MAP[b] || 0);
      }
      return null;
    };

    const getSuperscriptMask = (items, len) => {
      const mask = new Array(len).fill(false);
      for (const seg of items) {
        if (seg.kind !== "edit" || !seg.rPr) continue;
        const va = seg.rPr.getElementsByTagNameNS(W_NS, "vertAlign")[0];
        const val = va && (va.getAttributeNS(W_NS, "val") || va.getAttribute("w:val"));
        if (val === "superscript") {
          for (let i = seg.start; i < seg.end && i < len; i++) mask[i] = true;
        }
      }
      return mask;
    };

    const buildQuoteMask = (text) => {
      const mask = new Array(text.length).fill(false);
      const qRe = /"[^"\n]{1,400}"|“[^”\n]{1,400}”/g;
      let qm;
      while ((qm = qRe.exec(text)) !== null) {
        for (let i = qm.index; i < qm.index + qm[0].length; i++) mask[i] = true;
      }
      return mask;
    };

    const expandCiteNumbers = (str, outSet) => {
      const parts = str.split(/[,，]/);
      for (const part of parts) {
        const p = part.trim();
        if (!p) continue;
        const rm = p.match(/^(\d+)\s*[-–—]\s*(\d+)$/);
        if (rm) {
          const a = parseInt(rm[1], 10);
          const b = parseInt(rm[2], 10);
          if (a >= 1 && b >= a && b - a <= 50) {
            for (let k = a; k <= b; k++) outSet.add(k);
          }
        } else if (/^\d+$/.test(p)) {
          const n = parseInt(p, 10);
          if (n >= 1 && n <= 999) outSet.add(n);
        }
      }
    };

    const clsCtx = {
      seenEnTitle: false,
      seenZhTitle: false,
      seenAbstract: false,
      expectAbstractBody: false,
      inBody: false,
      inNotes: false
    };
    const zhCtx = {
      seenZhTitle: false,
      seenZhAbstract: false,
      seenEnAbstract: false,
      inBody: false,
      inBackDecl: false,
      inRefs: false
    };

    let inRefs = false;
    let lastH1 = 0;
    let lastH2 = 0;
    let lastH3 = 0;
    const citedRefNums = new Set();
    const ukMap = rules.EN_UK_TO_US_MAP || {};
    const EN_DUP_RE =
      /\b(the|in|of|to|and|a|an|is|was|are|were|for|with|by|on|at|from|that|this|as|or|be|has|have|had|can|may|will|should)\s+\1\b/gi;
    const ZH_DUP_RE = /(在在|的的|了了|是是|和和|与与|对对|中中|把把|被被|将将)/g;
    const PLACEHOLDER_RE =
      /\[insert\s+[^\]]+\]|\b(?:TBD|TODO)\b|\b0000-00\b|\bXXXX+\b|请作者提供|编辑提供（留空）|\[0000-0000-0000-0000\]/gi;
    const EN_SKIP_TYPES = new Set(["en_author", "en_affil", "en_author_meta", "zh_subtitle"]);

    paragraphs.forEach((pEl, pIdx) => {
      const { items, rawText } = collectEditableRuns(pEl);
      if (!rawText || !rawText.trim()) return;
      const trimmed = rawText.trim();
      const inTable = isInsideTableCell(pEl);

      if (!inTable && /^(?:参考文献|References?)\s*[：:.。]?$/i.test(trimmed)) {
        inRefs = true;
      }

      // 占位符/模板残留检查（含标题/作者/正文/参考文献）
      PLACEHOLDER_RE.lastIndex = 0;
      let phm;
      while ((phm = PLACEHOLDER_RE.exec(rawText)) !== null) {
        const sn = snippetAround(rawText, phm.index, phm.index + phm[0].length);
        addIssue({
          category: "meta",
          stage: "galley",
          action: "comment",
          paraIdx: pIdx,
          found: phm[0],
          suggest: "替换为真实信息并删除占位符",
          before: sn.before,
          after: sn.after,
          message: `清样占位符残留检查：检测到未填写占位符 “${phm[0]}”，请在定稿前据实补齐。`
        });
      }

      if (inRefs) return;

      const protMask = rules.buildProtectedMask(rawText);
      const supMask = getSuperscriptMask(items, rawText.length);

      if (edition === "en") {
        const pType = inTable ? "body" : classifyEnParagraph(rawText, clsCtx);
        if (pType === "en_abstract" || pType === "en_keywords") clsCtx.seenAbstract = true;
        if (pType === "h1" || pType === "h2" || pType === "h3") clsCtx.inBody = true;
        if (pType === "en_notes_heading") clsCtx.inNotes = true;
        if (pType === "en_back_heading") clsCtx.inNotes = false;

        // 1. 英文一级标题数字后缺句点（如 1 Introduction -> 1. Introduction）& 标题序号连续性（STR-002）
        if (!inTable && pType === "h1") {
          const missDot = rawText.match(/^(\s*)(\d+)(\s+[A-Z])/);
          if (missDot) {
            const s = missDot[1].length;
            const e = s + missDot[2].length;
            const sn = snippetAround(rawText, s, e + 1);
            addIssue({
              category: "punct",
              stage: "galley",
              action: "revise",
              paraIdx: pIdx,
              start: s,
              end: e,
              found: missDot[2],
              suggest: `${missDot[2]}.`,
              before: sn.before,
              after: sn.after,
              message: `清样标题编号规范：英文一级标题数字后须加半角句点（如 ${missDot[2]}. Introduction）。`
            });
          }
          const h1m = trimmed.match(/^(\d+)\.?\s+/);
          if (h1m) {
            const n = parseInt(h1m[1], 10);
            if (lastH1 > 0 && n !== lastH1 + 1) {
              addIssue({
                category: "meta",
                stage: "galley",
                action: "comment",
                paraIdx: pIdx,
                found: trimmed.slice(0, 40),
                suggest: `应为 ${lastH1 + 1}.`,
                before: "",
                after: "",
                message: `清样标题序号检查：一级标题编号不连续（上一章为 ${lastH1}，本章为 ${n}），请核对。`
              });
            }
            lastH1 = n;
            lastH2 = 0;
            lastH3 = 0;
          }
        } else if (!inTable && pType === "h2") {
          const h2m = trimmed.match(/^(\d+)\.(\d+)\s+/);
          if (h2m) {
            const maj = parseInt(h2m[1], 10);
            const min = parseInt(h2m[2], 10);
            if ((lastH1 > 0 && maj !== lastH1) || (lastH2 > 0 && min !== lastH2 + 1)) {
              addIssue({
                category: "meta",
                stage: "galley",
                action: "comment",
                paraIdx: pIdx,
                found: trimmed.slice(0, 40),
                suggest: `核对章节号（预期 ${lastH1 || maj}.${lastH2 + 1}）`,
                before: "",
                after: "",
                message: `清样标题序号检查：二级标题编号异常（当前 ${maj}.${min}，上一级为 ${lastH1}、上一节为 ${lastH2}），请核对。`
              });
            }
            lastH2 = min;
            lastH3 = 0;
          }
        } else if (!inTable && pType === "h3") {
          const h3m = trimmed.match(/^(\d+)\.(\d+)\.(\d+)\s+/);
          if (h3m) {
            const maj = parseInt(h3m[1], 10);
            const min = parseInt(h3m[2], 10);
            const sub = parseInt(h3m[3], 10);
            if ((lastH1 > 0 && maj !== lastH1) || (lastH2 > 0 && min !== lastH2) || (lastH3 > 0 && sub !== lastH3 + 1)) {
              addIssue({
                category: "meta",
                stage: "galley",
                action: "comment",
                paraIdx: pIdx,
                found: trimmed.slice(0, 40),
                suggest: `核对三级标题编号`,
                before: "",
                after: "",
                message: `清样标题序号检查：三级标题编号不连续（当前 ${maj}.${min}.${sub}），请核对。`
              });
            }
            lastH3 = sub;
          }
        }

        // 收集正文引用序号（仅在进入正文或 Abstract 之后，排除作者角标）
        if (clsCtx.inBody || pType === "body" || pType === "en_note_item") {
          if (!EN_SKIP_TYPES.has(pType)) {
            const brRe = /\[\s*(\d+(?:\s*[,，\-–—]\s*\d+)*)\s*\]/g;
            let brm;
            while ((brm = brRe.exec(rawText)) !== null) {
              if (!protMask[brm.index]) expandCiteNumbers(brm[1], citedRefNums);
            }
            // 连续上标 run（如 "4" + ",5,7" + "–17"）
            let supBuf = "";
            for (const seg of items) {
              const va = seg.kind === "edit" && seg.rPr ? seg.rPr.getElementsByTagNameNS(W_NS, "vertAlign")[0] : null;
              const isSup = va && (va.getAttributeNS(W_NS, "val") || va.getAttribute("w:val")) === "superscript";
              if (isSup) {
                supBuf += seg.text;
              } else {
                const sb = supBuf.trim();
                if (sb && /^\d+(?:\s*[,，\-–—]\s*\d+)*$/.test(sb)) expandCiteNumbers(sb, citedRefNums);
                supBuf = "";
              }
            }
            const sbEnd = supBuf.trim();
            if (sbEnd && /^\d+(?:\s*[,，\-–—]\s*\d+)*$/.test(sbEnd)) expandCiteNumbers(sbEnd, citedRefNums);
          }
        }

        if (EN_SKIP_TYPES.has(pType)) return;

        // 2. 英文重复词（the the / in in 等）
        EN_DUP_RE.lastIndex = 0;
        let dm;
        while ((dm = EN_DUP_RE.exec(rawText)) !== null) {
          if (protMask[dm.index] || supMask[dm.index]) continue;
          const sn = snippetAround(rawText, dm.index, dm.index + dm[0].length);
          const firstWord = rawText.slice(dm.index, dm.index + dm[1].length);
          addIssue({
            category: "term",
            stage: "galley",
            action: "revise",
            paraIdx: pIdx,
            start: dm.index,
            end: dm.index + dm[0].length,
            found: dm[0],
            suggest: firstWord,
            before: sn.before,
            after: sn.after,
            message: `清样文字检查：检测到连续重复单词 “${dm[0]}”，建议删去重复项。`
          });
        }

        // 3. 英文标点与空格卫生（双空格 / 标点前多余空格 / 逗号分号后缺空格）
        if (!inTable) {
          const leadLen = rawText.length - rawText.replace(/^ +/, "").length;
          const dblSpRe = / {2,}/g;
          dblSpRe.lastIndex = leadLen;
          let dsm;
          while ((dsm = dblSpRe.exec(rawText)) !== null) {
            if (protMask[dsm.index] || supMask[dsm.index]) continue;
            const sn = snippetAround(rawText, dsm.index, dsm.index + dsm[0].length);
            addIssue({
              category: "punct",
              stage: "galley",
              action: "revise",
              paraIdx: pIdx,
              start: dsm.index,
              end: dsm.index + dsm[0].length,
              found: dsm[0],
              suggest: " ",
              before: sn.before,
              after: sn.after,
              message: "清样排版空格检查：检测到连续多个半角空格，统一为单个空格。"
            });
          }
        }
        const spBeforePunctRe = /([^\s\n])( +)([,;:.?!])/g;
        let sbm;
        while ((sbm = spBeforePunctRe.exec(rawText)) !== null) {
          const spStart = sbm.index + 1;
          const spEnd = spStart + sbm[2].length;
          const pChar = sbm[3];
          const nextCh = spEnd + 1 < rawText.length ? rawText[spEnd + 1] : "";
          if (protMask[spStart] || supMask[spStart] || supMask[spEnd]) continue;
          if (pChar === "." && (nextCh === "." || /\d/.test(nextCh))) continue;
          const sn = snippetAround(rawText, sbm.index, spEnd + 1);
          addIssue({
            category: "punct",
            stage: "galley",
            action: "revise",
            paraIdx: pIdx,
            start: spStart,
            end: spEnd,
            found: sbm[2],
            suggest: "",
            before: sn.before,
            after: sn.after,
            message: `清样标点间距检查：标点 “${pChar}” 前不应有多余空格。`
          });
        }
        const noSpAfterPunctRe = /([A-Za-z]{2,})([,;])([A-Za-z]{2,})/g;
        let nsm;
        while ((nsm = noSpAfterPunctRe.exec(rawText)) !== null) {
          const pPos = nsm.index + nsm[1].length;
          if (protMask[pPos] || supMask[pPos]) continue;
          const sn = snippetAround(rawText, nsm.index, nsm.index + nsm[0].length);
          addIssue({
            category: "punct",
            stage: "galley",
            action: "revise",
            paraIdx: pIdx,
            start: pPos,
            end: pPos + 1,
            found: nsm[2],
            suggest: `${nsm[2]} `,
            before: sn.before,
            after: sn.after,
            message: `清样标点间距检查：英文标点 “${nsm[2]}” 后缺少 1 个半角空格。`
          });
        }

        // 4. 英式 → 美式英语拼写统一（跳过直接引语与机构专名）
        if (Object.keys(ukMap).length > 0) {
          const quoteMask = buildQuoteMask(rawText);
          const wordRe = /\b([A-Za-z]{4,})\b/g;
          let wm;
          while ((wm = wordRe.exec(rawText)) !== null) {
            const s = wm.index;
            const e = s + wm[0].length;
            if (protMask[s] || supMask[s] || quoteMask[s]) continue;
            const w = wm[1];
            const low = w.toLowerCase();
            if (!Object.prototype.hasOwnProperty.call(ukMap, low)) continue;
            if ((low === "centre" || low === "centres") && /^[A-Z]/.test(w)) {
              const beforeTxt = rawText.slice(Math.max(0, s - 24), s);
              if (/[A-Z][a-z]+\s+$/.test(beforeTxt)) continue;
            }
            const baseUs = ukMap[low];
            let usWord = baseUs;
            if (w === w.toUpperCase()) usWord = baseUs.toUpperCase();
            else if (w[0] === w[0].toUpperCase()) usWord = baseUs.charAt(0).toUpperCase() + baseUs.slice(1);
            if (usWord === w) continue;
            const sn = snippetAround(rawText, s, e);
            addIssue({
              category: "term",
              stage: "galley",
              action: "revise",
              paraIdx: pIdx,
              start: s,
              end: e,
              found: w,
              suggest: usWord,
              before: sn.before,
              after: sn.after,
              message: `清样美式英语统一（CMC 采用美式拼写）：英式拼写 “${w}” 建议统一为美式 “${usWord}”。`
            });
          }
        }
      } else {
        // 中文版清样检查：标题序号连续性（STR-002）、重复词、引文交叉核对
        const role = inTable ? "body" : classifyZhParagraph(rawText, zhCtx, pEl, null);
        if (role === "zh_abstract") zhCtx.seenZhAbstract = true;
        if (role === "en_abstract" || role === "en_keywords") zhCtx.seenEnAbstract = true;
        if (role === "h1") {
          zhCtx.inBody = true;
          const hm = rawText.match(/^(\s*)([一二三四五六七八九十]+)(?=、)/);
          if (hm) {
            const n = parseCnNum(hm[2]);
            if (n && lastH1 > 0 && n !== lastH1 + 1) {
              const expected = lastH1 + 1;
              const expectedCn = toCnNum(expected);
              const s = hm[1].length;
              const e = s + hm[2].length;
              const sn = snippetAround(rawText, s, e);
              if (expectedCn) {
                addIssue({
                  category: "meta",
                  stage: "galley",
                  severity: "MAJOR",
                  action: "revise",
                  paraIdx: pIdx,
                  start: s,
                  end: e,
                  found: hm[2],
                  suggest: expectedCn,
                  before: sn.before,
                  after: sn.after,
                  message: `清样标题序号检查：中文一级标题编号不连续（上一章为第 ${lastH1} 节），已自动修订为“${expectedCn}、”。`
                });
                lastH1 = expected;
                lastH2 = 0;
              } else {
                addIssue({
                  category: "meta",
                  stage: "galley",
                  action: "comment",
                  paraIdx: pIdx,
                  found: trimmed.slice(0, 32),
                  suggest: `核对一级标题序号（上一章为 ${lastH1}）`,
                  before: "",
                  after: "",
                  message: `清样标题序号检查：中文一级标题编号不连续（上一章为第 ${lastH1} 节，当前为“${hm[2]}、”），请核对。`
                });
                lastH1 = n;
                lastH2 = 0;
              }
            } else if (n) {
              lastH1 = n;
              lastH2 = 0;
            }
          }
        } else if (role === "h2") {
          const hm = rawText.match(/^(\s*（)([一二三四五六七八九十]+)(?=）)/);
          if (hm) {
            const n = parseCnNum(hm[2]);
            if (n && lastH2 > 0 && n !== lastH2 + 1) {
              const expected = lastH2 + 1;
              const expectedCn = toCnNum(expected);
              const s = hm[1].length;
              const e = s + hm[2].length;
              const sn = snippetAround(rawText, s, e);
              if (expectedCn) {
                addIssue({
                  category: "meta",
                  stage: "galley",
                  severity: "MAJOR",
                  action: "revise",
                  paraIdx: pIdx,
                  start: s,
                  end: e,
                  found: hm[2],
                  suggest: expectedCn,
                  before: sn.before,
                  after: sn.after,
                  message: `清样标题序号检查：中文二级标题编号不连续（上一节为 ${lastH2}），已自动修订为“（${expectedCn}）”。`
                });
                lastH2 = expected;
              } else {
                addIssue({
                  category: "meta",
                  stage: "galley",
                  action: "comment",
                  paraIdx: pIdx,
                  found: trimmed.slice(0, 32),
                  suggest: `核对二级标题序号（上一节为 ${lastH2}）`,
                  before: "",
                  after: "",
                  message: `清样标题序号检查：中文二级标题编号不连续（上一节为 ${lastH2}，当前为“（${hm[2]}）”），请核对。`
                });
                lastH2 = n;
              }
            } else if (n) {
              lastH2 = n;
            }
          }
        }

        if (zhCtx.inBody || role === "body") {
          const brRe = /\[\s*(\d+(?:\s*[,，\-–—]\s*\d+)*)\s*\]/g;
          let brm;
          while ((brm = brRe.exec(rawText)) !== null) {
            if (!protMask[brm.index]) expandCiteNumbers(brm[1], citedRefNums);
          }
        }

        ZH_DUP_RE.lastIndex = 0;
        let zdm;
        while ((zdm = ZH_DUP_RE.exec(rawText)) !== null) {
          if (protMask[zdm.index]) continue;
          const sn = snippetAround(rawText, zdm.index, zdm.index + zdm[0].length);
          addIssue({
            category: "term",
            stage: "galley",
            action: "comment",
            paraIdx: pIdx,
            found: zdm[0],
            suggest: zdm[0][0],
            before: sn.before,
            after: sn.after,
            message: `清样文字检查：检测到疑似重复用字 “${zdm[0]}”，请人工确认是否需删去其一。`
          });
        }
      }
    });

    // 引文编号与参考文献总数交叉核对（CITE-001，跳过自动同步编号的 Word 尾注）
    if (refEntries.length > 0 && !hasEndnotes && citedRefNums.size > 0) {
      const outOfRange = [...citedRefNums].filter((n) => n > refEntries.length || n < 1).sort((a, b) => a - b);
      if (outOfRange.length) {
        addIssue({
          category: "ref",
          stage: "galley",
          action: "comment",
          paraIdx: 0,
          found: `引文越界：[${outOfRange.slice(0, 12).join(", ")}]`,
          suggest: `文末参考文献共 ${refEntries.length} 条`,
          before: "",
          after: "",
          message: `清样引文核对：正文引用了编号 [${outOfRange.join(", ")}]，但文末参考文献仅检测到 ${refEntries.length} 条，请核对编号对应关系。`
        });
      }
      const uncited = [];
      for (let i = 1; i <= refEntries.length; i++) {
        if (!citedRefNums.has(i)) uncited.push(i);
      }
      if (uncited.length) {
        const sample = uncited.slice(0, 15).join(", ") + (uncited.length > 15 ? " …" : "");
        addIssue({
          category: "ref",
          stage: "galley",
          action: "comment",
          paraIdx: refEntries[0].paraIdx || 0,
          found: `未见正文引用的文献 ${uncited.length} 条：[${sample}]`,
          suggest: "核查正文是否漏标或删除冗余文献",
          before: "",
          after: "",
          message: `清样引文核对：文末参考文献共 ${refEntries.length} 条，其中 [${sample}] 未在正文（含上标与方括号引用）中匹配到引用，请人工核对。`
        });
      }
    }
  }

  function scanReferencesEnglish(entries, lastBodyParaIdx, addIssue) {
    if (!entries.length) return;
    const EN_ACRONYM_SKIP = /^(?:DOI|URL|ISBN|ISSN|WHO|UNESCO|GB|ISO|TCM|FDA|NIH|CDC)$/;
    entries.forEach((ref, idx) => {
      const text = ref.text;
      const raw = typeof ref.rawText === "string" ? ref.rawText : ref.text;
      const isEndnote = ref.source === "endnote";
      const locLabel = isEndnote ? `Endnote [${idx + 1}]` : `Reference [${idx + 1}]`;
      const targetPara = isEndnote ? lastBodyParaIdx : ref.paraIdx;
      const revTarget = isEndnote
        ? {
            target: "endnote",
            endnoteId: ref.endnoteId || ref.id,
            endnoteParaIdx: ref.endnoteParaIdx || 0,
            locLabel
          }
        : {
            target: "body",
            locLabel: `Reference [${idx + 1}] · Para ${ref.paraIdx + 1}`
          };

      const pushRev = (start, end, found, suggest, message) => {
        if (start < 0 || end <= start || end > raw.length || raw.slice(start, end) !== found) {
          return false;
        }
        const sn = snippetAround(raw, start, end);
        addIssue(
          Object.assign(
            {
              category: "ref",
              action: "revise",
              paraIdx: targetPara,
              start,
              end,
              found,
              suggest,
              before: sn.before,
              after: sn.after,
              message
            },
            revTarget
          )
        );
        return true;
      };

      // 1. 首作者姓氏全大写（如 STUEHMER CM -> Stuehmer CM）
      const leadRawMatch = raw.match(/^(\s*(?:\[\d*\]\s*)?)([A-Z]{3,})(\s+[A-Z]{1,3}\b)/);
      if (leadRawMatch && !EN_ACRONYM_SKIP.test(leadRawMatch[2])) {
        const surname = leadRawMatch[2];
        const norm = surname.charAt(0) + surname.slice(1).toLowerCase();
        const sPos = leadRawMatch[1].length;
        pushRev(
          sPos,
          sPos + surname.length,
          surname,
          norm,
          `英文刊参考文献规范：${locLabel} 作者姓氏改为首字母大写（${surname} → ${norm}）。`
        );
      }

      // 2. et al 缺少句点 -> et al.
      const etAlRe = /\bet\s+al\b(?!\.)/gi;
      let eam;
      while ((eam = etAlRe.exec(raw)) !== null) {
        pushRev(
          eam.index,
          eam.index + eam[0].length,
          eam[0],
          "et al.",
          `英文刊参考文献规范：${locLabel} “et al” 后须加句点（et al.）。`
        );
      }

      // 3. 中文参考文献：全角括号 （中文）-> (中文)
      const fwCjkParenRe = /（([^（）]*[\u4e00-\u9fff][^（）]*)）/g;
      let fpm;
      while ((fpm = fwCjkParenRe.exec(raw)) !== null) {
        pushRev(
          fpm.index,
          fpm.index + fpm[0].length,
          fpm[0],
          `(${fpm[1]})`,
          `英文刊非英文参考文献规范：${locLabel} 中文原题应使用半角圆括号。`
        );
      }

      // 4. 含中文字符但未在圆括号内 -> 批注提醒
      if (/[\u4e00-\u9fff]/.test(text)) {
        if (!/[（(][^()（）]*[\u4e00-\u9fff][^()（）]*[)）]/.test(text)) {
          addIssue({
            category: "ref",
            action: "comment",
            paraIdx: targetPara,
            locLabel,
            found: `${locLabel} 中文题名未置于圆括号内`,
            suggest: "English title (中文题名). ... Chinese.",
            before: text.slice(0, 44),
            after: text.length > 44 ? "…" : "",
            message: `英文刊非英文参考文献规范：中文原题须置于圆括号内，格式示例：Ma JX. Studies of Chinese Medical Literature (中医文献学). Shanghai: Shanghai Scientific & Technical Publishers; 1990.p.120-144. Chinese.`
          });
        }
        // 末尾缺少 Chinese. -> 自动修订补齐
        if (!/Chinese\.?\s*$/i.test(text)) {
          const trimEnd = raw.replace(/\s+$/, "");
          if (trimEnd.endsWith(".")) {
            const pPos = trimEnd.length - 1;
            pushRev(
              pPos,
              pPos + 1,
              ".",
              ". Chinese.",
              `英文刊非英文参考文献规范：${locLabel} 含中文文献，末尾自动补注 “Chinese.”。`
            );
          } else if (trimEnd.length > 0) {
            const pPos = trimEnd.length - 1;
            pushRev(
              pPos,
              pPos + 1,
              trimEnd[pPos],
              `${trimEnd[pPos]}. Chinese.`,
              `英文刊非英文参考文献规范：${locLabel} 含中文文献，末尾自动补注 “. Chinese.”。`
            );
          }
        }
      } else if (/\bChinese\.?\s*$/i.test(text)) {
        addIssue({
          category: "ref",
          stage: "galley",
          action: "comment",
          paraIdx: targetPara,
          locLabel,
          found: `${locLabel} 标注 Chinese. 但缺 (中文原题)`,
          suggest: "English title (中文原题). ... Chinese.",
          before: text.slice(0, 44),
          after: text.length > 44 ? "…" : "",
          message: `英文刊非英文参考文献规范：${locLabel} 末尾标注了 “Chinese.”，但缺少括号内中文原题（规范格式：English title (中文原题). ... Chinese.），请补充。`
        });
      }

      // 5. 句点前多余空格（如 (新针灸学) .）
      const spaceDotRe = /([)A-Za-z0-9])( +)(\.)/g;
      let sdm;
      while ((sdm = spaceDotRe.exec(raw)) !== null) {
        const spStart = sdm.index + 1;
        pushRev(
          spStart,
          spStart + sdm[2].length,
          sdm[2],
          "",
          `英文刊参考文献规范：${locLabel} 句点前有多余空格。`
        );
      }

      // 6. p. 后紧接字母缺空格（如 p.plate -> p. plate）
      const pDotNoSpaceRe = /\bp\.([A-Za-z])/g;
      let pdm;
      while ((pdm = pDotNoSpaceRe.exec(raw)) !== null) {
        pushRev(
          pdm.index,
          pdm.index + pdm[0].length,
          pdm[0],
          `p. ${pdm[1]}`,
          `英文刊参考文献规范：${locLabel} “p.” 后应加空格（如 p. 583-594）。`
        );
      }

      // 7. pp. -> p.
      const ppRe = /\bpp\.\s*/g;
      let ppm;
      while ((ppm = ppRe.exec(raw)) !== null) {
        pushRev(
          ppm.index,
          ppm.index + ppm[0].length,
          ppm[0],
          "p. ",
          `英文刊参考文献规范：${locLabel} 页码前缀统一使用 “p.” 而非 “pp.”。`
        );
      }

      // 8. 期刊年份后逗号误用：2009, 37(5):258-262 -> 2009;37(5):258-262
      const yrCommaRe = /\b((?:18|19|20)\d{2})(\s*,\s*)(\d+\s*(?:\([^)]+\))?\s*:\s*\d)/g;
      let ycm;
      while ((ycm = yrCommaRe.exec(raw)) !== null) {
        const cStart = ycm.index + ycm[1].length;
        pushRev(
          cStart,
          cStart + ycm[2].length,
          ycm[2],
          ";",
          `英文刊期刊文献规范：${locLabel} 年份与卷号之间应使用分号（Year;Vol(Issue):Pages.）。`
        );
      }

      // 9. 章节文献 In: 缺 ed./eds.
      if (/\bIn:\s+/.test(text) && !/\beds?\.\b/i.test(text) && !/\beds?\./i.test(text)) {
        addIssue({
          category: "ref",
          action: "comment",
          paraIdx: targetPara,
          locLabel,
          found: `${locLabel} In: 章节文献缺 ed./eds.`,
          suggest: "In: Editor, ed./eds. Book Title...",
          before: text.slice(0, 44),
          after: text.length > 44 ? "…" : "",
          message: `英文刊图书章节模板：${locLabel} 含 “In:”，请确认编者后已注明 “ed.” 或 “eds.”。`
        });
      }

      // 10. 电子文献含 http 但缺 Available from: 或 [Accessed on ...]
      if (/https?:\/\//i.test(text)) {
        if (!/Available\s+from\s*:/i.test(text)) {
          addIssue({
            category: "ref",
            action: "comment",
            paraIdx: targetPara,
            locLabel,
            found: `${locLabel} 缺 Available from:`,
            suggest: "Available from: URL.",
            before: text.slice(0, 44),
            after: text.length > 44 ? "…" : "",
            message: `英文刊电子文献模板：${locLabel} 含网址，须在网址前注明 “Available from:”。`
          });
        }
        if (!/\[Accessed\s+on\s+/i.test(text)) {
          addIssue({
            category: "ref",
            action: "comment",
            paraIdx: targetPara,
            locLabel,
            found: `${locLabel} 缺访问日期`,
            suggest: "[Accessed on Month Day Year].",
            before: text.slice(0, 44),
            after: text.length > 44 ? "…" : "",
            message: `英文刊电子文献模板：${locLabel} 含网址，请补充 “[Accessed on Month Day Year].”。`
          });
        }
      }

      // 11. 英文条目末尾缺少句点（排除 URL 结尾与中文文献已处理情况）
      const rawTrim = raw.replace(/\s+$/, "");
      if (
        rawTrim.length > 10 &&
        !/[\u4e00-\u9fff]/.test(text) &&
        !/[.!?]$/.test(rawTrim) &&
        !/https?:\/\/\S+$/.test(rawTrim) &&
        !/\]$/.test(rawTrim)
      ) {
        const endPos = rawTrim.length - 1;
        pushRev(
          endPos,
          endPos + 1,
          rawTrim[endPos],
          `${rawTrim[endPos]}.`,
          `英文刊参考文献规范：${locLabel} 末尾缺少句点。`
        );
      }
    });
  }

  function scanReferencesGBT2025(entries, lastBodyParaIdx, addIssue) {
    if (!entries.length) return;
    const ACRONYM_SKIP = /^(?:DOI|URL|ISBN|ISSN|WHO|UNESCO|GB|ISO|TCM|FDA|NIH|CDC)$/;

    entries.forEach((ref, idx) => {
      const text = ref.text;
      const raw = typeof ref.rawText === "string" ? ref.rawText : ref.text;
      const isEndnote = ref.source === "endnote";
      const locLabel = isEndnote ? `尾注 [${idx + 1}]` : `参考文献 [${idx + 1}]`;
      const targetPara = isEndnote ? lastBodyParaIdx : ref.paraIdx;
      const revTarget = isEndnote
        ? {
            target: "endnote",
            endnoteId: ref.endnoteId || ref.id,
            endnoteParaIdx: ref.endnoteParaIdx || 0,
            locLabel
          }
        : {
            target: "body",
            locLabel: `参考文献 [${idx + 1}] · 第 ${ref.paraIdx + 1} 段`
          };

      const pushRev = (start, end, found, suggest, message) => {
        if (start < 0 || end <= start || end > raw.length || raw.slice(start, end) !== found) {
          return false;
        }
        const sn = snippetAround(raw, start, end);
        addIssue(
          Object.assign(
            {
              category: "ref",
              action: "revise",
              paraIdx: targetPara,
              start,
              end,
              found,
              suggest,
              before: sn.before,
              after: sn.after,
              message
            },
            revTarget
          )
        );
        return true;
      };

      // 1. 空方括号 []（Word 尾注编号置于方括号外）——需人工确认
      if (/\[\s*\]/.test(text)) {
        addIssue({
          category: "ref",
          action: "comment",
          paraIdx: targetPara,
          locLabel,
          found: `${locLabel} 含空方括号 []`,
          suggest: "核查尾注编号",
          before: text.slice(0, 36),
          after: text.length > 36 ? "…" : "",
          message: `GB/T 7714-2025：${locLabel} 检测到空方括号 “[]”（常见于尾注数字在方括号外），请核对编号格式。`
        });
      }

      // 2. 缺少或非法文献类型标识——需作者判断类型
      if (!GBT_TYPE_RE.test(text)) {
        addIssue({
          category: "ref",
          action: "comment",
          paraIdx: targetPara,
          locLabel,
          found: `${locLabel} 缺少文献类型标识`,
          suggest: "补充 [J]/[M]/[D]/[EB/OL]/[PP]/[DS] 等",
          before: text.slice(0, 42),
          after: text.length > 42 ? "…" : "",
          message: `GB/T 7714-2025：${locLabel} 未检测到标准文献类型标识（期刊 [J]、专著 [M]、学位论文 [D]、预印本 [PP]、数据集 [DS]、电子资源 [EB/OL] 等）。`
        });
      }

      // 3. 2025 新国标（自动修订）：外文作者姓氏改为“首字母大写、其余小写”，不再全大写
      const leadRawMatch = raw.match(/^(\s*(?:\[\d*\]\s*)?)([A-Z]{3,})(\s+[A-Z]{1,3}\b)/);
      if (leadRawMatch && !ACRONYM_SKIP.test(leadRawMatch[2])) {
        const start = leadRawMatch[1].length;
        const found = leadRawMatch[2];
        const fixedLn = found[0] + found.slice(1).toLowerCase();
        pushRev(
          start,
          start + found.length,
          found,
          fixedLn,
          `GB/T 7714-2025 新规：${locLabel} 外文作者姓氏由全大写 “${found}” 改为首字母大写 “${fixedLn}”。`
        );
      }

      // 4. 期刊 [J] 著录完整性（年、卷/期、页码）——兼容 年,卷(期) 与 年(期)
      if (/\[J(?:\/OL)?\]/.test(text)) {
        const hasYear = /\b(18|19|20)\d{2}\b/.test(text);
        const hasVolIssue = /\b(18|19|20)\d{2}\s*(?:[，,]\s*\d*\s*)?[（(]\s*[\d\-–—]+\s*[）)]/.test(text);
        const hasPages = /[：:]\s*\d+(?:\s*[-–—]\s*\d+)?/.test(text);
        if (!hasYear || !hasVolIssue || !hasPages) {
          const missing = [];
          if (!hasYear) missing.push("年份");
          if (!hasVolIssue) missing.push("卷(期)");
          if (!hasPages) missing.push("起止页码");
          addIssue({
            category: "ref",
            action: "comment",
            paraIdx: targetPara,
            locLabel,
            found: `${locLabel} 缺 ${missing.join("、")}`,
            suggest: "年,卷(期):起止页码.",
            before: text.slice(0, 44),
            after: text.length > 44 ? "…" : "",
            message: `GB/T 7714-2025：${locLabel} 期刊条目缺少或格式不规范：${missing.join("、")}（参考格式：年,卷(期):起止页码.）。`
          });
        }
      }

      // 5. 专著 [M] 著录完整性（出版地:出版者,出版年）——跳过古籍版本
      const isAncientEdition = /(?:刻本|铅印本|石印本|刊本|影印本|抄本|木刻本|活字本)/.test(text);
      if (/\[M(?:\/OL)?\]/.test(text) && !isAncientEdition) {
        const hasPub = /[：:]\s*[^,.;:，。；：]+[，,]\s*(?:18|19|20)\d{2}/.test(text);
        if (!hasPub) {
          addIssue({
            category: "ref",
            action: "comment",
            paraIdx: targetPara,
            locLabel,
            found: `${locLabel} 专著出版项不完整`,
            suggest: "出版地:出版者,出版年.",
            before: text.slice(0, 44),
            after: text.length > 44 ? "…" : "",
            message: `GB/T 7714-2025：${locLabel} 专著出版项疑似不完整，请核查“出版地:出版者,出版年.”。`
          });
        }
      }

      // 6. 在线资源 [/OL] 须含 DOI 或稳定 URL / PID
      if (/\/OL\]/.test(text) && !/(https?:\/\/|doi\s*:|10\.\d{4,9}\/)/i.test(text)) {
        addIssue({
          category: "ref",
          action: "comment",
          paraIdx: targetPara,
          locLabel,
          found: `${locLabel} 缺少 DOI / URL`,
          suggest: "补充 DOI 或访问路径",
          before: text.slice(0, 44),
          after: text.length > 44 ? "…" : "",
          message: `GB/T 7714-2025：${locLabel} 为在线文献（/OL），须提供 DOI（永久标识符 PID）或稳定获取路径。`
        });
      }

      // 7. 确定性自动修订：著者段内中文顿号“、” -> “, ”（同时识别 . 与 。 / ： / 《 / [ 为著者段边界，绝不误改题名内顿号）
      const leadM = raw.match(/^\s*(?:\[\d*\]\s*)?/);
      const leadEnd = leadM ? leadM[0].length : 0;
      const stopM = raw.slice(leadEnd).match(/[.。：:《\[]/);
      const authorBound = stopM ? leadEnd + stopM.index : Math.min(raw.length, leadEnd + 30);
      const authorSeg = raw.slice(leadEnd, authorBound);
      const dunhaoRe = /([\u4e00-\u9fff])(、)([\u4e00-\u9fff])/g;
      let dm;
      while ((dm = dunhaoRe.exec(authorSeg)) !== null) {
        const pos = leadEnd + dm.index + 1;
        pushRev(
          pos,
          pos + 1,
          "、",
          ", ",
          `GB/T 7714-2025：${locLabel} 多个责任者之间应使用半角逗号“, ”分隔，而非顿号“、”。`
        );
      }

      // 8. 确定性自动修订：文献类型标识 ] 后误用全角标点 [，：；。] -> .
      const afterTypeRe = new RegExp(`(${GBT_TYPE_RE.source})([，：；。])`, "g");
      let tm;
      while ((tm = afterTypeRe.exec(raw)) !== null) {
        const pPos = tm.index + tm[1].length;
        pushRev(
          pPos,
          pPos + 1,
          tm[2],
          ".",
          `GB/T 7714-2025：${locLabel} 文献类型标识后应使用半角句点 “.”。`
        );
      }

      // 9. 确定性自动修订：] 后卷/期/页码中的全角标点（紧邻数字） -> 半角
      const typeMarkerMatch = raw.match(GBT_TYPE_RE);
      if (typeMarkerMatch) {
        const afterStart = typeMarkerMatch.index + typeMarkerMatch[0].length;
        const tail = raw.slice(afterStart);
        const fwMap = { "，": ",", "（": "(", "）": ")", "：": ":" };
        const fwPunctRe = /[，（）：]/g;
        let fm;
        while ((fm = fwPunctRe.exec(tail)) !== null) {
          const absPos = afterStart + fm.index;
          const prevCh = absPos > 0 ? raw[absPos - 1] : "";
          const nextCh = absPos + 1 < raw.length ? raw[absPos + 1] : "";
          const ch = fm[0];
          const adjDigit = /\d/.test(prevCh) || /\d/.test(nextCh);
          if (
            (ch === "（" && /\d/.test(nextCh)) ||
            (ch === "）" && /\d/.test(prevCh)) ||
            (ch === "：" && /\d/.test(nextCh)) ||
            (ch === "，" && adjDigit)
          ) {
            pushRev(
              absPos,
              absPos + 1,
              ch,
              fwMap[ch],
              `GB/T 7714-2025：${locLabel} 年/卷/期/页码内标点应为半角 “${fwMap[ch]}”。`
            );
          }
        }
      }

      // 10. 确定性自动修订：末尾句点（全角“。” -> 半角“.”；缺句点且非 URL 结尾则补 “.”）
      // 对跨多个 <w:p> 的尾注（如 endnote 16），使用最后一段的 rawText 与 endnoteParaIdx
      const tailRaw =
        isEndnote && typeof ref.lastRawText === "string" ? ref.lastRawText : raw;
      const tailParaIdx =
        isEndnote && typeof ref.lastEndnoteParaIdx === "number"
          ? ref.lastEndnoteParaIdx
          : ref.endnoteParaIdx || 0;
      const trimmedEnd = tailRaw.replace(/\s+$/, "");
      if (trimmedEnd.length > 0) {
        const lastIdx = trimmedEnd.length - 1;
        const lastCh = trimmedEnd[lastIdx];
        const pushTailRev = (suggest, message) => {
          const sn = snippetAround(tailRaw, lastIdx, lastIdx + 1);
          addIssue(
            Object.assign(
              {
                category: "ref",
                action: "revise",
                paraIdx: targetPara,
                start: lastIdx,
                end: lastIdx + 1,
                found: lastCh,
                suggest,
                before: sn.before,
                after: sn.after,
                message
              },
              isEndnote
                ? {
                    target: "endnote",
                    endnoteId: ref.endnoteId || ref.id,
                    endnoteParaIdx: tailParaIdx,
                    locLabel
                  }
                : {
                    target: "body",
                    locLabel: `参考文献 [${idx + 1}] · 第 ${ref.paraIdx + 1} 段`
                  }
            )
          );
        };
        if (lastCh === "。") {
          pushTailRev(
            ".",
            `GB/T 7714-2025：${locLabel} 末尾句点应使用半角 “.”，而非全角 “。”。`
          );
        } else if (lastCh !== "." && !/https?:\/\/\S+$/.test(trimmedEnd)) {
          pushTailRev(
            `${lastCh}.`,
            `GB/T 7714-2025：${locLabel} 条目末尾应以半角句点 “.” 结束。`
          );
        }
      }
    });
  }

  function scanMetadata(paragraphs, tableCount, edition, rules, addIssue, extraText) {
    const texts = paragraphs.map((p) => getParagraphText(p));
    const docText = texts.join("\n");
    const combinedText = [docText, extraText.footnotes || "", extraText.endnotes || "", extraText.footers || ""].join("\n");
    const totalWords = rules.countChineseWords(docText);
    const hasEndnotes = Boolean((extraText.endnotes || "").trim());
    const hasFootnotes = Boolean((extraText.footnotes || "").trim());

    if (edition === "zh") {
      if (!isAcademicZhDocument(texts, extraText)) {
        return {
          totalWords,
          tableCount,
          paragraphCount: paragraphs.length,
          hasFootnotes,
          hasEndnotes,
          isAcademic: false
        };
      }
      if (totalWords < 8000 || totalWords > 12000) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: 0,
          found: `${totalWords} 字`,
          suggest: "8000–12000 字",
          before: "",
          after: "",
          message: `模板要求正文字数在 8000–12000 字之间，当前正文约 ${totalWords} 字${hasEndnotes ? "（不含尾注参考文献）" : ""}，请核对。`
        });
      }
      // 摘要检查（宽松识别：摘要 / 摘 要 / [摘要] / 【摘要】 / 内容提要 / 提要 / 摘要: / 摘要. / 单独一行摘要）
      const absRe = /^\s*(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?\s*[：:.;,、]?\s*/;
      const absIdx = texts.findIndex((t) => absRe.test(t) && t.trim().length > 0 && t.trim().length <= 1200);
      if (absIdx === -1) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: 0,
          found: "未检测到“摘要”",
          suggest: "补充中文摘要（150–300字）",
          before: "",
          after: "",
          message: "未检测到中文摘要行（格式：摘要：……，宋体 10 pt，150–300字）。"
        });
      } else {
        let body = texts[absIdx].replace(absRe, "").trim();
        // 如果作者把“摘要”单独放一行，则取下一段作为摘要内容计算字数
        if (!body && absIdx + 1 < texts.length) {
          body = texts[absIdx + 1].trim();
        }
        const len = rules.countChineseWords(body);
        if (len > 0 && (len < 150 || len > 300)) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: absIdx,
            found: `约 ${len} 字`,
            suggest: "150–300 字",
            before: body.slice(0, 24),
            after: body.length > 24 ? "…" : "",
            message: `中文摘要字数建议 150–300 字，当前约 ${len} 字。`
          });
        }
      }
      // 关键词检查（宽松识别：关键词 / 关 键 词 / [关键词] / 【关键词】 / 关键词: / 单独一行）
      const kwRe = /^\s*(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?\s*[：:.;,、]?\s*/;
      const kwIdx = texts.findIndex((t) => kwRe.test(t) && t.trim().length > 0 && t.trim().length <= 200);
      if (kwIdx === -1) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: 0,
          found: "未检测到“关键词”",
          suggest: "补充 3–6 个关键词",
          before: "",
          after: "",
          message: "未检测到中文关键词（3–6 个，全角分号分隔，宋体 10 pt）。"
        });
      } else {
        let kwBody = texts[kwIdx].replace(kwRe, "").trim();
        if (!kwBody && kwIdx + 1 < texts.length) {
          kwBody = texts[kwIdx + 1].trim();
        }
        const kws = kwBody
          .split(/[；;，,、\s]+/)
          .map((s) => s.trim())
          .filter(Boolean);
        if (kws.length > 0 && (kws.length < 3 || kws.length > 6)) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: kwIdx,
            found: `${kws.length} 个`,
            suggest: "3–6 个",
            before: kwBody.slice(0, 32),
            after: "",
            message: `模板要求中文关键词 3–6 个，当前识别到 ${kws.length} 个。`
          });
        }
      }
      // 结语标题提示（含自动编号）
      const concIdx = texts.findIndex((t) =>
        /^\s*(?:[一二三四五六七八九十]+、\s*)?(结语|结论|结束语)\s*$/.test(t)
      );
      if (concIdx !== -1) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: concIdx,
          found: texts[concIdx].trim(),
          suggest: "删除标题，上空一行",
          before: "",
          after: "",
          message: "《中医药文化》中文投稿模板规定：结语“不用拟标题，上空一行”，请确认是否移除该标题。"
        });
      }
      // 必备项检查（同步扫描脚注 footnotes.xml 与尾注 endnotes.xml！）
      const lastTopIdx = extraText.lastBodyParaIdx !== undefined ? extraText.lastBodyParaIdx : Math.max(0, texts.length - 1);
      const willConvertCnt = Number(extraText.willConvertFootnotesCount || 0);
      const checks = [
        [/ORCID/i, "ORCID", "未检测到第一作者及通信作者的 ORCID 码：导出 Word 时已自动在首页星号（*）脚注补入标准格式，请作者据实填写。", true],
        [/中图分类号/, "中图分类号", "未检测到“中图分类号”：导出 Word 时已自动在关键词后补入标准元数据行，请作者补充中图分类号（DOI/文章编号由编辑提供）。", true],
        [/(?:(?:\[|【)\s*Abstract\s*(?:\]|】)|(?:^|\n)\s*(?:Abstract|英文摘要)\s*[：:.]?\s*\S|(?:^|\n)\s*(?:Abstract|英文摘要)\s*$)/im, "英文摘要", "中文摘要/元数据后缺少英文题目与英文摘要块（英文题目 / 作者 / 单位 / 【Abstract】 / 【Keywords】）：导出 Word 时已自动在中文元数据后补入标准格式，请作者据实补全。", true],
        [/作者贡献/, "作者贡献度声明", "文末缺少“作者贡献度声明”：导出 Word 时已自动补入标准格式（黑体 12 pt / 宋体 10.5 pt），请作者逐位填写。", true],
        [/生成式人工智能|GenAI/i, "生成式人工智能使用说明", "文末缺少“生成式人工智能使用说明”：导出 Word 时已自动补入二选一标准格式（黑体 12 pt / 宋体 10.5 pt、首行缩进 2 字符），请作者勾选填写。", true]
      ];
      if (!willConvertCnt) {
        checks.push([/参考文献/, "参考文献", "未检测到“参考文献”标题；注意本刊要求全文参考文献为尾注并遵循 GB/T 7714-2025。", false]);
      } else {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: lastTopIdx,
          found: `仅脚注无参考文献（${willConvertCnt} 条）`,
          suggest: "自动转为文末尾注并从 [1] 重新编码",
          before: "",
          after: "",
          message: `检测到论文仅用脚注著录引文且无文末“参考文献”：导出 Word 时已自动将 ${willConvertCnt} 条正文脚注转为文末尾注“参考文献”，并按正文出现顺序从 [1] 重新编码（首页基金/作者脚注以 * 号保留在首页）。`
        });
      }
      for (const [re, label, msg, willAuto] of checks) {
        if (!re.test(combinedText)) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: lastTopIdx,
            autoInsertLabel: willAuto ? label : null,
            found: `缺少 ${label}`,
            suggest: willAuto ? "已自动补入标准格式，请作者填空补全" : "请作者补全",
            before: "",
            after: "",
            message: msg
          });
        }
      }
      // 仅当尾注展开 <w:endnoteRef/> 后仍出现空方括号 [] 时才提示
      if (hasEndnotes && /\[\s*\]/.test(extraText.endnotes)) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: lastTopIdx,
          found: "尾注含空方括号 []",
          suggest: "核查尾注编号与 GB/T 7714-2025",
          before: "",
          after: "",
          message: "检测到 Word 尾注（word/endnotes.xml）中含有空方括号 “[]”（常见于尾注数字置于方括号外），请核对参考文献编号及 GB/T 7714-2025 著录格式。"
        });
      }
    } else {
      // 英文版体检（同步扫描脚注与尾注）
      const lastTopIdx = extraText.lastBodyParaIdx !== undefined ? extraText.lastBodyParaIdx : Math.max(0, texts.length - 1);
      // 检查标题与 Abstract 之间是否缺少作者署名行
      const preAbsIdx = texts.findIndex((t) => /^(?:\[|【)?\s*Abstract\b/i.test(t.trim()));
      const enTitleIdxPre = texts.findIndex((t) => /[A-Za-z]{3,}/.test(t.trim()) && t.trim().length > 0 && t.trim().length <= 320);
      if (preAbsIdx !== -1 && enTitleIdxPre !== -1 && preAbsIdx > enTitleIdxPre) {
        const between = texts
          .slice(enTitleIdxPre + 1, preAbsIdx)
          .map((t) => t.trim())
          .filter(Boolean);
        const hasAuthorLike = between.some(
          (line) =>
            /^[A-Z]{2,}\s+[A-Z]/.test(line) ||
            /[✉*†‡]|@/.test(line) ||
            /[\u4e00-\u9fff]/.test(line) ||
            /(?:Department|University|Institute|Hospital|College)/i.test(line)
        );
        if (!hasAuthorLike) {
          addIssue({
            category: "meta",
            stage: "galley",
            action: "comment",
            paraIdx: enTitleIdxPre,
            found: "未检测到作者署名行",
            suggest: "补充作者署名与单位（SURNAME Given (中文)1,✉）",
            before: "",
            after: "",
            message: "清样元数据核查：标题与 Abstract 之间未检测到作者署名及单位信息，请补充完整作者行与首页脚注信息。"
          });
        }
      }
      const checks = [
        [/\bAbstract\b/i, "Abstract", "未检测到 Abstract 标题。", false],
        [/\bKeywords?\b/i, "Keywords", "未检测到 Keywords 标题（请选用利于检索与传播的关键词）。", false],
        [/ORCID/i, "ORCID", "缺少第一作者与通信作者 ORCID：导出 Word 时已自动在首页 Abstract 前内嵌补入标准格式（Times New Roman 12 pt 黑字），请作者据实填写。", true],
        [/\bFunding\b/i, "Funding", "文末缺少 Funding 声明：导出 Word 时已自动补入标准格式（Times New Roman 12 pt 黑字、1.5 倍行距），请作者据实补全。", true],
        [/Ethical\s+approval/i, "Ethical approval", "文末缺少 Ethical approval：导出 Word 时已自动补入标准声明格式，请作者核对。", true],
        [/Author\s+Contributions?/i, "Author Contributions", "文末缺少 Author contributions：导出 Word 时已自动补入标准格式，请作者据实填写。", true],
        [/Declaration\s+of\s+generative\s+AI/i, "Declaration of generative AI", "文末缺少 Declaration of generative AI：导出 Word 时已自动补入标准格式，请作者据实填写。", true],
        [/Conflicts?\s+of\s+interest/i, "Conflicts of interest", "文末缺少 Conflicts of interest：导出 Word 时已自动补入标准声明格式，请作者核对。", true],
        [/\bReferences?\b/i, "Reference", "未检测到 Reference 章节；非英文/中文文献须附英译标题 + 括号中文原题 + 末尾 Chinese.。", false]
      ];
      for (const [re, label, msg, willAuto] of checks) {
        if (!re.test(combinedText)) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: lastTopIdx,
            autoInsertLabel: willAuto ? label : null,
            found: `缺少 ${label}`,
            suggest: willAuto ? "已自动补入标准格式，请作者填空补全" : "请作者补全",
            before: "",
            after: "",
            message: msg
          });
        }
      }
      // 英文版尾注中含中文字符的文献，提示末尾注明 Chinese.
      if (hasEndnotes && /[\u4e00-\u9fff]/.test(extraText.endnotes) && !/Chinese\./i.test(extraText.endnotes)) {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: lastTopIdx,
          found: "尾注含中文文献但未见 Chinese.",
          suggest: "末尾加 Chinese.",
          before: "",
          after: "",
          message: "检测到英文版尾注参考文献含中文字符，按官方要求非英文文献须提供“英译标题 (中文原题). …… Chinese.”。"
        });
      }
      // PAP 单篇上线责编审校表定量检查（仅批注提醒，绝不篡改作者内容）
      const enTitleIdx = texts.findIndex((t) => /[A-Za-z]{3,}/.test(t.trim()) && t.trim().length > 0 && t.trim().length <= 320);
      if (enTitleIdx !== -1) {
        const titleRaw = texts[enTitleIdx].replace(/[\u4e00-\u9fff].*$/, "").trim();
        const titleWords = (titleRaw.match(/[A-Za-z0-9]+(?:[-'’][A-Za-z0-9]+)*/g) || []).length;
        if (titleWords > 15) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: enTitleIdx,
            found: `英文标题 ${titleWords} 词`,
            suggest: "建议控制在 15 词以内",
            before: titleRaw.slice(0, 36),
            after: titleRaw.length > 36 ? "…" : "",
            message: `PAP 责编审校表建议英文标题简洁、小于 15 个单词，当前约 ${titleWords} 词，请责编核对。`
          });
        }
      }
      const enAbsIdx = texts.findIndex((t) => /^(?:\[|【)?\s*Abstract\b/i.test(t.trim()));
      if (enAbsIdx !== -1) {
        let absBody = texts[enAbsIdx].replace(/^\s*(?:\[|【)?\s*Abstract\s*(?:\]|】)?\s*[:：.]?\s*/i, "").trim();
        // 兼容 Abstract 独占一行、正文在下一段的情况（如 CMC109.docx）
        if (!absBody && enAbsIdx + 1 < texts.length) absBody = texts[enAbsIdx + 1].trim();
        const absWords = (absBody.match(/[A-Za-z0-9]+(?:[-'’][A-Za-z0-9]+)*/g) || []).length;
        if (absWords >= 30 && (absWords < 200 || absWords > 300)) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: enAbsIdx,
            found: `英文摘要 ${absWords} 词`,
            suggest: "200–300 词",
            before: absBody.slice(0, 32),
            after: absBody.length > 32 ? "…" : "",
            message: `PAP 责编审校表建议英文摘要控制在 200–300 词，当前约 ${absWords} 词，请核对。`
          });
        }
      }
      const enKwIdx = texts.findIndex((t) => /^(?:\[|【)?\s*Keywords?\s*(?:\]|】)?\s*[:：]/i.test(t.trim()));
      if (enKwIdx !== -1) {
        const kwBody = texts[enKwIdx].replace(/^\s*(?:\[|【)?\s*Keywords?\s*(?:\]|】)?\s*[:：]\s*/i, "").trim();
        const kwList = kwBody.split(/[;；]+/).map((s) => s.trim()).filter(Boolean);
        if (kwList.length > 0 && (kwList.length < 5 || kwList.length > 8)) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: enKwIdx,
            found: `英文关键词 ${kwList.length} 个`,
            suggest: "5–8 个",
            before: kwBody.slice(0, 36),
            after: kwBody.length > 36 ? "…" : "",
            message: `PAP 责编审校表建议英文关键词 5–8 个，当前识别到 ${kwList.length} 个，请核对。`
          });
        }
      }
      const fundIdx = texts.findIndex((t) => /^Funding\s*$/i.test(t.trim()));
      if (fundIdx !== -1 && fundIdx + 1 < texts.length) {
        const fundLines = [];
        for (let fi = fundIdx + 1; fi < Math.min(texts.length, fundIdx + 6); fi++) {
          const ft = texts[fi].trim();
          if (/^(?:Ethical\s+approval|Author\s+contributions?|Declaration\s+of\s+generative|Conflicts?\s+of\s+interest|Acknowledgments?|References?)\s*$/i.test(ft)) break;
          if (ft) fundLines.push(ft);
        }
        const fundText = fundLines.join(" ");
        const grantNos = new Set(
          (fundText.match(/\b(?:No\.?\s*)?(?:[A-Z0-9]{2,}[-/][A-Z0-9]+|(?=[A-Z0-9]*\d)[A-Z0-9]{6,12})\b/gi) || [])
            .map((x) => x.replace(/^(?:No\.?\s*)|\s+/gi, "").toLowerCase())
            .filter((x) => /\d/.test(x))
        );
        if (grantNos.size > 3) {
          addIssue({
            category: "meta",
            action: "comment",
            paraIdx: fundIdx,
            found: `基金编号 ${grantNos.size} 个`,
            suggest: "不超过 3 个",
            before: fundText.slice(0, 40),
            after: "…",
            message: `PAP 责编审校表规定基金项目不超过 3 个，当前检测到 ${grantNos.size} 个疑似项目编号，请核对。`
          });
        }
      }
    }

    return {
      totalWords,
      tableCount,
      paragraphCount: paragraphs.length,
      hasFootnotes,
      hasEndnotes
    };
  }

  function extractFootnoteEntries(zip) {
    const entry = zip.file("word/footnotes.xml");
    if (!entry) return Promise.resolve([]);
    return entry.async("string").then((xmlStr) => {
      try {
        const doc = parseXml(xmlStr);
        const fns = doc.getElementsByTagNameNS(W_NS, "footnote");
        const out = [];
        for (let i = 0; i < fns.length; i++) {
          const fn = fns[i];
          const type = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
          if (type === "separator" || type === "continuationSeparator") continue;
          const id = fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || String(i);
          const ps = fn.getElementsByTagNameNS(W_NS, "p");
          for (let pi = 0; pi < ps.length; pi++) {
            const tNodes = ps[pi].getElementsByTagNameNS(W_NS, "t");
            const parts = [];
            for (let ti = 0; ti < tNodes.length; ti++) {
              // 跳过已删除文本
              let cur = tNodes[ti].parentNode;
              let inDel = false;
              while (cur && cur !== ps[pi]) {
                if (cur.namespaceURI === W_NS && cur.localName === "del") {
                  inDel = true;
                  break;
                }
                cur = cur.parentNode;
              }
              if (!inDel) parts.push(tNodes[ti].textContent || "");
            }
            const text = parts.join("").trim();
            if (text) out.push({ id, pIdxInFn: pi, text });
          }
        }
        return out;
      } catch (_) {
        return [];
      }
    });
  }

  function scanFootnotesZh(fnEntries, addIssue) {
    if (!fnEntries.length) return;
    const hasStandardAuthorLines = fnEntries.some(
      (e) =>
        /^\s*[［\[]?\s*(?:第一作者|通信作者|通讯作者)\s*[］\]]?/.test(e.text) &&
        /ORCID/i.test(e.text) &&
        !VERBOSE_BIO_RE.test(e.text)
    );
    for (const entry of fnEntries) {
      if (!VERBOSE_BIO_RE.test(entry.text)) continue;
      const isAuthorBio = AUTHOR_BIO_PREFIX_RE.test(entry.text);
      if (!isAuthorBio && !hasStandardAuthorLines) continue;
      if (!/ORCID/i.test(entry.text)) {
        addIssue({
          category: "meta",
          action: "revise",
          target: "footnote",
          fnId: entry.id,
          fnParaIdx: entry.pIdxInFn,
          paraIdx: 0,
          start: null,
          end: null,
          found: entry.text.slice(0, 60) + (entry.text.length > 60 ? "…" : ""),
          suggest: "",
          before: "",
          after: "",
          message:
            "已出版样刊 PDF 首页脚注不应保留冗余作者简介（性别/学历/研究方向/联系方式/邮编/电话）；已用修订模式删除该脚注及其引用角标。"
        });
      } else {
        addIssue({
          category: "meta",
          action: "comment",
          paraIdx: 0,
          start: null,
          end: null,
          found: entry.text.slice(0, 48) + (entry.text.length > 48 ? "…" : ""),
          suggest: "[第一作者]/[通信作者] 姓名（ORCID:XXXX），职称；E-mail: XXXX",
          before: "",
          after: "",
          message:
            "首页脚注包含多余个人简介字段（性别/学历/研究方向/联系方式/邮编/电话），请按已出版样刊精简为：姓名（ORCID），职称；E-mail。"
        });
      }
    }
  }

  async function analyzeDocx(arrayBuffer, edition, options) {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const docEntry = zip.file("word/document.xml");
    if (!docEntry) {
      throw new Error("未找到 word/document.xml，请确认这是有效的 .docx 文件。");
    }
    const footerPaths = Object.keys(zip.files).filter((p) => /^word\/footer[^/]*\.xml$/i.test(p));
    const [xmlStr, footnotesText, endnotesText, endnoteEntries, fnEntries, footerTextsArr] = await Promise.all([
      docEntry.async("string"),
      extractXmlText(zip, "word/footnotes.xml"),
      extractXmlText(zip, "word/endnotes.xml"),
      extractEndnoteEntries(zip),
      extractFootnoteEntries(zip),
      Promise.all(footerPaths.map((fp) => extractXmlText(zip, fp)))
    ]);
    const footersText = footerTextsArr.join("\n");
    const xmlDoc = parseXml(xmlStr);
    const body = wFirst(xmlDoc.documentElement, "body");
    if (!body) throw new Error("word/document.xml 缺少 w:body 节点。");

    const paragraphs = [];
    const allP = body.getElementsByTagNameNS(W_NS, "p");
    for (let i = 0; i < allP.length; i++) paragraphs.push(allP[i]);
    const tableCount = body.getElementsByTagNameNS(W_NS, "tbl").length;

    // 定位最后一个非表格顶层段落，作为尾注/缺项批注的锚点
    let lastBodyParaIdx = Math.max(0, paragraphs.length - 1);
    for (let i = paragraphs.length - 1; i >= 0; i--) {
      if (!isInsideTableCell(paragraphs[i])) {
        lastBodyParaIdx = i;
        break;
      }
    }

    const inferSeverity = (item) => {
      if (item.severity) return item.severity;
      const msg = String(item.message || "");
      const found = String(item.found || "");
      if (/Editorial Redline|红线提醒|孤立图表|穴位代码核验/.test(msg)) return "CRITICAL";
      if (/连续重复单词|疑似重复用字|未检测到作者署名行|占位符残留|引文越界|ORCID 格式不正确/.test(msg)) return "CRITICAL";
      if (/标准译名参考|药典标准译名参考|WHO 2022/.test(msg)) return "STYLE";
      if (item.category === "punct" || /英式拼写/.test(msg)) return "MINOR";
      if (item.category === "term" || /缺 \(中文原题\)|标题序号|缺少/.test(msg)) return "MAJOR";
      if (/^\[/.test(found)) return "MINOR";
      return "MINOR";
    };

    const issues = [];
    const reviseDedup = new Set();
    let nextId = 1;
    const addIssue = (item) => {
      if (item.action === "revise" && item.start != null && item.end != null) {
        const key = `${item.target || "body"}|${item.paraIdx}|${item.start}|${item.end}|${item.suggest}`;
        if (reviseDedup.has(key)) return;
        reviseDedup.add(key);
      }
      const stage = item.stage || (item.category === "meta" ? "layout" : "galley");
      const severity = inferSeverity(item);
      issues.push(
        Object.assign(
          {
            id: nextId++,
            enabled: true,
            stage,
            severity
          },
          item
        )
      );
    };

    const rules = root.CMC_RULES;
    let refEntries =
      options.refs !== false
        ? endnoteEntries.length
          ? endnoteEntries
          : extractBodyRefEntries(paragraphs)
        : [];
    let willConvertFootnotesCount = 0;
    if (
      edition === "zh" &&
      options.refs !== false &&
      refEntries.length === 0 &&
      zip.file("word/footnotes.xml") &&
      isAcademicZhDocument(paragraphs.map((p) => getParagraphText(p)), { footnotes: footnotesText, endnotes: endnotesText, footers: footersText })
    ) {
      try {
        const fnDocForPlan = parseXml(await zip.file("word/footnotes.xml").async("string"));
        const existingEnXml = zip.file("word/endnotes.xml") ? await zip.file("word/endnotes.xml").async("string") : "";
        const fnPlan = planZhFootnotesLayout(body, fnDocForPlan, existingEnXml, endnoteEntries.length > 0, false);
        if (fnPlan.shouldConvertToEndnotes && fnPlan.convertedRefEntries.length > 0) {
          refEntries = fnPlan.convertedRefEntries;
          willConvertFootnotesCount = refEntries.length;
        }
      } catch (_) {
        // ignore invalid footnotes.xml during analysis
      }
    }
    const hasEndnotes = Boolean((endnotesText || "").trim()) || willConvertFootnotesCount > 0;
    const runGalley = options.galley !== false && (options.words || options.punct || options.meta);

    // 阶段 1：清样全面审校（标点/用词/红线/一致性/术语拼音/引文核对/参考文献）
    let inRefs = false;
    const labelMetaParas = [];
    paragraphs.forEach((pEl, pIdx) => {
      const text = getParagraphText(pEl);
      const trimmed = text.trim();
      if (/^(?:参考文献|References?)\s*[：:.。]?$/i.test(trimmed)) {
        inRefs = true;
      } else if (/^(?:\[|【)?\s*Abstract\s*(?:\]|】)?/i.test(trimmed)) {
        inRefs = false;
      }
      const isRefLine = inRefs || /^\s*\[\d+\]/.test(trimmed);

      if (options.meta && !isInsideTableCell(pEl)) {
        labelMetaParas.push({ text, pIdx });
      }
      // 英文版及参考文献条目跳过中文全角标点检查，避免误改 [1]李霞. ...[J]. 与 (李兰)
      if (options.punct && edition === "zh" && !isRefLine) {
        scanParagraphPunct(text, pIdx, rules, addIssue);
      }
      if (options.words && !isRefLine) scanParagraphWords(text, pIdx, edition, rules, addIssue);
    });

    // 全文用词一致性检查（编辑部《常见错字和术语表》）
    if (options.words) {
      scanDocConsistency(paragraphs, edition, addIssue);
    }

    // 英文版内容规则扫描：五类术语三语境校验 + 全角标点/括号空格/Fig/Table/Note/ORCID 核对
    if (edition === "en") {
      if (options.words) scanEnTcmTerms(paragraphs, rules, addIssue);
      if (options.punct || options.words || options.meta) {
        scanEnPunctAndCitations(paragraphs, rules, addIssue);
      }
    }

    // 清样全面审校扫描器（标题句点与连续性/重复词/标点空格/英美拼写/引文核对/占位符）
    if (runGalley) {
      scanGalleyProofread(paragraphs, edition, rules, refEntries, hasEndnotes, addIssue);
      scanAcademicProofread(paragraphs, edition, rules, addIssue);
    }

    // 参考文献核对（中文版 GB/T 7714-2025；英文版官方 11 类格式与中文文献规则）
    if (options.refs !== false) {
      if (edition === "zh") {
        scanReferencesGBT2025(refEntries, lastBodyParaIdx, addIssue);
      } else {
        scanReferencesEnglish(refEntries, lastBodyParaIdx, addIssue);
      }
    }

    // 阶段 2：终稿排版与结构元数据体检（标签规范化 / 脚注审计 / 必备结构）
    for (const lp of labelMetaParas) {
      scanAndNormalizeLabels(lp.text, lp.pIdx, edition, addIssue);
    }

    // 首页脚注审计（中文版：识别冗余/冗长作者简介）
    if (options.meta && edition === "zh") {
      scanFootnotesZh(fnEntries, addIssue);
    }

    const stats = options.meta
      ? scanMetadata(paragraphs, tableCount, edition, rules, addIssue, {
          footnotes: footnotesText,
          endnotes: endnotesText,
          footers: footersText,
          lastBodyParaIdx,
          willConvertFootnotesCount
        })
      : {
          totalWords: rules.countChineseWords(paragraphs.map(getParagraphText).join("\n")),
          tableCount,
          paragraphCount: paragraphs.length,
          hasFootnotes: Boolean(footnotesText.trim()),
          hasEndnotes
        };

    stats.galleyCount = issues.filter((it) => it.stage === "galley").length;
    stats.layoutCount = issues.length - stats.galleyCount;
    stats.severityCounts = { CRITICAL: 0, MAJOR: 0, MINOR: 0, STYLE: 0 };
    for (const it of issues) {
      if (stats.severityCounts[it.severity] !== undefined) stats.severityCounts[it.severity]++;
    }

    return { zip, stats, issues };
  }

  function appendRunText(xmlDoc, parent, text, rPrTemplate) {
    if (!text) return;
    const r = wEl(xmlDoc, "r");
    if (rPrTemplate) r.appendChild(rPrTemplate.cloneNode(true));
    const t = wEl(xmlDoc, "t");
    t.setAttributeNS(XML_NS, "xml:space", "preserve");
    t.textContent = text;
    r.appendChild(t);
    parent.appendChild(r);
  }

  function appendDel(xmlDoc, parent, text, id, author, date, rPrTemplate) {
    const d = wEl(xmlDoc, "del");
    d.setAttributeNS(W_NS, "w:id", String(id));
    d.setAttributeNS(W_NS, "w:author", author);
    d.setAttributeNS(W_NS, "w:date", date);
    const r = wEl(xmlDoc, "r");
    if (rPrTemplate) r.appendChild(rPrTemplate.cloneNode(true));
    const dt = wEl(xmlDoc, "delText");
    dt.setAttributeNS(XML_NS, "xml:space", "preserve");
    dt.textContent = text;
    r.appendChild(dt);
    d.appendChild(r);
    parent.appendChild(d);
  }

  function appendIns(xmlDoc, parent, text, id, author, date, rPrTemplate) {
    const ins = wEl(xmlDoc, "ins");
    ins.setAttributeNS(W_NS, "w:id", String(id));
    ins.setAttributeNS(W_NS, "w:author", author);
    ins.setAttributeNS(W_NS, "w:date", date);
    const r = wEl(xmlDoc, "r");
    if (rPrTemplate) r.appendChild(rPrTemplate.cloneNode(true));
    const t = wEl(xmlDoc, "t");
    t.setAttributeNS(XML_NS, "xml:space", "preserve");
    t.textContent = text;
    r.appendChild(t);
    ins.appendChild(r);
    parent.appendChild(ins);
  }

  function addCommentToParagraph(xmlDoc, pEl, cid, text, commentStore) {
    commentStore.push({ id: cid, text });
    const start = wEl(xmlDoc, "commentRangeStart");
    start.setAttributeNS(W_NS, "w:id", String(cid));
    const end = wEl(xmlDoc, "commentRangeEnd");
    end.setAttributeNS(W_NS, "w:id", String(cid));
    const refRun = wEl(xmlDoc, "r");
    const ref = wEl(xmlDoc, "commentReference");
    ref.setAttributeNS(W_NS, "w:id", String(cid));
    refRun.appendChild(ref);

    const pPr = wFirst(pEl, "pPr");
    if (pPr && pPr.nextSibling) {
      pEl.insertBefore(start, pPr.nextSibling);
    } else if (pPr) {
      pEl.appendChild(start);
    } else if (pEl.firstChild) {
      pEl.insertBefore(start, pEl.firstChild);
    } else {
      pEl.appendChild(start);
    }
    pEl.appendChild(end);
    pEl.appendChild(refRun);
  }

  async function ensureFootnotePart(zip) {
    let fnDoc;
    const existingFn = zip.file("word/footnotes.xml");
    let nextFnId = 1;
    if (existingFn) {
      fnDoc = parseXml(await existingFn.async("string"));
      const exNotes = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
      for (let i = 0; i < exNotes.length; i++) {
        const nid = parseInt(
          exNotes[i].getAttributeNS(W_NS, "id") || exNotes[i].getAttribute("w:id") || "0",
          10
        );
        if (!Number.isNaN(nid) && nid >= nextFnId) nextFnId = nid + 1;
      }
    } else {
      fnDoc = parseXml(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:footnotes xmlns:w="${W_NS}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote><w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote></w:footnotes>`
      );
    }

    const ctDoc = parseXml(await zip.file("[Content_Types].xml").async("string"));
    const overrides = ctDoc.getElementsByTagNameNS(CT_NS, "Override");
    let hasFnCt = false;
    for (let i = 0; i < overrides.length; i++) {
      if (overrides[i].getAttribute("PartName") === "/word/footnotes.xml") {
        hasFnCt = true;
        break;
      }
    }
    if (!hasFnCt) {
      const ov = ctDoc.createElementNS(CT_NS, "Override");
      ov.setAttribute("PartName", "/word/footnotes.xml");
      ov.setAttribute("ContentType", FOOTNOTES_CONTENT_TYPE);
      ctDoc.documentElement.appendChild(ov);
      zip.file("[Content_Types].xml", serializeXml(ctDoc));
    }

    const relPath = "word/_rels/document.xml.rels";
    const relDoc = parseXml(await zip.file(relPath).async("string"));
    const rels = relDoc.getElementsByTagNameNS(REL_NS, "Relationship");
    let hasFnRel = false;
    const usedIds = new Set();
    for (let i = 0; i < rels.length; i++) {
      usedIds.add(rels[i].getAttribute("Id"));
      if (rels[i].getAttribute("Type") === FOOTNOTES_REL_TYPE) hasFnRel = true;
    }
    if (!hasFnRel) {
      let ridNum = 1;
      while (usedIds.has(`rId${ridNum}`)) ridNum++;
      const rel = relDoc.createElementNS(REL_NS, "Relationship");
      rel.setAttribute("Id", `rId${ridNum}`);
      rel.setAttribute("Type", FOOTNOTES_REL_TYPE);
      rel.setAttribute("Target", "footnotes.xml");
      relDoc.documentElement.appendChild(rel);
      zip.file(relPath, serializeXml(relDoc));
    }

    return { fnDoc, nextFnId };
  }

  function insertAfterSeparators(doc, tagName, newNode) {
    const rootEl = doc.documentElement;
    const kids = rootEl.getElementsByTagNameNS(W_NS, tagName);
    let lastSep = null;
    for (let i = 0; i < kids.length; i++) {
      const k = kids[i];
      if (k.parentNode !== rootEl) continue;
      const t = k.getAttributeNS(W_NS, "type") || k.getAttribute("w:type") || "";
      if (t === "separator" || t === "continuationSeparator") lastSep = k;
    }
    if (lastSep && lastSep.nextSibling) {
      rootEl.insertBefore(newNode, lastSep.nextSibling);
    } else if (lastSep) {
      rootEl.appendChild(newNode);
    } else if (rootEl.firstChild) {
      rootEl.insertBefore(newNode, rootEl.firstChild);
    } else {
      rootEl.appendChild(newNode);
    }
  }

  function stripTrailingBareStarFromPara(pEl) {
    const tNodes = pEl.getElementsByTagNameNS(W_NS, "t");
    for (let i = tNodes.length - 1; i >= 0; i--) {
      const t = tNodes[i];
      if (isInsideDelNode(t, pEl)) continue;
      const val = t.textContent || "";
      if (!val) continue;
      if (/\*\s*$/.test(val)) {
        t.textContent = val.replace(/\*\s*$/, "");
      }
      break;
    }
  }

  function attachStarTitleFootnoteRef(xmlDoc, anchorPara, fnId) {
    stripTrailingBareStarFromPara(anchorPara);
    const refRun = wEl(xmlDoc, "r");
    const refRpr = wEl(xmlDoc, "rPr");
    const va = wEl(xmlDoc, "vertAlign");
    va.setAttributeNS(W_NS, "w:val", "superscript");
    refRpr.appendChild(va);
    refRun.appendChild(refRpr);
    const fnRef = wEl(xmlDoc, "footnoteReference");
    fnRef.setAttributeNS(W_NS, "w:id", String(fnId));
    fnRef.setAttributeNS(W_NS, "w:customMarkFollows", "1");
    refRun.appendChild(fnRef);
    const t = wEl(xmlDoc, "t");
    t.textContent = "*";
    refRun.appendChild(t);
    anchorPara.appendChild(refRun);
  }

  function ensureStarMarkOnExistingRef(xmlDoc, body, fnId) {
    const refs = body.getElementsByTagNameNS(W_NS, "footnoteReference");
    for (let i = 0; i < refs.length; i++) {
      const ref = refs[i];
      const rid = ref.getAttributeNS(W_NS, "id") || ref.getAttribute("w:id") || "";
      if (String(rid) !== String(fnId)) continue;
      if (isInsideDelNode(ref, body)) continue;
      const cm = ref.getAttributeNS(W_NS, "customMarkFollows") || ref.getAttribute("w:customMarkFollows");
      if (cm !== "1") {
        ref.setAttributeNS(W_NS, "w:customMarkFollows", "1");
        const rEl = ref.parentNode;
        if (rEl && rEl.nodeType === 1 && rEl.localName === "r") {
          const hasStarT = Array.from(rEl.getElementsByTagNameNS(W_NS, "t")).some((tn) => (tn.textContent || "").trim() === "*");
          if (!hasStarT) {
            const t = wEl(xmlDoc, "t");
            t.textContent = "*";
            rEl.appendChild(t);
          }
        }
      }
      return true;
    }
    return false;
  }

  function stripFootnoteRefInsideNote(fnEl) {
    const fnRefs = [];
    const nl = fnEl.getElementsByTagNameNS(W_NS, "footnoteRef");
    for (let i = 0; i < nl.length; i++) fnRefs.push(nl[i]);
    for (const fr of fnRefs) {
      const rEl = fr.parentNode;
      if (rEl && rEl.parentNode && rEl.localName === "r") {
        const hasText = Array.from(rEl.getElementsByTagNameNS(W_NS, "t")).some((t) => (t.textContent || "").trim());
        if (!hasText) rEl.parentNode.removeChild(rEl);
        else rEl.removeChild(fr);
      } else if (fr.parentNode) {
        fr.parentNode.removeChild(fr);
      }
    }
  }

  function collectHeaderRefFnIds(body) {
    const ids = new Set();
    let seenNonEmpty = 0;
    for (let i = 0; i < body.childNodes.length && seenNonEmpty < 4; i++) {
      const n = body.childNodes[i];
      if (n.nodeType !== 1 || n.namespaceURI !== W_NS || n.localName !== "p") continue;
      const t = getParagraphText(n).trim();
      if (!t) continue;
      if (/^(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要|关\s*键\s*词|Abstract|Keywords?)\b/i.test(t)) break;
      if (/^[一二三四五六七八九十]+、/.test(t)) break;
      seenNonEmpty++;
      const refs = n.getElementsByTagNameNS(W_NS, "footnoteReference");
      for (let ri = 0; ri < refs.length; ri++) {
        if (isInsideDelNode(refs[ri], n)) continue;
        const fid = refs[ri].getAttributeNS(W_NS, "id") || refs[ri].getAttribute("w:id") || "";
        if (fid !== "") ids.add(String(fid));
      }
    }
    return ids;
  }

  function isTitleMetaFootnoteText(fid, fnText, headerRefFnIds) {
    if (/(?:^|\n)\s*[［\[]?\s*(?:基金项目|第一作者|通信作者|通讯作者|作者简介|收稿日期)\b/.test(fnText)) return true;
    if (/ORCID\s*[：:]/i.test(fnText)) return true;
    if (headerRefFnIds.has(String(fid)) && !GBT_TYPE_RE.test(fnText)) return true;
    return false;
  }

  function findTitleMetaFootnote(fnDoc, headerRefFnIds) {
    const fns = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
    for (let i = 0; i < fns.length; i++) {
      const fn = fns[i];
      const type = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
      if (type === "separator" || type === "continuationSeparator") continue;
      const fid = fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "";
      const txt = getParagraphText(fn).trim();
      if (isTitleMetaFootnoteText(fid, txt, headerRefFnIds)) return fn;
    }
    return null;
  }

  function extractCleanFootnoteRefBody(fnEl) {
    const ps = fnEl.getElementsByTagNameNS(W_NS, "p");
    const parts = [];
    for (let i = 0; i < ps.length; i++) {
      const txt = collectEditableRuns(ps[i]).rawText.trim();
      if (txt) parts.push(txt);
    }
    return parts
      .join(" ")
      .replace(/^\s*(?:[①-⑳㉑-㊿]|\[\s*\d+\s*\]|（\s*\d+\s*）|\(\s*\d+\s*\)|\d+\s*[.．、])\s*/, "")
      .trim();
  }

  function planZhFootnotesLayout(body, fnDoc, existingEnXmlStr, hasEndnoteEntries, hasBodyRefEntries) {
    const headerRefFnIds = collectHeaderRefFnIds(body);
    const fnMap = new Map();
    if (fnDoc) {
      const fns = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
      for (let i = 0; i < fns.length; i++) {
        const fn = fns[i];
        const type = fn.getAttributeNS(W_NS, "type") || fn.getAttribute("w:type") || "";
        if (type === "separator" || type === "continuationSeparator") continue;
        const fid = String(fn.getAttributeNS(W_NS, "id") || fn.getAttribute("w:id") || "");
        if (!fid) continue;
        fnMap.set(fid, { el: fn, text: getParagraphText(fn).trim() });
      }
    }

    const bodyParas = [];
    const allP = body.getElementsByTagNameNS(W_NS, "p");
    for (let i = 0; i < allP.length; i++) bodyParas.push(allP[i]);
    const hasRefHeading = bodyParas.some((p) => /^参考文献\s*[：:.。]?$/.test(getParagraphText(p).trim()));

    const bodyFnRefs = [];
    const allRefs = body.getElementsByTagNameNS(W_NS, "footnoteReference");
    for (let i = 0; i < allRefs.length; i++) {
      const refEl = allRefs[i];
      if (isInsideDelNode(refEl, body)) continue;
      const oldFnId = String(refEl.getAttributeNS(W_NS, "id") || refEl.getAttribute("w:id") || "");
      const info = fnMap.get(oldFnId);
      if (!info) continue;
      if (isTitleMetaFootnoteText(oldFnId, info.text, headerRefFnIds)) continue;
      bodyFnRefs.push({ refEl, oldFnId, fnEl: info.el, text: info.text });
    }

    const shouldConvertToEndnotes =
      !hasRefHeading && !hasEndnoteEntries && !hasBodyRefEntries && bodyFnRefs.length > 0;
    if (!shouldConvertToEndnotes) {
      return { shouldConvertToEndnotes: false, headerRefFnIds, bodyFnRefs: [], convertedItems: [], convertedRefEntries: [] };
    }

    let maxEnId = 0;
    if (existingEnXmlStr) {
      try {
        const tmpEn = parseXml(existingEnXmlStr);
        const ens = tmpEn.getElementsByTagNameNS(W_NS, "endnote");
        for (let i = 0; i < ens.length; i++) {
          const eid = parseInt(ens[i].getAttributeNS(W_NS, "id") || ens[i].getAttribute("w:id") || "0", 10);
          if (!Number.isNaN(eid) && eid > maxEnId) maxEnId = eid;
        }
      } catch (_) {}
    }
    const startEid = Math.max(1, maxEnId + 1);
    const oldToNew = new Map();
    const convertedItems = [];
    const convertedRefEntries = [];

    for (const ref of bodyFnRefs) {
      if (oldToNew.has(ref.oldFnId)) continue;
      const seq = convertedItems.length + 1;
      const newEndnoteId = String(startEid + seq - 1);
      const cleanedBody = extractCleanFootnoteRefBody(ref.fnEl);
      oldToNew.set(ref.oldFnId, newEndnoteId);
      convertedItems.push({ seq, oldFnId: ref.oldFnId, newEndnoteId, fnEl: ref.fnEl, cleanedBody });
      convertedRefEntries.push({
        source: "endnote",
        id: String(seq),
        endnoteId: newEndnoteId,
        endnoteParaIdx: seq === 1 ? 1 : 0,
        rawText: "[]" + cleanedBody,
        text: `[${seq}]` + cleanedBody
      });
    }

    return { shouldConvertToEndnotes: true, headerRefFnIds, bodyFnRefs, oldToNew, convertedItems, convertedRefEntries };
  }

  async function ensureEndnotePart(zip) {
    let enDoc;
    const existingEn = zip.file("word/endnotes.xml");
    if (existingEn) {
      enDoc = parseXml(await existingEn.async("string"));
    } else {
      enDoc = parseXml(
        `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:endnotes xmlns:w="${W_NS}"><w:endnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:endnote><w:endnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:endnote></w:endnotes>`
      );
    }

    const ctDoc = parseXml(await zip.file("[Content_Types].xml").async("string"));
    const overrides = ctDoc.getElementsByTagNameNS(CT_NS, "Override");
    let hasEnCt = false;
    for (let i = 0; i < overrides.length; i++) {
      if (overrides[i].getAttribute("PartName") === "/word/endnotes.xml") {
        hasEnCt = true;
        break;
      }
    }
    if (!hasEnCt) {
      const ov = ctDoc.createElementNS(CT_NS, "Override");
      ov.setAttribute("PartName", "/word/endnotes.xml");
      ov.setAttribute("ContentType", ENDNOTES_CONTENT_TYPE);
      ctDoc.documentElement.appendChild(ov);
      zip.file("[Content_Types].xml", serializeXml(ctDoc));
    }

    const relPath = "word/_rels/document.xml.rels";
    const relDoc = parseXml(await zip.file(relPath).async("string"));
    const rels = relDoc.getElementsByTagNameNS(REL_NS, "Relationship");
    let hasEnRel = false;
    const usedIds = new Set();
    for (let i = 0; i < rels.length; i++) {
      usedIds.add(rels[i].getAttribute("Id"));
      if (rels[i].getAttribute("Type") === ENDNOTES_REL_TYPE) hasEnRel = true;
    }
    if (!hasEnRel) {
      let ridNum = 1;
      while (usedIds.has(`rId${ridNum}`)) ridNum++;
      const rel = relDoc.createElementNS(REL_NS, "Relationship");
      rel.setAttribute("Id", `rId${ridNum}`);
      rel.setAttribute("Type", ENDNOTES_REL_TYPE);
      rel.setAttribute("Target", "endnotes.xml");
      relDoc.documentElement.appendChild(rel);
      zip.file(relPath, serializeXml(relDoc));
    }

    const sepIds = [];
    const ens = enDoc.getElementsByTagNameNS(W_NS, "endnote");
    for (let i = 0; i < ens.length; i++) {
      const t = ens[i].getAttributeNS(W_NS, "type") || ens[i].getAttribute("w:type") || "";
      if (t === "separator" || t === "continuationSeparator") {
        const eid = ens[i].getAttributeNS(W_NS, "id") || ens[i].getAttribute("w:id");
        if (eid !== null && eid !== "") sepIds.push(String(eid));
      }
    }
    return { enDoc, sepIds };
  }

  async function ensureEndnoteDecimalNumbering(zip, xmlDoc, body, sepIds) {
    // 1. word/settings.xml
    const settingsEntry = zip.file("word/settings.xml");
    if (settingsEntry) {
      const sDoc = parseXml(await settingsEntry.async("string"));
      const rootEl = sDoc.documentElement;
      let enPr = wFirst(rootEl, "endnotePr");
      if (!enPr) {
        enPr = wEl(sDoc, "endnotePr");
        const fnPr = wFirst(rootEl, "footnotePr");
        if (fnPr && fnPr.nextSibling) {
          rootEl.insertBefore(enPr, fnPr.nextSibling);
        } else if (fnPr) {
          rootEl.appendChild(enPr);
        } else {
          const afterTags = new Set(["compat", "docVars", "rsids", "mathPr", "uiCompat97To2003", "themeFontLang", "clrSchemeMapping"]);
          let anchor = null;
          for (let i = 0; i < rootEl.childNodes.length; i++) {
            const cn = rootEl.childNodes[i];
            if (cn.nodeType === 1 && cn.namespaceURI === W_NS && afterTags.has(cn.localName)) {
              anchor = cn;
              break;
            }
          }
          if (anchor) rootEl.insertBefore(enPr, anchor);
          else rootEl.appendChild(enPr);
        }
      }
      const numFmt = getOrCreateChild(sDoc, enPr, "numFmt", true);
      numFmt.setAttributeNS(W_NS, "w:val", "decimal");
      const existingSepRefs = new Set();
      const erList = enPr.getElementsByTagNameNS(W_NS, "endnote");
      for (let i = 0; i < erList.length; i++) {
        existingSepRefs.add(String(erList[i].getAttributeNS(W_NS, "id") || erList[i].getAttribute("w:id") || ""));
      }
      for (const sid of sepIds) {
        if (existingSepRefs.has(sid)) continue;
        const ref = wEl(sDoc, "endnote");
        ref.setAttributeNS(W_NS, "w:id", sid);
        enPr.appendChild(ref);
      }
      zip.file("word/settings.xml", serializeXml(sDoc));
    }

    // 2. document.xml 所有 sectPr
    const sects = body.getElementsByTagNameNS(W_NS, "sectPr");
    for (let i = 0; i < sects.length; i++) {
      const sect = sects[i];
      const noEn = wFirst(sect, "noEndnote");
      if (noEn) sect.removeChild(noEn);
      const enPr = getOrCreateChild(xmlDoc, sect, "endnotePr", false);
      const numFmt = getOrCreateChild(xmlDoc, enPr, "numFmt", true);
      numFmt.setAttributeNS(W_NS, "w:val", "decimal");
      sortChildrenByOrder(sect, SECTPR_ORDER);
    }
  }

  function makeSuperscriptBracketRun(xmlDoc, txt, spec) {
    const r = wEl(xmlDoc, "r");
    const rPr = wEl(xmlDoc, "rPr");
    setRunStyle(xmlDoc, rPr, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.bodySizePt || 10.5, bold: false });
    const va = wEl(xmlDoc, "vertAlign");
    va.setAttributeNS(W_NS, "w:val", "superscript");
    rPr.appendChild(va);
    sortChildrenByOrder(rPr, RPR_ORDER);
    r.appendChild(rPr);
    const t = wEl(xmlDoc, "t");
    t.textContent = txt;
    r.appendChild(t);
    return r;
  }

  function prevNeighborEndsWith(rEl, ch) {
    let cur = rEl.previousSibling;
    while (cur) {
      if (cur.nodeType === 1 && cur.namespaceURI === W_NS && cur.localName === "r") {
        const txt = cur.textContent || "";
        if (txt) return txt.endsWith(ch);
      }
      cur = cur.previousSibling;
    }
    return false;
  }

  function nextNeighborStartsWith(rEl, ch) {
    let cur = rEl.nextSibling;
    while (cur) {
      if (cur.nodeType === 1 && cur.namespaceURI === W_NS && cur.localName === "r") {
        const txt = cur.textContent || "";
        if (txt) return txt.startsWith(ch);
      }
      cur = cur.nextSibling;
    }
    return false;
  }

  async function convertBodyFootnotesToEndnotesZh(zip, xmlDoc, body, fnDoc, plan, spec) {
    // 1. 替换正文脚注角标为上标 [endnoteReference]
    for (const ref of plan.bodyFnRefs) {
      const newEid = plan.oldToNew.get(ref.oldFnId);
      if (!newEid) continue;
      const oldRun = ref.refEl.parentNode;
      if (!oldRun || !oldRun.parentNode || oldRun.localName !== "r") continue;
      const parent = oldRun.parentNode;
      const needOpen = !prevNeighborEndsWith(oldRun, "[");
      const needClose = !nextNeighborStartsWith(oldRun, "]");
      if (needOpen) parent.insertBefore(makeSuperscriptBracketRun(xmlDoc, "[", spec), oldRun);

      const enRun = wEl(xmlDoc, "r");
      const enRpr = wEl(xmlDoc, "rPr");
      setRunStyle(xmlDoc, enRpr, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.bodySizePt || 10.5, bold: false });
      const va = wEl(xmlDoc, "vertAlign");
      va.setAttributeNS(W_NS, "w:val", "superscript");
      enRpr.appendChild(va);
      sortChildrenByOrder(enRpr, RPR_ORDER);
      enRun.appendChild(enRpr);
      const enRef = wEl(xmlDoc, "endnoteReference");
      enRef.setAttributeNS(W_NS, "w:id", newEid);
      enRun.appendChild(enRef);
      parent.insertBefore(enRun, oldRun);

      if (needClose) parent.insertBefore(makeSuperscriptBracketRun(xmlDoc, "]", spec), oldRun);
      parent.removeChild(oldRun);
    }

    // 2. 写入 word/endnotes.xml（含首条“参考文献”标题）
    const { enDoc, sepIds } = await ensureEndnotePart(zip);
    for (const item of plan.convertedItems) {
      const enEl = wEl(enDoc, "endnote");
      enEl.setAttributeNS(W_NS, "w:id", item.newEndnoteId);
      if (item.seq === 1) {
        const hp = wEl(enDoc, "p");
        setParaStyle(enDoc, hp, { jc: "left", firstLineChars: 0, spaceBefore: 120, spaceAfter: 40, lineSpacing: 240, keepNext: true });
        const hr = wEl(enDoc, "r");
        const hrPr = wEl(enDoc, "rPr");
        setRunStyle(enDoc, hrPr, { asciiFont: spec.asciiFont, eastAsiaFont: "黑体", sizePt: spec.refHeadingSizePt || 12, bold: false });
        hr.appendChild(hrPr);
        const ht = wEl(enDoc, "t");
        ht.textContent = "参考文献";
        hr.appendChild(ht);
        hp.appendChild(hr);
        enEl.appendChild(hp);
      }

      const p = wEl(enDoc, "p");
      setParaStyle(enDoc, p, { jc: "both", firstLineChars: 0, lineSpacing: 240 });
      const mkR = (txt, isRefTag) => {
        const r = wEl(enDoc, "r");
        const rPr = wEl(enDoc, "rPr");
        setRunStyle(enDoc, rPr, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.refSizePt || 10.5, bold: false });
        r.appendChild(rPr);
        if (isRefTag === "endnoteRef") {
          r.appendChild(wEl(enDoc, "endnoteRef"));
        } else if (isRefTag === "tab") {
          r.appendChild(wEl(enDoc, "tab"));
        } else {
          const t = wEl(enDoc, "t");
          t.setAttributeNS(XML_NS, "xml:space", "preserve");
          t.textContent = txt;
          r.appendChild(t);
        }
        return r;
      };
      p.appendChild(mkR("["));
      p.appendChild(mkR("", "endnoteRef"));
      p.appendChild(mkR("]"));
      p.appendChild(mkR("", "tab"));
      p.appendChild(mkR(item.cleanedBody));
      enEl.appendChild(p);
      enDoc.documentElement.appendChild(enEl);
    }
    zip.file("word/endnotes.xml", serializeXml(enDoc));

    // 3. 从 word/footnotes.xml 移除已转为尾注的正文脚注
    for (const item of plan.convertedItems) {
      if (item.fnEl && item.fnEl.parentNode) item.fnEl.parentNode.removeChild(item.fnEl);
    }
    zip.file("word/footnotes.xml", serializeXml(fnDoc));

    // 4. 注册十进制编号 <w:numFmt w:val="decimal"/>
    await ensureEndnoteDecimalNumbering(zip, xmlDoc, body, sepIds);
  }

  function moveMisplacedZhEnglishAbstractToFront(xmlDoc, body) {
    const kids = [];
    for (let i = 0; i < body.childNodes.length; i++) {
      const n = body.childNodes[i];
      if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") kids.push(n);
    }
    let zhMetaEndIdx = -1;
    let expectZhAbsBody = false;
    for (let i = 0; i < Math.min(kids.length, 30); i++) {
      const t = getParagraphText(kids[i]).trim();
      if (!t) continue;
      if (/^(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?(?:\s|[：:.;,、]|$)/.test(t)) {
        zhMetaEndIdx = i;
        expectZhAbsBody = /^(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?\s*[：:.;,、]?\s*$/.test(t);
      } else if (/^(?:\[|【)?\s*关\s*键\s*词|^DOI\s*[：:.]|^中图分类号\s*[：:.]/i.test(t)) {
        zhMetaEndIdx = i;
        expectZhAbsBody = false;
      } else if (expectZhAbsBody) {
        zhMetaEndIdx = i;
        expectZhAbsBody = false;
      } else if (/^[一二三四五六七八九十]+、/.test(t)) {
        break;
      }
    }
    if (zhMetaEndIdx === -1) return null;

    const firstBodyH1Idx = kids.findIndex((p) => /^[一二三四五六七八九十]+、/.test(getParagraphText(p).trim()));
    const hasFrontEnAbs = kids
      .slice(0, firstBodyH1Idx !== -1 ? firstBodyH1Idx : Math.min(kids.length, 25))
      .some((p) => /^(?:(?:\[|【)?\s*Abstract\s*(?:\]|】)?|英文摘要)(?:\s|[：:.]|$)/i.test(getParagraphText(p).trim()));
    if (hasFrontEnAbs) return null;

    const absLaterIdx = kids.findIndex(
      (p, i) => i > zhMetaEndIdx && /^(?:(?:\[|【)?\s*Abstract\s*(?:\]|】)?|英文摘要)(?:\s|[：:.]|$)/i.test(getParagraphText(p).trim())
    );
    if (absLaterIdx === -1) return null;

    // 向上回溯最多 12 段（跳过空段），收入英文标题、英文作者与多行英文单位
    let blockStart = absLaterIdx;
    for (let k = absLaterIdx - 1; k >= Math.max(zhMetaEndIdx + 1, absLaterIdx - 12); k--) {
      const kt = getParagraphText(kids[k]).trim();
      if (!kt) continue;
      const looksLikeRef =
        GBT_TYPE_RE.test(kt) ||
        /^\[\d*\]/.test(kt) ||
        /\b(?:18|19|20)\d{2}\b.*:\s*\d+/.test(kt) ||
        /^参考文献|^作者贡献|^生成式/.test(kt);
      if (looksLikeRef) break;
      const cjkCount = (kt.match(/[\u4e00-\u9fff]/g) || []).length;
      if (/[A-Za-z]/.test(kt) && cjkCount <= 6) {
        blockStart = k;
      } else {
        break;
      }
    }

    // 向下延伸最多 6 段，完整收入独立成行的英文摘要正文与英文关键词
    let blockEnd = absLaterIdx;
    let seenKw = false;
    for (let k = absLaterIdx + 1; k <= Math.min(kids.length - 1, absLaterIdx + 6); k++) {
      const kt = getParagraphText(kids[k]).trim();
      if (!kt) {
        if (seenKw) break;
        continue;
      }
      if (/^(?:(?:\[|【)?\s*Keywords?\s*(?:\]|】)?|英文关键词)(?:\s|[：:.]|$)/i.test(kt)) {
        blockEnd = k;
        seenKw = true;
        if (!/^(?:(?:\[|【)?\s*Keywords?\s*(?:\]|】)?|英文关键词)\s*[：:.]?\s*$/i.test(kt)) break;
        continue;
      }
      const cjkCount = (kt.match(/[\u4e00-\u9fff]/g) || []).length;
      if (cjkCount <= 6 && /[A-Za-z]/.test(kt) && !/^[一二三四五六七八九十]+、/.test(kt)) {
        blockEnd = k;
        if (seenKw) break;
      } else {
        break;
      }
    }

    const toMove = kids.slice(blockStart, blockEnd + 1);
    const anchorPara = kids[zhMetaEndIdx];
    const insertBefore = anchorPara.nextSibling;
    for (const node of toMove) body.insertBefore(node, insertBefore);
    return anchorPara;
  }

  function mergeStandaloneZhFrontLabels(xmlDoc, body, spec, revIdObj, author, dateIso, comByEl) {
    const labelDefs = [
      { re: /^\s*(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?\s*[：:.;,、]?\s*$/, prefix: "摘要：", sz: spec.zhAbstractSizePt || 10 },
      { re: /^\s*(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?\s*[：:.;,、]?\s*$/, prefix: "关键词：", sz: spec.zhMetaSizePt || 10 },
      { re: /^\s*(?:(?:\[|【)?\s*Abstract\s*(?:\]|】)?|英文摘要)\s*[：:.]?\s*$/i, prefix: "【Abstract】", sz: spec.enAbstractSizePt || 10 },
      { re: /^\s*(?:(?:\[|【)?\s*Keywords?\s*(?:\]|】)?|英文关键词)\s*[：:.]?\s*$/i, prefix: "【Keywords】 ", sz: spec.enAbstractSizePt || 10 }
    ];
    const getTopPs = () => {
      const arr = [];
      for (let i = 0; i < body.childNodes.length; i++) {
        const n = body.childNodes[i];
        if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") arr.push(n);
      }
      return arr;
    };
    const ps = getTopPs();
    const limit = Math.min(ps.length, 30);
    for (let i = 0; i < limit; i++) {
      const pEl = ps[i];
      if (!pEl || !pEl.parentNode) continue;
      const t = getParagraphText(pEl).trim();
      if (!t) continue;
      const def = labelDefs.find((d) => d.re.test(t));
      if (!def) continue;

      // 找到紧邻下一个非空顶层段落
      let nextP = null;
      for (let j = i + 1; j < ps.length; j++) {
        if (!ps[j] || !ps[j].parentNode) continue;
        if (getParagraphText(ps[j]).trim()) {
          nextP = ps[j];
          break;
        }
      }
      if (!nextP) continue;
      const nt = getParagraphText(nextP).trim();
      if (labelDefs.some((d) => d.re.test(nt))) continue;
      if (/^[一二三四五六七八九十]+、|^（[一二三四五六七八九十]+）|^DOI\s*[：:.]|^中图分类号/.test(nt)) continue;

      // 在下一段开头以原生 <w:ins> 插入 10 pt 加粗标准标签
      const ins = wEl(xmlDoc, "ins");
      ins.setAttributeNS(W_NS, "w:id", String(revIdObj.value++));
      ins.setAttributeNS(W_NS, "w:author", author);
      ins.setAttributeNS(W_NS, "w:date", dateIso);
      const r = wEl(xmlDoc, "r");
      const rPr = wEl(xmlDoc, "rPr");
      setRunStyle(xmlDoc, rPr, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: def.sz, bold: true });
      r.appendChild(rPr);
      const tn = wEl(xmlDoc, "t");
      tn.setAttributeNS(XML_NS, "xml:space", "preserve");
      tn.textContent = def.prefix;
      r.appendChild(tn);
      ins.appendChild(r);

      const pPrNext = wFirst(nextP, "pPr");
      if (pPrNext && pPrNext.nextSibling) nextP.insertBefore(ins, pPrNext.nextSibling);
      else if (pPrNext) nextP.appendChild(ins);
      else if (nextP.firstChild) nextP.insertBefore(ins, nextP.firstChild);
      else nextP.appendChild(ins);

      // 迁移批注并删除孤立标签空段
      if (comByEl.has(pEl)) {
        if (!comByEl.has(nextP)) comByEl.set(nextP, []);
        for (const it of comByEl.get(pEl)) comByEl.get(nextP).push(it);
        comByEl.delete(pEl);
      }
      pEl.parentNode.removeChild(pEl);
    }
  }

  function makeFootnotePara(fnDoc, text, opts, insMeta) {
    const p = wEl(fnDoc, "p");
    setParaStyle(fnDoc, p, {
      jc: "left",
      lineSpacing: opts.lineSpacing || 220,
      firstLineTwips: 0
    });
    const r = wEl(fnDoc, "r");
    const rPr = wEl(fnDoc, "rPr");
    setRunStyle(fnDoc, rPr, {
      asciiFont: opts.asciiFont,
      eastAsiaFont: opts.eastAsiaFont || "宋体",
      sizePt: opts.sizePt
    });
    r.appendChild(rPr);
    const t = wEl(fnDoc, "t");
    t.setAttributeNS(XML_NS, "xml:space", "preserve");
    t.textContent = text;
    r.appendChild(t);
    if (insMeta) {
      const ins = wEl(fnDoc, "ins");
      ins.setAttributeNS(W_NS, "w:id", String(insMeta.revIdObj.value++));
      ins.setAttributeNS(W_NS, "w:author", insMeta.author);
      ins.setAttributeNS(W_NS, "w:date", insMeta.dateIso);
      ins.appendChild(r);
      p.appendChild(ins);
    } else {
      p.appendChild(r);
    }
    return p;
  }

  function attachFootnoteRef(xmlDoc, anchorPara, fnId) {
    const refRun = wEl(xmlDoc, "r");
    const refRpr = wEl(xmlDoc, "rPr");
    const va = wEl(xmlDoc, "vertAlign");
    va.setAttributeNS(W_NS, "w:val", "superscript");
    refRpr.appendChild(va);
    refRun.appendChild(refRpr);
    const fnRef = wEl(xmlDoc, "footnoteReference");
    fnRef.setAttributeNS(W_NS, "w:id", String(fnId));
    refRun.appendChild(fnRef);
    anchorPara.appendChild(refRun);
  }

  function findFirstContentFootnote(fnDoc) {
    const fns = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
    for (let i = 0; i < fns.length; i++) {
      const type = fns[i].getAttributeNS(W_NS, "type") || fns[i].getAttribute("w:type") || "";
      if (type !== "separator" && type !== "continuationSeparator") return fns[i];
    }
    return null;
  }

  // 英文版预处理：拆分首部用软换行 <w:br/> 合并的 Abstract 与 Keywords（如 PAP_格式.docx P2）
  function splitSoftBreakFrontMatterParagraphs(xmlDoc, body) {
    const topPs = [];
    for (let i = 0; i < body.childNodes.length && topPs.length < 10; i++) {
      const n = body.childNodes[i];
      if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") topPs.push(n);
    }
    const splitMap = new Map();
    for (const pEl of topPs) {
      const fullTxt = getParagraphText(pEl).trim();
      if (!/^(?:\[|【)?\s*Abstract\b/i.test(fullTxt) || !/\bKeywords?\b/i.test(fullTxt)) continue;
      const brs = pEl.getElementsByTagNameNS(W_NS, "br");
      let hasSoftBr = false;
      for (let bi = 0; bi < brs.length; bi++) {
        const bType = brs[bi].getAttributeNS(W_NS, "type") || brs[bi].getAttribute("w:type") || "";
        if (bType !== "page" && bType !== "column") {
          hasSoftBr = true;
          break;
        }
      }
      if (!hasSoftBr) continue;

      const pPr = wFirst(pEl, "pPr");
      const segments = [[]];
      for (let ci = 0; ci < pEl.childNodes.length; ci++) {
        const child = pEl.childNodes[ci];
        if (child === pPr) continue;
        if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "r") {
          const rPr = wFirst(child, "rPr");
          let curRun = null;
          for (let ri = 0; ri < child.childNodes.length; ri++) {
            const rc = child.childNodes[ri];
            if (rc.nodeType === 1 && rc.namespaceURI === W_NS && rc.localName === "rPr") continue;
            if (rc.nodeType === 1 && rc.namespaceURI === W_NS && rc.localName === "br") {
              const bType = rc.getAttributeNS(W_NS, "type") || rc.getAttribute("w:type") || "";
              if (bType !== "page" && bType !== "column") {
                curRun = null;
                segments.push([]);
                continue;
              }
            }
            if (!curRun) {
              curRun = wEl(xmlDoc, "r");
              if (rPr) curRun.appendChild(rPr.cloneNode(true));
              segments[segments.length - 1].push(curRun);
            }
            curRun.appendChild(rc.cloneNode(true));
          }
        } else {
          segments[segments.length - 1].push(child.cloneNode(true));
        }
      }
      const nonEmptySegs = segments.filter((seg) =>
        seg.some((node) => {
          const ts = node.getElementsByTagNameNS ? node.getElementsByTagNameNS(W_NS, "t") : [];
          for (let ti = 0; ti < ts.length; ti++) {
            if ((ts[ti].textContent || "").trim()) return true;
          }
          return false;
        })
      );
      if (nonEmptySegs.length <= 1) continue;
      // 仅在某后续段以 Keywords 开头时才执行拆分
      if (!nonEmptySegs.slice(1).some((seg) => {
        const st = seg.map((n) => (n.textContent || "")).join("").trim();
        return /^(?:\[|【)?\s*Keywords?\b/i.test(st);
      })) {
        continue;
      }

      const created = [];
      for (let si = 0; si < nonEmptySegs.length; si++) {
        const np = wEl(xmlDoc, "p");
        if (pPr) {
          const pPrClone = pPr.cloneNode(true);
          const sectInP = wFirst(pPrClone, "sectPr");
          if (sectInP && si < nonEmptySegs.length - 1) pPrClone.removeChild(sectInP);
          np.appendChild(pPrClone);
        }
        for (const node of nonEmptySegs[si]) np.appendChild(node);
        body.insertBefore(np, pEl);
        created.push(np);
      }
      body.removeChild(pEl);
      splitMap.set(pEl, created[0]);
    }
    return splitMap;
  }

  // 注册 footer XML 到 [Content_Types].xml 与 word/_rels/document.xml.rels，返回 rId
  async function registerFooterPart(zip, xmlDoc, partName, xmlContent) {
    if (!xmlDoc.documentElement.getAttribute("xmlns:r")) {
      xmlDoc.documentElement.setAttribute("xmlns:r", R_NS);
    }
    zip.file(partName, xmlContent);

    const ctDoc = parseXml(await zip.file("[Content_Types].xml").async("string"));
    const absPart = `/${partName}`;
    const overrides = ctDoc.getElementsByTagNameNS(CT_NS, "Override");
    let hasCt = false;
    for (let i = 0; i < overrides.length; i++) {
      if (overrides[i].getAttribute("PartName") === absPart) {
        hasCt = true;
        break;
      }
    }
    if (!hasCt) {
      const ov = ctDoc.createElementNS(CT_NS, "Override");
      ov.setAttribute("PartName", absPart);
      ov.setAttribute("ContentType", FOOTER_CONTENT_TYPE);
      ctDoc.documentElement.appendChild(ov);
      zip.file("[Content_Types].xml", serializeXml(ctDoc));
    }

    const relPath = "word/_rels/document.xml.rels";
    const relDoc = parseXml(await zip.file(relPath).async("string"));
    const targetFile = partName.replace(/^word\//, "");
    const rels = relDoc.getElementsByTagNameNS(REL_NS, "Relationship");
    const usedIds = new Set();
    for (let i = 0; i < rels.length; i++) {
      usedIds.add(rels[i].getAttribute("Id"));
      if (
        rels[i].getAttribute("Type") === FOOTER_REL_TYPE &&
        rels[i].getAttribute("Target") === targetFile
      ) {
        return rels[i].getAttribute("Id");
      }
    }
    let ridNum = 1;
    while (usedIds.has(`rId${ridNum}`)) ridNum++;
    const rid = `rId${ridNum}`;
    const rel = relDoc.createElementNS(REL_NS, "Relationship");
    rel.setAttribute("Id", rid);
    rel.setAttribute("Type", FOOTER_REL_TYPE);
    rel.setAttribute("Target", targetFile);
    relDoc.documentElement.appendChild(rel);
    zip.file(relPath, serializeXml(relDoc));
    return rid;
  }

  // 创建英文版首页专属页脚（单位/通信作者/ORCID，8 pt Arial，顶部细线）以彻底避免 Section 1 脚注触发 Word 强制断页
  async function writeEnFirstPageFooter(zip, xmlDoc, linesWithMeta, spec, revIdObj, author, dateIso) {
    const ftrDoc = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}" xmlns:r="${R_NS}"></w:ftr>`
    );
    const szPt = spec.footnoteSizePt || 8;
    const ascFont = spec.headingAsciiFont || "Arial";
    linesWithMeta.forEach((entry, idx) => {
      const p = wEl(ftrDoc, "p");
      setParaStyle(ftrDoc, p, { jc: "left", lineSpacing: 210, firstLineTwips: 0 });
      const pPr = getOrCreateChild(ftrDoc, p, "pPr", true);
      if (idx === 0) {
        const pBdr = wEl(ftrDoc, "pBdr");
        const top = wEl(ftrDoc, "top");
        top.setAttributeNS(W_NS, "w:val", "single");
        top.setAttributeNS(W_NS, "w:sz", "4");
        top.setAttributeNS(W_NS, "w:space", "4");
        top.setAttributeNS(W_NS, "w:color", "666666");
        pBdr.appendChild(top);
        pPr.appendChild(pBdr);
      }
      sortChildrenByOrder(pPr, PPR_ORDER);

      const r = wEl(ftrDoc, "r");
      const rPr = wEl(ftrDoc, "rPr");
      setRunStyle(ftrDoc, rPr, {
        asciiFont: ascFont,
        eastAsiaFont: "宋体",
        sizePt: szPt
      }, /✉/.test(entry.text));
      r.appendChild(rPr);
      const t = wEl(ftrDoc, "t");
      t.setAttributeNS(XML_NS, "xml:space", "preserve");
      t.textContent = entry.text;
      r.appendChild(t);

      if (entry.isIns) {
        const ins = wEl(ftrDoc, "ins");
        ins.setAttributeNS(W_NS, "w:id", String(revIdObj.value++));
        ins.setAttributeNS(W_NS, "w:author", author);
        ins.setAttributeNS(W_NS, "w:date", dateIso);
        ins.appendChild(r);
        p.appendChild(ins);
      } else {
        p.appendChild(r);
      }
      ftrDoc.documentElement.appendChild(p);
    });
    return registerFooterPart(zip, xmlDoc, "word/footer_cmc_first.xml", serializeXml(ftrDoc));
  }

  // 创建空默认页脚，确保 Section 2（第 2 页起）显式断开与 Section 1 首页页脚的关联
  async function ensureEmptyDefaultFooter(zip, xmlDoc) {
    const ftrDoc = parseXml(
      `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:ftr xmlns:w="${W_NS}" xmlns:r="${R_NS}"><w:p/></w:ftr>`
    );
    return registerFooterPart(zip, xmlDoc, "word/footer_cmc_default.xml", serializeXml(ftrDoc));
  }

  const EN_BACK_SPLIT_RE = /(Notes|Funding|Ethical\s+approval|Author\s+contributions?|Declaration\s+of\s+generative\s+AI(?:\s+and\s+AI-assisted\s+technologies\s+in\s+the\s+writing\s+process)?|Conflicts?\s+of\s+interest|Acknowledgments?|References?)/i;

  function splitSoftBreakBackMatterParagraphs(xmlDoc, body) {
    const topPs = [];
    for (let i = 0; i < body.childNodes.length; i++) {
      const n = body.childNodes[i];
      if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") topPs.push(n);
    }
    const splitMap = new Map();
    for (const pEl of topPs) {
      const brs = pEl.getElementsByTagNameNS(W_NS, "br");
      let hasSoftBr = false;
      for (let bi = 0; bi < brs.length; bi++) {
        const bType = brs[bi].getAttributeNS(W_NS, "type") || brs[bi].getAttribute("w:type") || "";
        if (bType !== "page" && bType !== "column") {
          hasSoftBr = true;
          break;
        }
      }
      if (!hasSoftBr) continue;
      const fullTxt = getParagraphText(pEl);
      if (!EN_BACK_SPLIT_RE.test(fullTxt)) continue;

      // 将段落内的直接子节点按软换行 <w:br/> 拆分为多个独立段落片段
      const pPr = wFirst(pEl, "pPr");
      const segments = [[]];
      for (let ci = 0; ci < pEl.childNodes.length; ci++) {
        const child = pEl.childNodes[ci];
        if (child === pPr) continue;
        if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "r") {
          const rPr = wFirst(child, "rPr");
          let curRun = null;
          for (let ri = 0; ri < child.childNodes.length; ri++) {
            const rc = child.childNodes[ri];
            if (rc.nodeType === 1 && rc.namespaceURI === W_NS && rc.localName === "rPr") continue;
            if (rc.nodeType === 1 && rc.namespaceURI === W_NS && rc.localName === "br") {
              const bType = rc.getAttributeNS(W_NS, "type") || rc.getAttribute("w:type") || "";
              if (bType !== "page" && bType !== "column") {
                curRun = null;
                segments.push([]);
                continue;
              }
            }
            if (!curRun) {
              curRun = wEl(xmlDoc, "r");
              if (rPr) curRun.appendChild(rPr.cloneNode(true));
              segments[segments.length - 1].push(curRun);
            }
            curRun.appendChild(rc.cloneNode(true));
          }
        } else {
          segments[segments.length - 1].push(child.cloneNode(true));
        }
      }
      const nonEmptySegs = segments.filter((seg) =>
        seg.some((node) => {
          const ts = node.getElementsByTagNameNS ? node.getElementsByTagNameNS(W_NS, "t") : [];
          for (let ti = 0; ti < ts.length; ti++) {
            if ((ts[ti].textContent || "").trim()) return true;
          }
          return false;
        })
      );
      if (nonEmptySegs.length <= 1) continue;

      const created = [];
      for (let si = 0; si < nonEmptySegs.length; si++) {
        const np = wEl(xmlDoc, "p");
        if (pPr) {
          const pPrClone = pPr.cloneNode(true);
          const sectInP = wFirst(pPrClone, "sectPr");
          if (sectInP && si < nonEmptySegs.length - 1) pPrClone.removeChild(sectInP);
          np.appendChild(pPrClone);
        }
        for (const node of nonEmptySegs[si]) np.appendChild(node);
        body.insertBefore(np, pEl);
        created.push(np);
      }
      body.removeChild(pEl);
      splitMap.set(pEl, created[0]);
    }
    return splitMap;
  }

  function isRefOrSpecialRun(r) {
    return (
      r.getElementsByTagNameNS(W_NS, "footnoteReference").length > 0 ||
      r.getElementsByTagNameNS(W_NS, "endnoteReference").length > 0 ||
      r.getElementsByTagNameNS(W_NS, "commentReference").length > 0
    );
  }

  function isInsideDelNode(node, stopEl) {
    let cur = node.parentNode;
    while (cur && cur !== stopEl) {
      if (cur.nodeType === 1 && cur.namespaceURI === W_NS && cur.localName === "del") return true;
      cur = cur.parentNode;
    }
    return false;
  }

  function splitRunAtOffset(xmlDoc, rEl, offset) {
    const tNodes = rEl.getElementsByTagNameNS(W_NS, "t");
    if (tNodes.length !== 1) return null;
    const text = tNodes[0].textContent || "";
    if (offset <= 0 || offset >= text.length) return null;
    const headTxt = text.slice(0, offset);
    const tailTxt = text.slice(offset);
    tNodes[0].setAttributeNS(XML_NS, "xml:space", "preserve");
    tNodes[0].textContent = headTxt;

    const r2 = wEl(xmlDoc, "r");
    const rPr = wFirst(rEl, "rPr");
    if (rPr) r2.appendChild(rPr.cloneNode(true));
    const t2 = wEl(xmlDoc, "t");
    t2.setAttributeNS(XML_NS, "xml:space", "preserve");
    t2.textContent = tailTxt;
    r2.appendChild(t2);
    if (rEl.nextSibling) rEl.parentNode.insertBefore(r2, rEl.nextSibling);
    else rEl.parentNode.appendChild(r2);
    return r2;
  }

  // 对中文 Word 样稿中的“摘要：/关键词：/【Abstract】/【Keywords】”做前导标签局部加粗（支持单 run 自动拆分）
  function applyZhLabelPrefixRuns(xmlDoc, pEl, baseRunOpts, labelSizePt, prefixRegex) {
    const visText = getParagraphText(pEl);
    const m = visText.match(prefixRegex);
    const labelLen = m ? m[0].length : 0;

    if (labelLen > 0) {
      const initRuns = [];
      const nl = pEl.getElementsByTagNameNS(W_NS, "r");
      for (let i = 0; i < nl.length; i++) initRuns.push(nl[i]);
      let visPos = 0;
      for (const r of initRuns) {
        if (isRefOrSpecialRun(r) || isInsideDelNode(r, pEl)) continue;
        const tNodes = r.getElementsByTagNameNS(W_NS, "t");
        let rt = "";
        for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
        if (!rt) continue;
        if (visPos < labelLen && visPos + rt.length > labelLen) {
          splitRunAtOffset(xmlDoc, r, labelLen - visPos);
          break;
        }
        visPos += rt.length;
      }
    }

    const finalRuns = [];
    const nl2 = pEl.getElementsByTagNameNS(W_NS, "r");
    for (let i = 0; i < nl2.length; i++) finalRuns.push(nl2[i]);
    let visPos = 0;
    for (const r of finalRuns) {
      if (isRefOrSpecialRun(r)) continue;
      const rPr = getOrCreateChild(xmlDoc, r, "rPr", true);
      if (isInsideDelNode(r, pEl)) {
        setRunStyle(xmlDoc, rPr, { ...baseRunOpts, bold: false }, isSymbolOrEmojiRun(r));
        continue;
      }
      const tNodes = r.getElementsByTagNameNS(W_NS, "t");
      let rt = "";
      for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
      const isPrefix = labelLen > 0 && visPos < labelLen;
      const opts = isPrefix
        ? { ...baseRunOpts, sizePt: labelSizePt || baseRunOpts.sizePt, bold: true }
        : { ...baseRunOpts, bold: false };
      setRunStyle(xmlDoc, rPr, opts, isSymbolOrEmojiRun(r));
      visPos += rt.length;
    }
  }

  // 对“中图分类号：… 文献标识码：… 文章编号：…”行中的标签局部加粗（其余保持 10 pt 常规）
  function applyZhMetaLabelRuns(xmlDoc, pEl, baseRunOpts) {
    const labelRe = /(中图分类号\s*[：:]?|文献标[识志]码\s*[：:]?|文章编号\s*[：:]?)/g;
    const visText = getParagraphText(pEl);
    const ranges = [];
    let mm;
    while ((mm = labelRe.exec(visText)) !== null) {
      ranges.push([mm.index, mm.index + mm[0].length]);
    }
    if (!ranges.length) {
      const nl = pEl.getElementsByTagNameNS(W_NS, "r");
      for (let i = 0; i < nl.length; i++) {
        if (isRefOrSpecialRun(nl[i])) continue;
        setRunStyle(xmlDoc, getOrCreateChild(xmlDoc, nl[i], "rPr", true), { ...baseRunOpts, bold: false }, isSymbolOrEmojiRun(nl[i]));
      }
      return;
    }
    // 收集边界切点并拆分跨越边界的 run
    const cuts = [];
    for (const [s, e] of ranges) {
      cuts.push(s, e);
    }
    const sortedCuts = Array.from(new Set(cuts)).filter((c) => c > 0).sort((a, b) => a - b);
    for (const cut of sortedCuts) {
      const nl = pEl.getElementsByTagNameNS(W_NS, "r");
      let visPos = 0;
      for (let i = 0; i < nl.length; i++) {
        const r = nl[i];
        if (isRefOrSpecialRun(r) || isInsideDelNode(r, pEl)) continue;
        const tNodes = r.getElementsByTagNameNS(W_NS, "t");
        let rt = "";
        for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
        if (!rt) continue;
        if (visPos < cut && visPos + rt.length > cut) {
          splitRunAtOffset(xmlDoc, r, cut - visPos);
          break;
        }
        visPos += rt.length;
      }
    }
    const finalRuns = pEl.getElementsByTagNameNS(W_NS, "r");
    let visPos = 0;
    for (let i = 0; i < finalRuns.length; i++) {
      const r = finalRuns[i];
      if (isRefOrSpecialRun(r)) continue;
      const rPr = getOrCreateChild(xmlDoc, r, "rPr", true);
      if (isInsideDelNode(r, pEl)) {
        setRunStyle(xmlDoc, rPr, { ...baseRunOpts, bold: false }, isSymbolOrEmojiRun(r));
        continue;
      }
      const tNodes = r.getElementsByTagNameNS(W_NS, "t");
      let rt = "";
      for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
      const isLbl = rt.trim().length > 0 && ranges.some(([s, e]) => visPos >= s && visPos < e);
      setRunStyle(xmlDoc, rPr, { ...baseRunOpts, bold: isLbl }, isSymbolOrEmojiRun(r));
      visPos += rt.length;
    }
  }

  function isTableHeaderRowPara(pEl) {
    let cur = pEl.parentNode;
    while (cur && !(cur.nodeType === 1 && cur.namespaceURI === W_NS && cur.localName === "tr")) {
      cur = cur.parentNode;
    }
    if (!cur || !cur.parentNode) return false;
    const rows = wChildren(cur.parentNode, "tr");
    return rows.length > 0 && rows[0] === cur;
  }

  async function buildRevisedDocx(arrayBuffer, edition, issues, options) {
    const zip = await JSZip.loadAsync(arrayBuffer);
    const numberingMap = await parseNumberingMap(zip);
    const xmlStr = await zip.file("word/document.xml").async("string");
    const xmlDoc = parseXml(xmlStr);
    const body = wFirst(xmlDoc.documentElement, "body");
    let paragraphs = [];
    const allPInit = body.getElementsByTagNameNS(W_NS, "p");
    for (let i = 0; i < allPInit.length; i++) paragraphs.push(allPInit[i]);

    const active = issues.filter((it) => it.enabled);
    const revByEl = new Map();
    const comByEl = new Map();
    for (const it of active) {
      if (it.target === "footnote" || it.target === "endnote") continue;
      const targetEl = paragraphs[it.paraIdx];
      if (!targetEl) continue;
      if (it.action === "revise" && it.start !== null && it.end !== null) {
        if (!revByEl.has(targetEl)) revByEl.set(targetEl, []);
        revByEl.get(targetEl).push(it);
      } else if (options.comments) {
        if (!comByEl.has(targetEl)) comByEl.set(targetEl, []);
        comByEl.get(targetEl).push(it);
      }
    }

    // 英文版预处理：拆分首部合并的 Abstract\nKeywords 与文末用软换行 <w:br/> 合并在一起的声明小标题
    if (options.format && edition === "en") {
      const frontSplitMap = splitSoftBreakFrontMatterParagraphs(xmlDoc, body);
      const backSplitMap = splitSoftBreakBackMatterParagraphs(xmlDoc, body);
      const remapAll = (m) => {
        for (const [oldEl, newFirst] of m.entries()) {
          if (revByEl.has(oldEl)) {
            revByEl.set(newFirst, revByEl.get(oldEl));
            revByEl.delete(oldEl);
          }
          if (comByEl.has(oldEl)) {
            comByEl.set(newFirst, comByEl.get(oldEl));
            comByEl.delete(oldEl);
          }
        }
      };
      remapAll(frontSplitMap);
      remapAll(backSplitMap);
      if (frontSplitMap.size > 0 || backSplitMap.size > 0) {
        paragraphs = [];
        const allPAfter = body.getElementsByTagNameNS(W_NS, "p");
        for (let i = 0; i < allPAfter.length; i++) paragraphs.push(allPAfter[i]);
      }
    }

    const rules = root.CMC_RULES;
    const spec = rules.SPECS[edition];
    const author = edition === "zh" ? "中医药文化排版校对" : "CMC Typesetter";
    const dateIso = new Date().toISOString().replace(/\.\d{3}Z$/, "Z");
    const revIdObj = { value: 100 };
    let commentId = 1;
    const commentStore = [];
    const suppressedAutoLabels = new Set();

    // 判断中文稿件是否为学术论文（避免误将短公文/通知套用论文模板与声明）
    let zhIsAcademic = true;
    let movedEnAbstractAnchor = null;
    if (edition === "zh") {
      const bodyTexts = paragraphs.map((p) => getParagraphText(p));
      const fnXmlTxt = zip.file("word/footnotes.xml") ? await extractXmlText(zip, "word/footnotes.xml") : "";
      const enXmlTxt = zip.file("word/endnotes.xml") ? await extractXmlText(zip, "word/endnotes.xml") : "";
      const ftrPaths = Object.keys(zip.files).filter((p) => /^word\/footer[^/]*\.xml$/i.test(p));
      const ftrTxt = (await Promise.all(ftrPaths.map((fp) => extractXmlText(zip, fp)))).join("\n");
      zhIsAcademic = isAcademicZhDocument(bodyTexts, { footnotes: fnXmlTxt, endnotes: enXmlTxt, footers: ftrTxt });

      // 前置搬移误放到文末的英文题目/作者/单位/【Abstract】/【Keywords】到中文摘要后，再进行排版分类
      if (options.format && zhIsAcademic) {
        movedEnAbstractAnchor = moveMisplacedZhEnglishAbstractToFront(xmlDoc, body);
        if (movedEnAbstractAnchor) {
          paragraphs = [];
          const allPMoved = body.getElementsByTagNameNS(W_NS, "p");
          for (let i = 0; i < allPMoved.length; i++) paragraphs.push(allPMoved[i]);
        }
      }
    }

    // 1. 套用版式（Word 编校标准版式：字体/字号/行距/对齐/三线表）
    if (options.format) {
      const zhCtx = {
        seenZhTitle: false,
        seenZhAuthor: false,
        seenZhAbstract: false,
        seenEnAbstract: false,
        expectZhAbstractBody: false,
        expectZhKeywordsBody: false,
        expectEnAbstractBody: false,
        expectEnKeywordsBody: false,
        inBody: false,
        inBackDecl: false,
        inRefs: false,
        isAcademic: zhIsAcademic
      };
      const enCtx = {
        seenEnTitle: false,
        seenZhTitle: false,
        seenAbstract: false,
        expectAbstractBody: false,
        inBody: false,
        afterHeading: false,
        inNotes: false,
        inBackDecl: false,
        inRefs: false
      };
      let enAuthorPara = null;
      let enAbstractPara = null;
      let enKeywordsPara = null;
      let enFirstH1Idx = -1;

      paragraphs.forEach((pEl, pIdx) => {
        // 表格单元格内文字保持紧凑，不套用正文行距或首行缩进（中英文表头行均加粗）
        if (isInsideTableCell(pEl)) {
          const isHdrRow = isTableHeaderRowPara(pEl);
          const cellFont = spec.asciiFont;
          const cellSize = spec.tableCellSizePt || 10.5;
          const cellRunOpts = {
            asciiFont: cellFont,
            eastAsiaFont: "宋体",
            sizePt: cellSize,
            color: edition === "en" ? "000000" : undefined,
            bold: isHdrRow
          };
          const cellPPr = getOrCreateChild(xmlDoc, pEl, "pPr", true);
          setRunStyle(xmlDoc, getOrCreateChild(xmlDoc, cellPPr, "rPr", false), cellRunOpts, false);
          sortChildrenByOrder(cellPPr, PPR_ORDER);
          const runs = wChildren(pEl, "r");
          for (const r of runs) {
            const rPr = getOrCreateChild(xmlDoc, r, "rPr", true);
            setRunStyle(xmlDoc, rPr, cellRunOpts);
          }
          setParaStyle(xmlDoc, pEl, {
            lineSpacing: 240,
            firstLineTwips: edition === "en" ? 0 : undefined,
            firstLineChars: edition === "en" ? undefined : 0
          });
          return;
        }

        const text = getParagraphText(pEl).trim();
        if (!text) return;

        let runOpts = {
          asciiFont: spec.asciiFont,
          eastAsiaFont: spec.bodyEastAsia,
          sizePt: spec.bodySizePt
        };

        let customRunsApplied = false;
        if (edition === "zh") {
          const role = classifyZhParagraph(text, zhCtx, pEl, numberingMap);
          if (!zhIsAcademic) {
            // 非学术短文/公文通知（如《新版投稿系统启用通知》）：保留原有对齐与列表层级，仅统一清晰宋体版式
            if (role === "zh_title") {
              runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: 16, bold: true };
              setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, lineSpacing: 360 });
            } else {
              const pPrOrig = wFirst(pEl, "pPr");
              const hasNumPr = Boolean(pPrOrig && wFirst(pPrOrig, "numPr"));
              const rawText = getParagraphText(pEl);
              const isSalutationOrList = hasNumPr || /：\s*$/.test(text) || /^\s{6,}/.test(rawText);
              const existingJcEl = pPrOrig ? wFirst(pPrOrig, "jc") : null;
              const existingJc = existingJcEl
                ? existingJcEl.getAttributeNS(W_NS, "val") || existingJcEl.getAttribute("w:val")
                : null;
              runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: 12, bold: false };
              setParaStyle(xmlDoc, pEl, {
                jc: existingJc || (isSalutationOrList ? "left" : "both"),
                firstLineChars: isSalutationOrList ? 0 : 200,
                sizePt: 12,
                lineSpacing: 360
              });
            }
          } else {
            if (role === "zh_abstract") zhCtx.seenZhAbstract = true;
            if (role === "en_abstract" || role === "en_keywords") {
              zhCtx.seenEnAbstract = true;
              zhCtx.inBackDecl = false;
              zhCtx.inRefs = false;
            }
            if (role === "h1") {
              zhCtx.inBody = true;
              zhCtx.inBackDecl = false;
            }
            if (role === "back_heading" && /^参考文献/.test(text)) {
              zhCtx.inRefs = true;
              zhCtx.inBackDecl = false;
            } else if (role === "back_heading" && /(?:作者贡献|生成式人工智能|GenAI)/i.test(text)) {
              zhCtx.inBackDecl = true;
              zhCtx.inRefs = false;
            } else if (role === "back_heading") {
              zhCtx.inRefs = false;
              zhCtx.inBackDecl = false;
            }

            switch (role) {
              case "zh_title":
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: spec.zhTitleEastAsia || "宋体",
                  sizePt: spec.zhTitleSizePt || 22,
                  bold: true
                };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, lineSpacing: 360 });
                break;
              case "zh_author":
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: spec.zhAuthorEastAsia || "黑体",
                  sizePt: spec.zhAuthorSizePt || 12,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, spaceBefore: 156, lineSpacing: 300 });
                break;
              case "zh_affil":
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: "宋体",
                  sizePt: spec.zhAffilSizePt || 12,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, spaceAfter: 80, lineSpacing: 278 });
                break;
              case "zh_abstract": {
                const absSz = spec.zhAbstractSizePt || 10;
                const absLblSz = spec.zhAbstractLabelSizePt || 10;
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: spec.zhAbstractEastAsia || "宋体",
                  sizePt: absSz,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "both", firstLineChars: 200, sizePt: absSz, lineSpacing: spec.bodyLineSpacing || 360 });
                applyZhLabelPrefixRuns(
                  xmlDoc,
                  pEl,
                  runOpts,
                  absLblSz,
                  /^\s*(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要)\s*(?:\]|】)?\s*[：:.;,、]?/
                );
                customRunsApplied = true;
                break;
              }
              case "zh_keywords": {
                const kwSz = spec.zhMetaSizePt || 10;
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: "宋体",
                  sizePt: kwSz,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "both", firstLineChars: 200, sizePt: kwSz, lineSpacing: spec.bodyLineSpacing || 360 });
                applyZhLabelPrefixRuns(
                  xmlDoc,
                  pEl,
                  runOpts,
                  kwSz,
                  /^\s*(?:\[|【)?\s*关\s*键\s*词\s*(?:\]|】)?\s*[：:.;,、]?/
                );
                customRunsApplied = true;
                break;
              }
              case "meta_line": {
                const metaSz = spec.zhMetaSizePt || 10;
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: "宋体",
                  sizePt: metaSz,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "both", firstLineChars: 200, sizePt: metaSz, lineSpacing: 240 });
                applyZhMetaLabelRuns(xmlDoc, pEl, runOpts);
                customRunsApplied = true;
                break;
              }
              case "en_title":
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enTitleSizePt || 17, bold: true };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, spaceBefore: 180, spaceAfter: 80, lineSpacing: 280 });
                break;
              case "en_author":
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAuthorSizePt || 12, bold: false };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, spaceBefore: 156, lineSpacing: 280 });
                break;
              case "en_affil":
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAffilSizePt || 10.5, bold: false };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, lineSpacing: 240 });
                break;
              case "en_abstract": {
                const eAbsSz = spec.enAbstractSizePt || 10;
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: eAbsSz, bold: false };
                setParaStyle(xmlDoc, pEl, { jc: "both", firstLineChars: 200, sizePt: eAbsSz, lineSpacing: spec.bodyLineSpacing || 360 });
                applyZhLabelPrefixRuns(
                  xmlDoc,
                  pEl,
                  runOpts,
                  eAbsSz,
                  /^\s*(?:【Abstract】|\[Abstract\]|Abstract\s*[：:.]?|英文摘要\s*[：:.]?)\s*/i
                );
                customRunsApplied = true;
                break;
              }
              case "en_keywords": {
                const eKwSz = spec.enAbstractSizePt || 10;
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: eKwSz, bold: false };
                setParaStyle(xmlDoc, pEl, { jc: "both", firstLineChars: 200, sizePt: eKwSz, lineSpacing: spec.bodyLineSpacing || 360, spaceAfter: 240 });
                applyZhLabelPrefixRuns(
                  xmlDoc,
                  pEl,
                  runOpts,
                  eKwSz,
                  /^\s*(?:【Keywords?】|\[Keywords?\]|Keywords?\s*[：:.]?|英文关键词\s*[：:.]?)\s*/i
                );
                customRunsApplied = true;
                break;
              }
              case "h1":
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: spec.h1EastAsia || "黑体", sizePt: spec.h1SizePt || 12, bold: true };
                setParaStyle(xmlDoc, pEl, { jc: "left", firstLineChars: 0, spaceBefore: 120, spaceAfter: 120, lineSpacing: 288, keepNext: true });
                break;
              case "h2":
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: spec.h2EastAsia || "楷体", sizePt: spec.h2SizePt || 10.5, bold: true };
                setParaStyle(xmlDoc, pEl, { jc: "left", firstLineChars: 0, spaceBefore: 120, spaceAfter: 120, lineSpacing: 240, keepNext: true });
                break;
              case "h3":
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: spec.h3EastAsia || "宋体", sizePt: spec.h3SizePt || 10.5, bold: false };
                setParaStyle(xmlDoc, pEl, { jc: "left", firstLineChars: 200, sizePt: spec.h3SizePt || 10.5, lineSpacing: spec.bodyLineSpacing || 360, keepNext: true });
                break;
              case "back_heading": {
                const isRefH = /^参考文献/.test(text);
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: isRefH ? "黑体" : (spec.backHeadingEastAsia || "黑体"),
                  sizePt: isRefH ? (spec.refHeadingSizePt || 12) : (spec.backHeadingSizePt || 12),
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "left", firstLineChars: 0, spaceBefore: 120, spaceAfter: 40, lineSpacing: 240, keepNext: true });
                break;
              }
              case "table_caption":
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: spec.tableCaptionEastAsia || "宋体",
                  sizePt: spec.captionSizePt || 10.5,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, spaceBefore: 156, spaceAfter: 120, lineSpacing: 240, keepNext: true });
                break;
              case "figure_caption":
                runOpts = {
                  asciiFont: spec.asciiFont,
                  eastAsiaFont: spec.figureCaptionEastAsia || "楷体",
                  sizePt: spec.captionSizePt || 10.5,
                  bold: false
                };
                setParaStyle(xmlDoc, pEl, { jc: "center", firstLineChars: 0, spaceBefore: 80, spaceAfter: 156, lineSpacing: 240 });
                break;
              default:
                if (zhCtx.inRefs) {
                  runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.refSizePt || 10.5, bold: false };
                  setParaStyle(xmlDoc, pEl, { lineSpacing: 240, jc: "both", firstLineChars: 0 });
                } else if (zhCtx.inBackDecl) {
                  // 作者贡献度声明 与 生成式人工智能使用说明 正文字体字号与首行缩进严格一致（宋体 10.5 pt 常规，首行缩进 2 字符）
                  const declSz = spec.backBodySizePt || 10.5;
                  runOpts = {
                    asciiFont: spec.asciiFont,
                    eastAsiaFont: spec.backBodyEastAsia || "宋体",
                    sizePt: declSz,
                    bold: false
                  };
                  setParaStyle(xmlDoc, pEl, { lineSpacing: 240, jc: "both", firstLineChars: 200, sizePt: declSz });
                } else {
                  const isOnlyImg =
                    pEl.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
                    pEl.getElementsByTagNameNS(W_NS, "pict").length > 0;
                  runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.bodySizePt || 10.5, bold: false };
                  setParaStyle(xmlDoc, pEl, {
                    lineSpacing: spec.bodyLineSpacing || 360,
                    jc: isOnlyImg && !text ? "center" : "both",
                    firstLineChars: isOnlyImg && !text ? 0 : 200,
                    sizePt: spec.bodySizePt || 10.5
                  });
                }
                break;
            }
          }
        } else {
          // 英文版（严格按 12 页已出版样刊 PDF 标准格式）
          const role = classifyEnParagraph(text, enCtx);
          if (role === "en_author" && !enAuthorPara) enAuthorPara = pEl;
          if (role === "en_abstract") {
            enCtx.seenAbstract = true;
            if (!enAbstractPara) enAbstractPara = pEl;
          }
          if (role === "en_keywords") {
            enCtx.seenAbstract = true;
            if (enFirstH1Idx === -1) enKeywordsPara = pEl;
          }
          if (role === "h1") {
            enCtx.inBody = true;
            enCtx.afterHeading = true;
            enCtx.inNotes = false;
            enCtx.inBackDecl = false;
            if (enFirstH1Idx === -1) enFirstH1Idx = pIdx;
          } else if (role === "h2" || role === "h3") {
            enCtx.afterHeading = true;
          } else if (role === "en_notes_heading") {
            enCtx.inNotes = true;
            enCtx.inBackDecl = false;
            enCtx.inRefs = false;
            enCtx.afterHeading = true;
          } else if (role === "en_back_heading") {
            enCtx.inNotes = false;
            enCtx.afterHeading = true;
            if (/^References?/i.test(text)) {
              enCtx.inRefs = true;
              enCtx.inBackDecl = false;
            } else {
              enCtx.inRefs = false;
              enCtx.inBackDecl = true;
            }
          }

          switch (role) {
            case "en_title":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.titleSizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, { jc: "center", firstLineTwips: 0, lineSpacing: 360, spaceAfter: 120, clearShading: true });
              break;
            case "zh_subtitle":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.zhSubtitleSizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, { jc: "center", firstLineTwips: 0, lineSpacing: 360, spaceAfter: 120, clearShading: true });
              break;
            case "en_author":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.authorSizePt,
                bold: false,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, { jc: "center", firstLineTwips: 0, lineSpacing: 360, spaceAfter: 40, clearShading: true });
              break;
            case "en_affil":
            case "en_author_meta":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.affilSizePt,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, { jc: "left", firstLineTwips: 0, lineSpacing: 360, clearShading: true });
              break;
            case "en_abstract":
            case "en_keywords":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.abstractSizePt,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "both",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 120,
                spaceAfter: 120,
                clearShading: true
              });
              break;
            case "h1":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.h1SizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "left",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 240,
                spaceAfter: 120,
                keepNext: true,
                clearShading: true
              });
              break;
            case "h2":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.h2SizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "left",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 160,
                spaceAfter: 80,
                keepNext: true,
                clearShading: true
              });
              break;
            case "h3":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.h3SizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "left",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 120,
                spaceAfter: 60,
                keepNext: true,
                clearShading: true
              });
              break;
            case "en_notes_heading":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.notesHeadingSizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "left",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 240,
                spaceAfter: 120,
                keepNext: true,
                clearShading: true
              });
              break;
            case "en_back_heading":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.backHeadingSizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "left",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 120,
                spaceAfter: 40,
                keepNext: true,
                clearShading: true
              });
              break;
            case "en_figure_caption":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.captionSizePt,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "both",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 60,
                spaceAfter: 120,
                clearShading: true
              });
              break;
            case "en_table_caption":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.captionSizePt,
                bold: true,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "left",
                firstLineTwips: 0,
                lineSpacing: 360,
                spaceBefore: 120,
                spaceAfter: 60,
                keepNext: true,
                clearShading: true
              });
              break;
            case "en_note_item":
              runOpts = {
                asciiFont: spec.asciiFont,
                eastAsiaFont: "宋体",
                sizePt: spec.noteSizePt,
                color: "000000"
              };
              setParaStyle(xmlDoc, pEl, {
                jc: "both",
                firstLineChars: 200,
                firstLineTwips: spec.noteIndentTwips || 480,
                sizePt: spec.noteSizePt,
                lineSpacing: 360,
                spaceAfter: 60,
                clearShading: true
              });
              break;
            default:
              if (enCtx.inRefs) {
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.refSizePt, color: "000000" };
                setParaStyle(xmlDoc, pEl, {
                  lineSpacing: 300,
                  jc: "both",
                  firstLineTwips: 0,
                  spaceAfter: 120,
                  clearShading: true
                });
              } else if (enCtx.inBackDecl) {
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.backBodySizePt, color: "000000" };
                setParaStyle(xmlDoc, pEl, {
                  lineSpacing: 360,
                  jc: "both",
                  firstLineTwips: 0,
                  spaceAfter: 60,
                  clearShading: true
                });
              } else {
                const isOnlyImg =
                  pEl.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
                  pEl.getElementsByTagNameNS(W_NS, "pict").length > 0;
                runOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.bodySizePt, color: "000000" };
                setParaStyle(xmlDoc, pEl, {
                  lineSpacing: spec.bodyLineSpacing || 360,
                  jc: isOnlyImg ? "center" : "both",
                  firstLineChars: isOnlyImg ? 0 : (spec.bodyIndentChars || 200),
                  firstLineTwips: isOnlyImg ? 0 : (spec.bodyIndentTwips || 480),
                  sizePt: spec.bodySizePt,
                  clearShading: true
                });
                if (!isOnlyImg) enCtx.afterHeading = false;
              }
              break;
          }
        }

        // 同步更新段落标记 pPr/rPr 的字号与字体，避免 Word 光标显示旧字号
        const pPr = getOrCreateChild(xmlDoc, pEl, "pPr", true);
        const pRpr = getOrCreateChild(xmlDoc, pPr, "rPr", false);
        setRunStyle(xmlDoc, pRpr, runOpts, false);
        sortChildrenByOrder(pPr, PPR_ORDER);

        // 更新段落内所有 run（含 hyperlink 内的 run；跳过纯脚注/尾注/批注引用 run；保留 emoji/符号字体）
        if (!customRunsApplied) {
          const runs = pEl.getElementsByTagNameNS(W_NS, "r");
          for (let ri = 0; ri < runs.length; ri++) {
            const r = runs[ri];
            if (isRefOrSpecialRun(r)) {
              continue;
            }
            const rPr = getOrCreateChild(xmlDoc, r, "rPr", true);
            setRunStyle(xmlDoc, rPr, runOpts, isSymbolOrEmojiRun(r));
          }
        }
      });

      const tables = body.getElementsByTagNameNS(W_NS, "tbl");
      for (let i = 0; i < tables.length; i++) {
        applyThreeLineTable(
          xmlDoc,
          tables[i],
          spec.tableTopPt,
          spec.tableMidPt,
          spec.tableBottomPt
        );
      }
      applyPageSetup(xmlDoc, body, spec);

      // 英文版 Word 编校标准版式（参考 clean-LI_Lan_A_LL_v7_guo_副本.docx）：
      // 1) 作者单位 / First and Corresponding author / ORCID 全部保留在首页正文内（不再移入 footnotes.xml）；
      // 2) 若全文/脚注/页脚均缺 ORCID，在 Abstract 前（或作者行后）以原生 <w:ins> 内嵌补入标准格式（TNR 12 pt 黑字）；
      // 3) 移除任何旧版 Keywords 处分节符与空段/硬分页符，统一 A4 单栏 body/sectPr（cols=1，无 w:type）。
      if (edition === "en") {
        const splitAnchor = enKeywordsPara || enAbstractPara;
        const getTopPs = () => {
          const arr = [];
          for (let i = 0; i < body.childNodes.length; i++) {
            const n = body.childNodes[i];
            if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") arr.push(n);
          }
          return arr;
        };

        const topNow = getTopPs();
        const bodyTxtNow = topNow.map(getParagraphText).join("\n");
        const fnXmlEntry = zip.file("word/footnotes.xml");
        const existingFnTxt = fnXmlEntry ? await extractXmlText(zip, "word/footnotes.xml") : "";
        const existingFooterPaths = Object.keys(zip.files).filter((p) => /^word\/footer[^/]*\.xml$/i.test(p));
        const existingFooterTxt = (
          await Promise.all(existingFooterPaths.map((fp) => extractXmlText(zip, fp)))
        ).join("\n");
        const anchorP = enAuthorPara || topNow.find((p) => getParagraphText(p).trim());

        if (!/ORCID/i.test([bodyTxtNow, existingFnTxt, existingFooterTxt].join("\n")) && anchorP) {
          const makeInlineMetaPara = (parts) => {
            const p = wEl(xmlDoc, "p");
            setParaStyle(xmlDoc, p, { jc: "left", firstLineTwips: 0, lineSpacing: 360, clearShading: true });
            const pPr = getOrCreateChild(xmlDoc, p, "pPr", true);
            const pRpr = getOrCreateChild(xmlDoc, pPr, "rPr", false);
            setRunStyle(xmlDoc, pRpr, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: 12, color: "000000" }, false);
            sortChildrenByOrder(pPr, PPR_ORDER);
            for (const part of parts) {
              const rPr = wEl(xmlDoc, "rPr");
              setRunStyle(
                xmlDoc,
                rPr,
                { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: 12, bold: Boolean(part.bold), color: "000000" },
                false
              );
              appendIns(xmlDoc, p, part.text, revIdObj.value++, author, dateIso, rPr);
            }
            return p;
          };

          const existingAuthorMetaP = topNow.find((p) =>
            /^(?:First\s+and\s+Corresponding|First|Corresponding)\s+author\s*[：:]/i.test(getParagraphText(p).trim())
          );
          const toInsert = [];
          let insertRef = enAbstractPara || anchorP.nextSibling;
          if (existingAuthorMetaP) {
            toInsert.push(makeInlineMetaPara([{ text: "ORCID: [0000-0000-0000-0000]" }]));
            insertRef = existingAuthorMetaP.nextSibling;
          } else {
            const hasAffil = /(Department|School|University|College|Institute|Hospital|USA|China)/i.test(
              topNow.slice(0, enAbstractPara ? topNow.indexOf(enAbstractPara) : 5).map(getParagraphText).join(" ")
            );
            if (!hasAffil) {
              toInsert.push(makeInlineMetaPara([{ text: "[Department, Institution, City Postcode, Country]" }]));
            }
            toInsert.push(
              makeInlineMetaPara([
                { text: "First and Corresponding author: ", bold: true },
                { text: "[SURNAME Given], [Title], [E-mail]" }
              ])
            );
            toInsert.push(makeInlineMetaPara([{ text: "ORCID: [0000-0000-0000-0000]" }]));
          }
          for (const node of toInsert) {
            body.insertBefore(node, insertRef);
          }
          suppressedAutoLabels.add("ORCID");
          if (options.comments) {
            addCommentToParagraph(
              xmlDoc,
              toInsert[toInsert.length - 1],
              commentId++,
              "已按英文 Word 编校标准在首页 Abstract 前内嵌补入作者单位/通信作者/ORCID（Times New Roman 12 pt 黑字、1.5 倍行距），请作者据实补全。",
              commentStore
            );
          }
        }

        // 清理任何段落内嵌的旧版 sectPr（确保单栏全文只有一个 body/sectPr，绝无分节断页）
        const allPPrSects = body.getElementsByTagNameNS(W_NS, "pPr");
        for (let si = 0; si < allPPrSects.length; si++) {
          const innerSect = wFirst(allPPrSects[si], "sectPr");
          if (innerSect) allPPrSects[si].removeChild(innerSect);
        }

        // 清理 Keywords/Abstract 与首段正文之间的分页属性、空段与硬分页符
        if (splitAnchor && !isInsideTableCell(splitAnchor)) {
          const kwPpr = getOrCreateChild(xmlDoc, splitAnchor, "pPr", true);
          const oldKn = wFirst(kwPpr, "keepNext");
          if (oldKn) kwPpr.removeChild(oldKn);
          const oldPb = wFirst(kwPpr, "pageBreakBefore");
          if (oldPb) kwPpr.removeChild(oldPb);

          let sib = splitAnchor.nextSibling;
          while (sib) {
            const nextSib = sib.nextSibling;
            if (sib.nodeType === 1 && sib.namespaceURI === W_NS && sib.localName === "p") {
              const sibTxt = getParagraphText(sib).trim();
              const hasImg =
                sib.getElementsByTagNameNS(W_NS, "drawing").length > 0 ||
                sib.getElementsByTagNameNS(W_NS, "pict").length > 0;
              if (!sibTxt && !hasImg) {
                body.removeChild(sib);
                sib = nextSib;
                continue;
              }
              const sibPpr = wFirst(sib, "pPr");
              if (sibPpr) {
                const spb = wFirst(sibPpr, "pageBreakBefore");
                if (spb) sibPpr.removeChild(spb);
              }
              const sBrs = sib.getElementsByTagNameNS(W_NS, "br");
              for (let bi = sBrs.length - 1; bi >= 0; bi--) {
                const bt = sBrs[bi].getAttributeNS(W_NS, "type") || sBrs[bi].getAttribute("w:type") || "";
                if (bt === "page") {
                  const bp = sBrs[bi].parentNode;
                  if (bp) bp.removeChild(sBrs[bi]);
                }
              }
              break;
            }
            sib = nextSib;
          }
        }

        // 确保 body/sectPr 为干净单栏（无 continuous、无 titlePg、cols=1）
        const bodySect = wFirst(body, "sectPr");
        if (bodySect) {
          const bType = wFirst(bodySect, "type");
          if (bType) bodySect.removeChild(bType);
          const bTitlePg = wFirst(bodySect, "titlePg");
          if (bTitlePg) bodySect.removeChild(bTitlePg);
          if (spec.pgSz) {
            const pgSz = getOrCreateChild(xmlDoc, bodySect, "pgSz", false);
            pgSz.setAttributeNS(W_NS, "w:w", String(spec.pgSz.w));
            pgSz.setAttributeNS(W_NS, "w:h", String(spec.pgSz.h));
          }
          if (spec.pgMar) {
            const pgMar = getOrCreateChild(xmlDoc, bodySect, "pgMar", false);
            for (const [k, v] of Object.entries(spec.pgMar)) {
              pgMar.setAttributeNS(W_NS, `w:${k}`, String(v));
            }
          }
          const bCols = getOrCreateChild(xmlDoc, bodySect, "cols", false);
          bCols.setAttributeNS(W_NS, "w:num", "1");
          bCols.setAttributeNS(W_NS, "w:space", "720");
          sortChildrenByOrder(bodySect, SECTPR_ORDER);
        }
      }
    }

    // 2. 分组应用选中的修订（使用元素引用以兼容英文版软换行段落拆分）
    for (const [pEl, list] of revByEl.entries()) {
      if (!pEl || !pEl.parentNode) continue;
      if (hasComplexInline(pEl)) {
        if (options.comments) {
          if (!comByEl.has(pEl)) comByEl.set(pEl, []);
          for (const it of list) comByEl.get(pEl).push(it);
        }
        continue;
      }
      applySpanRevisionsPreservingSpecialRuns(xmlDoc, pEl, list, revIdObj, author, dateIso);
    }

    // 2.5 中文刊结构重排：
    //   (a) 已前置搬移文末英文摘要块（此处补充批注）+ 合并双行孤立前置标签（摘要/关键词/Abstract/Keywords）
    //   (b) 把正文里游离的 [基金项目]/[第一作者]/[通信作者] 移入真正的 Word 首页星号（*）脚注，且绝不夹在两条正文脚注中间
    let movedFootnoteLines = [];
    if (options.format && edition === "zh" && zhIsAcademic) {
      if (movedEnAbstractAnchor && options.comments) {
        addCommentToParagraph(
          xmlDoc,
          movedEnAbstractAnchor,
          commentId++,
          "已将原稿文末的英文题名/作者/单位/【Abstract】/【Keywords】自动移回中文摘要/元数据之后、正文之前。",
          commentStore
        );
      }
      mergeStandaloneZhFrontLabels(xmlDoc, body, spec, revIdObj, author, dateIso, comByEl);

      const topKids = () => {
        const arr = [];
        for (let i = 0; i < body.childNodes.length; i++) {
          const n = body.childNodes[i];
          if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") {
            arr.push(n);
          }
        }
        return arr;
      };

      // (b) 识别正文中游离的简洁 [基金项目]/[第一作者]/[通信作者]，移入首页星号（*）脚注并置于所有脚注最前
      // 严禁把含性别/学历/研究方向/联系方式/邮编/电话且无 ORCID 的冗长作者简介搬进脚注！
      const kidsB = topKids();
      const fnLineRe = /^\s*[［\[]?\s*(基金项目|第一作者|通信作者|通讯作者|作者简介)\s*[］\]]?\s*[：: ]/;
      const fnNodes = [];
      for (const p of kidsB) {
        const t = getParagraphText(p).trim();
        if (!fnLineRe.test(t) || t.length > 400) continue;
        if (VERBOSE_BIO_RE.test(t) && !/ORCID/i.test(t)) continue;
        fnNodes.push(p);
        movedFootnoteLines.push(t.replace(/^\s*[［\[]?\s*通讯作者\s*[］\]]?/, "[通信作者]"));
      }
      if (fnNodes.length > 0) {
        const titleP = kidsB.find((p) => getParagraphText(p).trim().length > 0 && !fnNodes.includes(p));
        if (titleP) {
          const { fnDoc, nextFnId } = await ensureFootnotePart(zip);
          const fn = wEl(fnDoc, "footnote");
          fn.setAttributeNS(W_NS, "w:id", String(nextFnId));
          for (const line of movedFootnoteLines) {
            const p = wEl(fnDoc, "p");
            setParaStyle(fnDoc, p, { lineSpacing: 240, firstLineChars: 100, sizePt: spec.footnoteSizePt || 9 });
            const r = wEl(fnDoc, "r");
            const rPr = wEl(fnDoc, "rPr");
            setRunStyle(fnDoc, rPr, {
              asciiFont: "Times New Roman",
              eastAsiaFont: "宋体",
              sizePt: spec.footnoteSizePt || 9
            });
            r.appendChild(rPr);
            const t = wEl(fnDoc, "t");
            t.setAttributeNS(XML_NS, "xml:space", "preserve");
            t.textContent = line;
            r.appendChild(t);
            p.appendChild(r);
            fn.appendChild(p);
          }
          insertAfterSeparators(fnDoc, "footnote", fn);
          zip.file("word/footnotes.xml", serializeXml(fnDoc));

          attachStarTitleFootnoteRef(xmlDoc, titleP, nextFnId);

          for (const node of fnNodes) {
            if (node.parentNode) node.parentNode.removeChild(node);
          }

          if (options.comments) {
            addCommentToParagraph(
              xmlDoc,
              titleP,
              commentId++,
              `已将正文中的 ${fnNodes.length} 条基金/作者信息自动移入首页星号（*）脚注并置于所有脚注最前（word/footnotes.xml）。`,
              commentStore
            );
          }
        }
      }
    }

    // 2.6–2.7 中文刊：自动补入中图分类号 / 缺失的 5 段英文摘要块 / 空行分隔 / 首页星号 ORCID 脚注 / 文末声明
    if (options.format && edition === "zh" && zhIsAcademic) {
      const getLatestZhParas = () => {
        const arr = [];
        for (let i = 0; i < body.childNodes.length; i++) {
          const n = body.childNodes[i];
          if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") arr.push(n);
        }
        return arr;
      };

      // (1) 若缺少“中图分类号”，自动在关键词行后补入标准元数据行（10 pt，原生 <w:ins>，标签加粗）
      let latestParas = getLatestZhParas();
      let allBodyText = latestParas.map((p) => getParagraphText(p)).join("\n");
      if (!/中图分类号/.test(allBodyText)) {
        const kwP = latestParas.find((p) => /^\s*(?:\[|【)?\s*关\s*键\s*词/.test(getParagraphText(p).trim()));
        const anchorAfter = kwP ? kwP.nextSibling : null;
        if (kwP) {
          const metaSz = spec.zhMetaSizePt || 10;
          const metaRunOpts = { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: metaSz, bold: false };
          const makeMetaInsPara = (txt) => {
            const p = wEl(xmlDoc, "p");
            setParaStyle(xmlDoc, p, { lineSpacing: 240, jc: "both", firstLineChars: 200, sizePt: metaSz });
            const pPr = getOrCreateChild(xmlDoc, p, "pPr", true);
            setRunStyle(xmlDoc, getOrCreateChild(xmlDoc, pPr, "rPr", false), metaRunOpts, false);
            sortChildrenByOrder(pPr, PPR_ORDER);
            appendIns(xmlDoc, p, txt, revIdObj.value++, author, dateIso, (() => {
              const rp = wEl(xmlDoc, "rPr");
              setRunStyle(xmlDoc, rp, metaRunOpts, false);
              return rp;
            })());
            applyZhMetaLabelRuns(xmlDoc, p, metaRunOpts);
            return p;
          };
          const toIns = [];
          if (!/DOI\s*[：:]/i.test(allBodyText)) toIns.push(makeMetaInsPara("DOI：（编辑提供）"));
          const clcP = makeMetaInsPara("中图分类号：（请作者提供）    文献标识码：A    文章编号：（编辑提供）");
          toIns.push(clcP);
          for (const node of toIns) body.insertBefore(node, anchorAfter);
          suppressedAutoLabels.add("中图分类号");
          if (options.comments) {
            addCommentToParagraph(xmlDoc, clcP, commentId++, "已按《中医药文化》Word 编校标准自动补入中图分类号元数据行（10 pt），请作者提供中图分类号（DOI 与文章编号由编辑提供）。", commentStore);
          }
        }
      }

      // (2) 若中文摘要/元数据后缺少英文题目与英文摘要块，自动补入标准 5 段模板（原生 <w:ins>）
      latestParas = getLatestZhParas();
      allBodyText = latestParas.map((p) => getParagraphText(p)).join("\n");
      const hasAnyEnAbstract = /(?:(?:\[|【)\s*Abstract\s*(?:\]|】)|(?:^|\n)\s*(?:Abstract|英文摘要)\b)/im.test(allBodyText);
      if (!hasAnyEnAbstract) {
        let zhFrontAnchor = null;
        for (let i = 0; i < Math.min(latestParas.length, 30); i++) {
          const t = getParagraphText(latestParas[i]).trim();
          if (/^(?:\[|【)?\s*(?:摘\s*要|内容提要|提\s*要|关\s*键\s*词)|^DOI\s*[：:.]|^中图分类号\s*[：:.]/i.test(t)) {
            zhFrontAnchor = latestParas[i];
          } else if (/^[一二三四五六七八九十]+、/.test(t)) {
            break;
          }
        }
        if (zhFrontAnchor) {
          const insertAfterRef = zhFrontAnchor.nextSibling;
          const makeEnBlkPara = (txt, opts) => {
            const p = wEl(xmlDoc, "p");
            setParaStyle(xmlDoc, p, opts.para);
            const pPr = getOrCreateChild(xmlDoc, p, "pPr", true);
            setRunStyle(xmlDoc, getOrCreateChild(xmlDoc, pPr, "rPr", false), opts.run, false);
            sortChildrenByOrder(pPr, PPR_ORDER);
            const rp = wEl(xmlDoc, "rPr");
            setRunStyle(xmlDoc, rp, opts.run, false);
            appendIns(xmlDoc, p, txt, revIdObj.value++, author, dateIso, rp);
            return p;
          };
          const enTitleP = makeEnBlkPara("English Title of the Manuscript", {
            para: { jc: "center", firstLineChars: 0, spaceBefore: 180, spaceAfter: 80, lineSpacing: 280 },
            run: { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enTitleSizePt || 17, bold: true }
          });
          const enAuthorP = makeEnBlkPara("AUTHOR One1, AUTHOR Two2", {
            para: { jc: "center", firstLineChars: 0, spaceBefore: 156, lineSpacing: 280 },
            run: { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAuthorSizePt || 12, bold: false }
          });
          const enAffilP = makeEnBlkPara("（1. English Affiliation, City Postcode, China）", {
            para: { jc: "center", firstLineChars: 0, lineSpacing: 240 },
            run: { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAffilSizePt || 10.5, bold: false }
          });
          const enAbsP = makeEnBlkPara("【Abstract】 （请补充与中文摘要对应的英文摘要）", {
            para: { jc: "both", firstLineChars: 200, sizePt: spec.enAbstractSizePt || 10, lineSpacing: spec.bodyLineSpacing || 360 },
            run: { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAbstractSizePt || 10, bold: false }
          });
          applyZhLabelPrefixRuns(xmlDoc, enAbsP, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAbstractSizePt || 10, bold: false }, spec.enAbstractSizePt || 10, /^【Abstract】/);
          const enKwP = makeEnBlkPara("【Keywords】 （请补充与中文关键词对应的英文关键词，实词首字母大写，分号分隔）", {
            para: { jc: "both", firstLineChars: 200, sizePt: spec.enAbstractSizePt || 10, lineSpacing: spec.bodyLineSpacing || 360, spaceAfter: 240 },
            run: { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAbstractSizePt || 10, bold: false }
          });
          applyZhLabelPrefixRuns(xmlDoc, enKwP, { asciiFont: spec.asciiFont, eastAsiaFont: "宋体", sizePt: spec.enAbstractSizePt || 10, bold: false }, spec.enAbstractSizePt || 10, /^【Keywords】\s*/);
          for (const node of [enTitleP, enAuthorP, enAffilP, enAbsP, enKwP]) {
            body.insertBefore(node, insertAfterRef);
          }
          suppressedAutoLabels.add("英文摘要");
          if (options.comments) {
            addCommentToParagraph(xmlDoc, enAbsP, commentId++, "中文摘要后未检测到英文摘要块，已按《中医药文化》Word 编校标准自动补入英文题目/作者/单位/【Abstract】/【Keywords】模板，请作者据实填写。", commentStore);
          }
        }
      }

      // (3) 确保英文摘要/关键词与下方中文正文之间空出一行（若原本没有空行则补一个空段落）
      latestParas = getLatestZhParas();
      let lastEnMetaIdx = -1;
      for (let i = 0; i < latestParas.length; i++) {
        const t = getParagraphText(latestParas[i]).trim();
        if (/^(?:\[|【)?\s*(?:Abstract|Keywords?)\s*(?:\]|】)?/i.test(t)) {
          lastEnMetaIdx = i;
        } else if (lastEnMetaIdx !== -1 && t.length > 0) {
          const hasDelIntro =
            latestParas[i].getElementsByTagNameNS(W_NS, "del").length > 0 &&
            /引言|前言|导言|绪论/.test(latestParas[i].textContent || "");
          if (hasDelIntro) break;
          let hasBlankBetween = false;
          for (let j = lastEnMetaIdx + 1; j < i; j++) {
            if (getParagraphText(latestParas[j]).trim() === "") {
              hasBlankBetween = true;
              break;
            }
          }
          if (!hasBlankBetween && latestParas[i].parentNode) {
            const blankP = wEl(xmlDoc, "p");
            const bpPr = wEl(xmlDoc, "pPr");
            const bSp = wEl(xmlDoc, "spacing");
            bSp.setAttributeNS(W_NS, "w:line", String(spec.bodyLineSpacing));
            bSp.setAttributeNS(W_NS, "w:lineRule", "auto");
            bpPr.appendChild(bSp);
            blankP.appendChild(bpPr);
            latestParas[i].parentNode.insertBefore(blankP, latestParas[i]);
          }
          break;
        }
      }

      latestParas = getLatestZhParas();
      allBodyText = latestParas.map((p) => getParagraphText(p)).join("\n");
      const refHeadingP = latestParas.find((p) => /^参考文献\s*[：:.。]?$/.test(getParagraphText(p).trim()));
      const sectPr = wFirst(body, "sectPr");
      const insertBeforeNode = refHeadingP || sectPr || null;

      // (4) 中文版：若全文及脚注均缺少 ORCID，自动在首页星号（*）脚注补入标准格式（绝不追加到正文引文/注释脚注中！）
      const zhFnTxtNow = zip.file("word/footnotes.xml")
        ? getParagraphText(parseXml(await zip.file("word/footnotes.xml").async("string")).documentElement)
        : "";
      if (!/ORCID/i.test(allBodyText + "\n" + zhFnTxtNow)) {
        const titleP = latestParas.find((p) => getParagraphText(p).trim().length > 0);
        if (titleP) {
          const { fnDoc, nextFnId } = await ensureFootnotePart(zip);
          const headerRefFnIds = collectHeaderRefFnIds(body);
          const existingMetaFn = findTitleMetaFootnote(fnDoc, headerRefFnIds);
          const insMeta = { revIdObj, author, dateIso };
          const fnStyle = { asciiFont: "Times New Roman", eastAsiaFont: "宋体", sizePt: spec.footnoteSizePt || 9, lineSpacing: 240, firstLineChars: 100 };
          const placeholderLines = [];
          if (!/基金项目/.test(allBodyText + "\n" + zhFnTxtNow)) {
            placeholderLines.push("[基金项目] 基金类别（项目编号，不超过 3 个）");
          }
          placeholderLines.push("[第一作者] 姓名（ORCID: 0000-0000-0000-0000），职称；E-mail: 请填写");
          placeholderLines.push("[通信作者] 姓名（ORCID: 0000-0000-0000-0000），职称；E-mail: 请填写");
          if (existingMetaFn) {
            const metaFid = existingMetaFn.getAttributeNS(W_NS, "id") || existingMetaFn.getAttribute("w:id") || "";
            stripFootnoteRefInsideNote(existingMetaFn);
            for (const ln of placeholderLines) {
              const np = makeFootnotePara(fnDoc, ln, fnStyle, insMeta);
              setParaStyle(fnDoc, np, { lineSpacing: 240, firstLineChars: 100, sizePt: spec.footnoteSizePt || 9 });
              existingMetaFn.appendChild(np);
            }
            insertAfterSeparators(fnDoc, "footnote", existingMetaFn);
            if (!ensureStarMarkOnExistingRef(xmlDoc, body, metaFid)) {
              attachStarTitleFootnoteRef(xmlDoc, titleP, metaFid);
            }
          } else {
            const fnEl = wEl(fnDoc, "footnote");
            fnEl.setAttributeNS(W_NS, "w:id", String(nextFnId));
            for (const ln of placeholderLines) {
              const np = makeFootnotePara(fnDoc, ln, fnStyle, insMeta);
              setParaStyle(fnDoc, np, { lineSpacing: 240, firstLineChars: 100, sizePt: spec.footnoteSizePt || 9 });
              fnEl.appendChild(np);
            }
            insertAfterSeparators(fnDoc, "footnote", fnEl);
            attachStarTitleFootnoteRef(xmlDoc, titleP, nextFnId);
          }
          zip.file("word/footnotes.xml", serializeXml(fnDoc));
          suppressedAutoLabels.add("ORCID");
          if (options.comments) {
            addCommentToParagraph(xmlDoc, titleP, commentId++, "已按《中医药文化》Word 编校标准在首页星号（*）脚注自动补入基金/作者及 ORCID 格式（宋体 9 pt，独立置顶），请作者据实补全（可至 www.orcid.org 免费注册）。", commentStore);
          }
        }
      }

      function makeTemplatePara(text, isHeading) {
        const p = wEl(xmlDoc, "p");
        const szPt = isHeading ? (spec.backHeadingSizePt || 12) : (spec.backBodySizePt || 10.5);
        const runOpts = {
          asciiFont: spec.asciiFont,
          eastAsiaFont: isHeading ? (spec.backHeadingEastAsia || "黑体") : (spec.backBodyEastAsia || "宋体"),
          sizePt: szPt,
          bold: false
        };
        setParaStyle(xmlDoc, p, {
          lineSpacing: 240,
          jc: isHeading ? "left" : "both",
          firstLineChars: isHeading ? 0 : 200,
          spaceBefore: isHeading ? 120 : undefined,
          spaceAfter: isHeading ? 40 : undefined,
          keepNext: isHeading,
          sizePt: szPt
        });
        const pPr = getOrCreateChild(xmlDoc, p, "pPr", true);
        const pRpr = getOrCreateChild(xmlDoc, pPr, "rPr", false);
        setRunStyle(xmlDoc, pRpr, runOpts, false);
        sortChildrenByOrder(pPr, PPR_ORDER);

        const rPr = wEl(xmlDoc, "rPr");
        setRunStyle(xmlDoc, rPr, runOpts, false);
        appendIns(xmlDoc, p, text, revIdObj.value++, author, dateIso, rPr);
        return p;
      }

      if (!/作者贡献/.test(allBodyText)) {
        const hP = makeTemplatePara("作者贡献度声明", true);
        const nodes = [
          hP,
          makeTemplatePara("作者1：", false),
          makeTemplatePara("作者2：", false),
          makeTemplatePara("通信作者：", false)
        ];
        for (const n of nodes) body.insertBefore(n, insertBeforeNode);
        suppressedAutoLabels.add("作者贡献度声明");
        if (options.comments) {
          addCommentToParagraph(xmlDoc, hP, commentId++, "已按《中医药文化》Word 编校标准自动补入“作者贡献度声明”格式（黑体 12 pt / 宋体 10.5 pt），请作者逐位填写。", commentStore);
        }
      }
      if (!/生成式人工智能|GenAI/i.test(allBodyText)) {
        const hP = makeTemplatePara("生成式人工智能使用说明（请根据实际情况，按照以下模版填写）", true);
        const nodes = [
          hP,
          makeTemplatePara("1.未使用任何GenAI工具。", false),
          makeTemplatePara(
            "2.本文于    年  月  日使用          （工具名称及版本号）辅助完成          （使用环节与目的），相关内容体现于论文          （具体位置及方式）。作者已逐一核查、修改，并承担全部责任。",
            false
          )
        ];
        for (const n of nodes) body.insertBefore(n, insertBeforeNode);
        suppressedAutoLabels.add("生成式人工智能使用说明");
        if (options.comments) {
          addCommentToParagraph(xmlDoc, hP, commentId++, "已按《中医药文化》Word 编校标准自动补入“生成式人工智能使用说明”格式（黑体 12 pt / 宋体 10.5 pt、首行缩进 2 字符），请作者据实勾选填写。", commentStore);
        }
      }
    }

    // 2.8 英文刊：若缺少 Funding / Ethical approval / Author Contributions / Conflicts of interest，自动补入官方标准声明模板
    if (options.format && edition === "en") {
      const enParas = [];
      for (let i = 0; i < body.childNodes.length; i++) {
        const n = body.childNodes[i];
        if (n.nodeType === 1 && n.namespaceURI === W_NS && n.localName === "p") {
          enParas.push(n);
        }
      }
      const allEnText = enParas.map((p) => getParagraphText(p)).join("\n");
      const enRefP = enParas.find((p) => /^References?\s*[：:]?$/i.test(getParagraphText(p).trim()));
      const enSectPr = wFirst(body, "sectPr");
      const enBefore = enRefP || enSectPr || null;

      // 2.8 英文刊：若缺少声明区块，按英文 Word 编校标准补入（Times New Roman 12 pt 纯黑字、1.5 倍行距）
      function makeEnPara(text, isHeading) {
        const p = wEl(xmlDoc, "p");
        const runOpts = {
          asciiFont: spec.asciiFont,
          eastAsiaFont: "宋体",
          sizePt: isHeading ? (spec.backHeadingSizePt || 12) : (spec.backBodySizePt || 12),
          bold: Boolean(isHeading),
          color: "000000"
        };
        setParaStyle(xmlDoc, p, {
          lineSpacing: 360,
          jc: isHeading ? "left" : "both",
          firstLineTwips: 0,
          spaceBefore: isHeading ? 120 : 0,
          spaceAfter: isHeading ? 40 : 60,
          keepNext: isHeading,
          clearShading: true
        });
        const pPr = getOrCreateChild(xmlDoc, p, "pPr", true);
        const pRpr = getOrCreateChild(xmlDoc, pPr, "rPr", false);
        setRunStyle(xmlDoc, pRpr, runOpts, false);
        sortChildrenByOrder(pPr, PPR_ORDER);

        const rPr = wEl(xmlDoc, "rPr");
        setRunStyle(xmlDoc, rPr, runOpts, false);
        appendIns(xmlDoc, p, text, revIdObj.value++, author, dateIso, rPr);
        return p;
      }

      const missingBlocks = [];
      if (!/\bFunding\b/i.test(allEnText)) {
        missingBlocks.push([
          "Funding",
          "Funding",
          "This study was financed by the grants from [Funding Agency] (No. [Grant Number])."
        ]);
      }
      if (!/Ethical\s+approval/i.test(allEnText)) {
        missingBlocks.push([
          "Ethical approval",
          "Ethical approval",
          "This study does not contain any studies with human or animal subjects performed by any of the authors."
        ]);
      }
      if (!/Author\s+Contributions?/i.test(allEnText)) {
        missingBlocks.push([
          "Author Contributions",
          "Author contributions",
          "[SURNAME Given] participated in the research design and the writing of the paper. [SURNAME Given] participated in data analysis and revision of the manuscript."
        ]);
      }
      if (!/Declaration\s+of\s+generative\s+AI/i.test(allEnText)) {
        missingBlocks.push([
          "Declaration of generative AI",
          "Declaration of generative AI and AI-assisted technologies in the writing process",
          "During the preparation of this work, the author(s) did not use any generative AI or AI-assisted technologies (or specify tool name and purpose). After using this tool/service, the author(s) reviewed and edited the content as needed and take(s) full responsibility for the content of the publication."
        ]);
      }
      if (!/Conflicts?\s+of\s+interest/i.test(allEnText)) {
        missingBlocks.push([
          "Conflicts of interest",
          "Conflicts of interest",
          "The author(s) declare(s) no financial or other conflicts of interest."
        ]);
      }
      for (const [labelKey, heading, line] of missingBlocks) {
        const hP = makeEnPara(heading, true);
        const bP = makeEnPara(line, false);
        body.insertBefore(hP, enBefore);
        body.insertBefore(bP, enBefore);
        suppressedAutoLabels.add(labelKey);
        if (options.comments) {
          addCommentToParagraph(
            xmlDoc,
            hP,
            commentId++,
            `已按英文 Word 编校标准自动补入 ${heading} 格式（Times New Roman 12 pt 黑字、1.5 倍行距），请作者据实补全。`,
            commentStore
          );
        }
      }
    }

    // 2.9 规范化并清理 word/footnotes.xml 中的冗余作者简介（原生 <w:del> 修订模式），并同步删除正文中的对应角标
    if (edition === "zh" && zip.file("word/footnotes.xml")) {
      const fnDelItems = active.filter((it) => it.target === "footnote" && it.action === "revise");
      if (options.format || fnDelItems.length > 0) {
        const fnDoc = parseXml(await zip.file("word/footnotes.xml").async("string"));
        const fns = fnDoc.getElementsByTagNameNS(W_NS, "footnote");
        const delKeySet = new Set(fnDelItems.map((it) => `${it.fnId}:${it.fnParaIdx}`));
        const fullyDeletedFnIds = new Set();
        for (let fi = 0; fi < fns.length; fi++) {
          const fnEl = fns[fi];
          const type = fnEl.getAttributeNS(W_NS, "type") || fnEl.getAttribute("w:type") || "";
          if (type === "separator" || type === "continuationSeparator") continue;
          const fid = fnEl.getAttributeNS(W_NS, "id") || fnEl.getAttribute("w:id") || String(fi);
          const ps = fnEl.getElementsByTagNameNS(W_NS, "p");
          let touchedFn = false;
          for (let pi = 0; pi < ps.length; pi++) {
            const pEl = ps[pi];
            // 统一脚注排版：按 Word 编校标准（宋体 9 pt + TNR，首行缩进 1 字符，关闭网格对齐，单倍行距）
            if (options.format) {
              setParaStyle(fnDoc, pEl, { lineSpacing: 240, firstLineChars: 100, sizePt: spec.footnoteSizePt || 9 });
              const runs = wChildren(pEl, "r");
              for (const r of runs) {
                if (r.getElementsByTagNameNS(W_NS, "footnoteRef").length > 0) continue;
                const rPr = getOrCreateChild(fnDoc, r, "rPr", true);
                setRunStyle(
                  fnDoc,
                  rPr,
                  { asciiFont: "Times New Roman", eastAsiaFont: "宋体", sizePt: spec.footnoteSizePt || 9 },
                  isSymbolOrEmojiRun(r)
                );
              }
            }
            // 将冗余作者简介段以原生 <w:del> 修订删除（保留 footnoteRef 引用 run）；否则应用手动修改
            if (delKeySet.has(`${fid}:${pi}`)) {
              const pPr = wFirst(pEl, "pPr");
              const keptNodes = [];
              const runsToDel = [];
              for (let ci = 0; ci < pEl.childNodes.length; ci++) {
                const child = pEl.childNodes[ci];
                if (child === pPr) continue;
                if (
                  child.nodeType === 1 &&
                  child.namespaceURI === W_NS &&
                  child.localName === "r" &&
                  child.getElementsByTagNameNS(W_NS, "footnoteRef").length === 0
                ) {
                  const tNodes = child.getElementsByTagNameNS(W_NS, "t");
                  let rt = "";
                  for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
                  if (rt) {
                    runsToDel.push({
                      text: rt,
                      rPr: wFirst(child, "rPr") ? wFirst(child, "rPr").cloneNode(true) : null
                    });
                  }
                } else {
                  keptNodes.push(child);
                }
              }
              if (runsToDel.length) {
                touchedFn = true;
                while (pEl.firstChild) pEl.removeChild(pEl.firstChild);
                if (pPr) pEl.appendChild(pPr);
                for (const kn of keptNodes) pEl.appendChild(kn);
                for (const rd of runsToDel) {
                  appendDel(fnDoc, pEl, rd.text, revIdObj.value++, author, dateIso, rd.rPr);
                }
              }
            }
          }
          // 若该脚注被修订后已无任何剩余有效文字，标记其 ID 以便同步修订删除正文里的 footnoteReference 角标
          if (touchedFn) {
            let remaining = "";
            for (let pi = 0; pi < ps.length; pi++) {
              remaining += getParagraphText(ps[pi]).trim();
            }
            if (!remaining) fullyDeletedFnIds.add(fid);
          }
        }
        zip.file("word/footnotes.xml", serializeXml(fnDoc));

        // 同步将 word/document.xml 中指向已清空脚注的 <w:footnoteReference w:id="X"/> 包裹为 <w:del>
        if (fullyDeletedFnIds.size > 0) {
          const fnRefs = [];
          const allRefs = body.getElementsByTagNameNS(W_NS, "footnoteReference");
          for (let ri = 0; ri < allRefs.length; ri++) fnRefs.push(allRefs[ri]);
          for (const refEl of fnRefs) {
            const refId = refEl.getAttributeNS(W_NS, "id") || refEl.getAttribute("w:id") || "";
            if (!fullyDeletedFnIds.has(refId)) continue;
            const rEl = refEl.parentNode;
            if (!rEl || rEl.nodeType !== 1 || rEl.localName !== "r") continue;
            const pNode = rEl.parentNode;
            if (!pNode || (pNode.namespaceURI === W_NS && pNode.localName === "del")) continue;
            const delWrap = wEl(xmlDoc, "del");
            delWrap.setAttributeNS(W_NS, "w:id", String(revIdObj.value++));
            delWrap.setAttributeNS(W_NS, "w:author", author);
            delWrap.setAttributeNS(W_NS, "w:date", dateIso);
            pNode.insertBefore(delWrap, rEl);
            delWrap.appendChild(rEl);
          }
        }
      }
    }

    // 2.9b 扫描页脚 word/footer*.xml，若误含冗余作者简介则以原生 <w:del> 修订删除
    if (edition === "zh") {
      const footerPaths = Object.keys(zip.files).filter((p) => /^word\/footer\d*\.xml$/i.test(p));
      for (const fPath of footerPaths) {
        const fDoc = parseXml(await zip.file(fPath).async("string"));
        const fps = fDoc.getElementsByTagNameNS(W_NS, "p");
        let modified = false;
        for (let pi = 0; pi < fps.length; pi++) {
          const pEl = fps[pi];
          const text = getParagraphText(pEl).trim();
          if (!text || !AUTHOR_BIO_PREFIX_RE.test(text) || !VERBOSE_BIO_RE.test(text) || /ORCID/i.test(text)) {
            continue;
          }
          const pPr = wFirst(pEl, "pPr");
          const keptNodes = [];
          const runsToDel = [];
          for (let ci = 0; ci < pEl.childNodes.length; ci++) {
            const child = pEl.childNodes[ci];
            if (child === pPr) continue;
            if (child.nodeType === 1 && child.namespaceURI === W_NS && child.localName === "r") {
              const tNodes = child.getElementsByTagNameNS(W_NS, "t");
              let rt = "";
              for (let ti = 0; ti < tNodes.length; ti++) rt += tNodes[ti].textContent || "";
              if (rt) {
                runsToDel.push({
                  text: rt,
                  rPr: wFirst(child, "rPr") ? wFirst(child, "rPr").cloneNode(true) : null
                });
              } else {
                keptNodes.push(child);
              }
            } else {
              keptNodes.push(child);
            }
          }
          if (runsToDel.length) {
            modified = true;
            while (pEl.firstChild) pEl.removeChild(pEl.firstChild);
            if (pPr) pEl.appendChild(pPr);
            for (const kn of keptNodes) pEl.appendChild(kn);
            for (const rd of runsToDel) {
              appendDel(fDoc, pEl, rd.text, revIdObj.value++, author, dateIso, rd.rPr);
            }
          }
        }
        if (modified) zip.file(fPath, serializeXml(fDoc));
      }
    }

    // 2.95 中文版：若论文仅用脚注著录引文且无文末“参考文献”，自动将正文引文脚注转为文末尾注“参考文献”并从 [1] 重新编码
    if (options.format && edition === "zh" && zhIsAcademic && options.refs !== false && zip.file("word/footnotes.xml")) {
      const fnDocConv = parseXml(await zip.file("word/footnotes.xml").async("string"));
      const existingEnXmlStr = zip.file("word/endnotes.xml") ? await zip.file("word/endnotes.xml").async("string") : "";
      const hasExistingEndnoteEntries = (await extractEndnoteEntries(zip)).length > 0;
      const bodyPsForPlan = [];
      const bpNodes = body.getElementsByTagNameNS(W_NS, "p");
      for (let i = 0; i < bpNodes.length; i++) bodyPsForPlan.push(bpNodes[i]);
      const hasBodyRefEntries = extractBodyRefEntries(bodyPsForPlan).length > 0;
      const convPlan = planZhFootnotesLayout(body, fnDocConv, existingEnXmlStr, hasExistingEndnoteEntries, hasBodyRefEntries);
      if (convPlan.shouldConvertToEndnotes && convPlan.convertedItems.length > 0) {
        await convertBodyFootnotesToEndnotesZh(zip, xmlDoc, body, fnDocConv, convPlan, spec);
        const firstTitleP = bodyPsForPlan.find((p) => getParagraphText(p).trim().length > 0);
        if (options.comments && firstTitleP) {
          addCommentToParagraph(
            xmlDoc,
            firstTitleP,
            commentId++,
            `检测到原稿仅有脚注无文末“参考文献”，已自动将 ${convPlan.convertedItems.length} 条正文脚注转为文末尾注“参考文献”，并按正文出现顺序从 [1] 重新编码（同时应用 GB/T 7714-2025 修订）。`,
            commentStore
          );
        }
      }
    }

    // 2.10 规范化并应用 word/endnotes.xml 中的 GB/T 7714-2025 参考文献原生修订（<w:del>/<w:ins>）
    if (zip.file("word/endnotes.xml")) {
      const enRevItems = active.filter((it) => it.target === "endnote" && it.action === "revise");
      if ((options.format && spec.refSizePt) || enRevItems.length > 0) {
        const enDoc = parseXml(await zip.file("word/endnotes.xml").async("string"));
        const ens = enDoc.getElementsByTagNameNS(W_NS, "endnote");
        const revByEn = new Map();
        for (const it of enRevItems) {
          const key = `${it.endnoteId}:${it.endnoteParaIdx || 0}`;
          if (!revByEn.has(key)) revByEn.set(key, []);
          revByEn.get(key).push(it);
        }
        for (let ei = 0; ei < ens.length; ei++) {
          const enEl = ens[ei];
          const type = enEl.getAttributeNS(W_NS, "type") || enEl.getAttribute("w:type") || "";
          if (type === "separator" || type === "continuationSeparator") continue;
          const eid = enEl.getAttributeNS(W_NS, "id") || enEl.getAttribute("w:id") || String(ei);
          const ps = enEl.getElementsByTagNameNS(W_NS, "p");
          for (let pi = 0; pi < ps.length; pi++) {
            const pEl = ps[pi];
            if (options.format && spec.refSizePt) {
              if (edition === "en") {
                if (spec.refHangingTwips > 0) {
                  setParaStyle(enDoc, pEl, {
                    lineSpacing: 220,
                    jc: "both",
                    hangingTwips: spec.refHangingTwips
                  });
                } else {
                  setParaStyle(enDoc, pEl, {
                    lineSpacing: 300,
                    jc: "both",
                    firstLineTwips: 0,
                    spaceAfter: 120
                  });
                }
                const runs = wChildren(pEl, "r");
                for (const r of runs) {
                  if (r.getElementsByTagNameNS(W_NS, "endnoteRef").length > 0) continue;
                  const rPr = getOrCreateChild(enDoc, r, "rPr", true);
                  setRunStyle(
                    enDoc,
                    rPr,
                    {
                      asciiFont: spec.asciiFont,
                      eastAsiaFont: "宋体",
                      sizePt: spec.refSizePt,
                      color: "000000"
                    },
                    isSymbolOrEmojiRun(r)
                  );
                }
              } else {
                const isRefHeading = /^参考文献\s*$/.test(getParagraphText(pEl).trim());
                if (isRefHeading) {
                  setParaStyle(enDoc, pEl, {
                    jc: "left",
                    lineSpacing: 240,
                    firstLineChars: 0,
                    spaceBefore: 120,
                    spaceAfter: 40
                  });
                } else {
                  setParaStyle(enDoc, pEl, {
                    jc: "both",
                    lineSpacing: 240,
                    firstLineChars: 0
                  });
                }
                const runs = wChildren(pEl, "r");
                for (const r of runs) {
                  if (r.getElementsByTagNameNS(W_NS, "endnoteRef").length > 0) continue;
                  const rPr = getOrCreateChild(enDoc, r, "rPr", true);
                  setRunStyle(
                    enDoc,
                    rPr,
                    {
                      asciiFont: spec.asciiFont,
                      eastAsiaFont: isRefHeading ? "黑体" : "宋体",
                      sizePt: isRefHeading ? (spec.refHeadingSizePt || 12) : (spec.refSizePt || 10.5),
                      bold: false
                    },
                    isSymbolOrEmojiRun(r)
                  );
                }
              }
            }
            const list = revByEn.get(`${eid}:${pi}`);
            if (list && list.length) {
              applySpanRevisionsPreservingSpecialRuns(enDoc, pEl, list, revIdObj, author, dateIso);
            }
          }
        }
        zip.file("word/endnotes.xml", serializeXml(enDoc));
      }
    }

    if (options.comments) {
      for (const [pEl, list] of comByEl.entries()) {
        if (!pEl || !pEl.parentNode) continue;
        // 将同段内的多条 ref 提示分组汇总，保持 Word 批注清爽易读
        const refItems = list.filter((it) => it.category === "ref");
        const otherItems = list.filter(
          (it) => it.category !== "ref" && !(it.autoInsertLabel && suppressedAutoLabels.has(it.autoInsertLabel))
        );
        if (otherItems.length) {
          const msg = otherItems
            .map((it, idx) => `${otherItems.length > 1 ? `(${idx + 1}) ` : ""}${it.message}${it.found ? `［${it.found} → ${it.suggest}］` : ""}`)
            .join("\n");
          addCommentToParagraph(xmlDoc, pEl, commentId++, msg, commentStore);
        }
        if (refItems.length) {
          const msg =
            `参考文献核对汇总（共 ${refItems.length} 项）：\n` +
            refItems
              .map((it, idx) => `${idx + 1}. ${it.message}${it.found ? `［${it.found} → ${it.suggest}］` : ""}`)
              .join("\n");
          addCommentToParagraph(xmlDoc, pEl, commentId++, msg, commentStore);
        }
      }
    }

    zip.file("word/document.xml", serializeXml(xmlDoc));

    // 3. 在 word/settings.xml 中开启原生修订模式 <w:trackRevisions/>
    const settingsEntry = zip.file("word/settings.xml");
    if (settingsEntry) {
      const sDoc = parseXml(await settingsEntry.async("string"));
      if (!wFirst(sDoc.documentElement, "trackRevisions")) {
        const tr = wEl(sDoc, "trackRevisions");
        if (sDoc.documentElement.firstChild) {
          sDoc.documentElement.insertBefore(tr, sDoc.documentElement.firstChild);
        } else {
          sDoc.documentElement.appendChild(tr);
        }
      }
      zip.file("word/settings.xml", serializeXml(sDoc));
    }

    // 4. 写入 word/comments.xml 并注册关系与 Content_Types
    if (commentStore.length > 0) {
      let cDoc;
      let nextStart = 0;
      const existingComments = zip.file("word/comments.xml");
      if (existingComments) {
        cDoc = parseXml(await existingComments.async("string"));
        nextStart = commentStore.length; // append safely
      } else {
        cDoc = parseXml(
          `<?xml version="1.0" encoding="UTF-8" standalone="yes"?><w:comments xmlns:w="${W_NS}"></w:comments>`
        );
      }
      for (const item of commentStore) {
        const c = wEl(cDoc, "comment");
        c.setAttributeNS(W_NS, "w:id", String(item.id));
        c.setAttributeNS(W_NS, "w:author", author);
        c.setAttributeNS(W_NS, "w:date", dateIso);
        c.setAttributeNS(W_NS, "w:initials", "CMC");
        const p = wEl(cDoc, "p");
        const r = wEl(cDoc, "r");
        const t = wEl(cDoc, "t");
        t.setAttributeNS(XML_NS, "xml:space", "preserve");
        t.textContent = item.text;
        r.appendChild(t);
        p.appendChild(r);
        c.appendChild(p);
        cDoc.documentElement.appendChild(c);
      }
      zip.file("word/comments.xml", serializeXml(cDoc));

      // 更新 [Content_Types].xml
      const ctDoc = parseXml(await zip.file("[Content_Types].xml").async("string"));
      const overrides = ctDoc.getElementsByTagNameNS(CT_NS, "Override");
      let hasCt = false;
      for (let i = 0; i < overrides.length; i++) {
        if (overrides[i].getAttribute("PartName") === "/word/comments.xml") {
          hasCt = true;
          break;
        }
      }
      if (!hasCt) {
        const ov = ctDoc.createElementNS(CT_NS, "Override");
        ov.setAttribute("PartName", "/word/comments.xml");
        ov.setAttribute("ContentType", COMMENTS_CONTENT_TYPE);
        ctDoc.documentElement.appendChild(ov);
        zip.file("[Content_Types].xml", serializeXml(ctDoc));
      }

      // 更新 word/_rels/document.xml.rels
      const relPath = "word/_rels/document.xml.rels";
      const relDoc = parseXml(await zip.file(relPath).async("string"));
      const rels = relDoc.getElementsByTagNameNS(REL_NS, "Relationship");
      let hasRel = false;
      const used = new Set();
      for (let i = 0; i < rels.length; i++) {
        used.add(rels[i].getAttribute("Id"));
        if (rels[i].getAttribute("Type") === COMMENTS_REL_TYPE) hasRel = true;
      }
      if (!hasRel) {
        let idx = 1;
        while (used.has(`rId${idx}`)) idx++;
        const rel = relDoc.createElementNS(REL_NS, "Relationship");
        rel.setAttribute("Id", `rId${idx}`);
        rel.setAttribute("Type", COMMENTS_REL_TYPE);
        rel.setAttribute("Target", "comments.xml");
        relDoc.documentElement.appendChild(rel);
        zip.file(relPath, serializeXml(relDoc));
      }
      void nextStart;
    }

    return zip.generateAsync({
      type: "blob",
      mimeType:
        "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
    });
  }

  root.CMC_ENGINE = {
    analyzeDocx,
    buildRevisedDocx
  };
})(typeof window !== "undefined" ? window : globalThis);
