/* 交互逻辑与在线预览编辑（纯本地浏览器内存处理） */
(function () {
  "use strict";

  const state = {
    edition: "zh",
    file: null,
    arrayBuffer: null,
    issues: [],
    stats: null,
    preview: null,
    manualEdits: {},
    filter: "all",
    viewMode: "split",
    previewMode: "edit"
  };

  const $ = (id) => document.getElementById(id);

  function escapeHtml(str) {
    return String(str || "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  let toastTimer = null;
  function showToast(msg) {
    const el = $("toast");
    el.textContent = msg;
    el.classList.remove("hidden");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => el.classList.add("hidden"), 2800);
  }

  function getOptions() {
    return {
      format: $("optFormat").checked,
      punct: $("optPunct").checked,
      words: $("optWords").checked,
      meta: $("optMeta").checked,
      refs: $("optRefs") ? $("optRefs").checked : true,
      comments: $("optComments").checked
    };
  }

  function categoryLabel(cat) {
    return { punct: "标点/全半角", term: "术语/用词", meta: "版式体检", ref: "参考文献" }[cat] || cat;
  }

  function filteredIssues() {
    if (state.filter === "all") return state.issues;
    if (state.filter === "revise" || state.filter === "comment") {
      return state.issues.filter((it) => it.action === state.filter);
    }
    return state.issues.filter((it) => it.category === state.filter);
  }

  function updateManualCount() {
    const n = Object.keys(state.manualEdits).length;
    const pill = $("manualEditCount");
    if (pill) pill.textContent = `已手动修改 ${n} 处`;
  }

  function updateStats() {
    const active = state.issues.filter((it) => it.enabled);
    const revCount = active.filter((it) => it.action === "revise").length;
    const comCount = active.filter((it) => it.action === "comment").length;
    $("statTotal").textContent = state.issues.length;
    $("statRevise").textContent = revCount;
    $("statComment").textContent = comCount;
    $("statTables").textContent = state.stats ? state.stats.tableCount : 0;
    updateManualCount();
  }

  function getAutoRevsForKey(key) {
    const out = [];
    for (const it of state.issues) {
      if (!it.enabled || it.action !== "revise") continue;
      if (it.start === null || it.end === null) continue;
      if (key.startsWith("body:")) {
        if (it.target === "footnote" || it.target === "endnote") continue;
        if (`body:${it.paraIdx}` === key) out.push(it);
      } else if (key.startsWith("en:")) {
        if (it.target === "endnote" && `en:${it.endnoteId}:${it.endnoteParaIdx || 0}` === key) {
          out.push(it);
        }
      }
    }
    return out.sort((a, b) => a.start - b.start || b.end - a.end);
  }

  function isFnDeletedByRule(id, pIdxInFn) {
    return state.issues.some(
      (it) =>
        it.enabled &&
        it.action === "revise" &&
        it.target === "footnote" &&
        String(it.fnId) === String(id) &&
        Number(it.fnParaIdx) === Number(pIdxInFn)
    );
  }

  function applyRevsPlain(baseText, revs) {
    const text = String(baseText || "");
    if (!revs.length) return text;
    let out = "";
    let pos = 0;
    for (const it of revs) {
      if (it.start < pos || it.end > text.length) continue;
      if (text.slice(it.start, it.end) !== it.found) continue;
      out += text.slice(pos, it.start) + (it.suggest || "");
      pos = it.end;
    }
    return out + text.slice(pos);
  }

  function renderDiffHtml(baseText, revs) {
    const text = String(baseText || "");
    if (!revs.length) return escapeHtml(text);
    let out = "";
    let pos = 0;
    for (const it of revs) {
      if (it.start < pos || it.end > text.length) continue;
      if (text.slice(it.start, it.end) !== it.found) continue;
      out += escapeHtml(text.slice(pos, it.start));
      out += `<del>${escapeHtml(it.found)}</del>`;
      if (it.suggest) out += `<ins>${escapeHtml(it.suggest)}</ins>`;
      pos = it.end;
    }
    return out + escapeHtml(text.slice(pos));
  }

  function simpleManualDiffHtml(oldText, newText) {
    const a = String(oldText || "");
    const b = String(newText || "");
    if (a === b) return escapeHtml(a);
    let pre = 0;
    const min = Math.min(a.length, b.length);
    while (pre < min && a.charCodeAt(pre) === b.charCodeAt(pre)) pre++;
    let suf = 0;
    while (suf < min - pre && a.charCodeAt(a.length - 1 - suf) === b.charCodeAt(b.length - 1 - suf)) {
      suf++;
    }
    return (
      escapeHtml(a.slice(0, pre)) +
      (a.length - suf > pre ? `<del>${escapeHtml(a.slice(pre, a.length - suf))}</del>` : "") +
      (b.length - suf > pre ? `<ins>${escapeHtml(b.slice(pre, b.length - suf))}</ins>` : "") +
      escapeHtml(a.slice(a.length - suf))
    );
  }

  function bindEditable(el, key, baselineText) {
    el.setAttribute("contenteditable", "true");
    el.setAttribute("spellcheck", "false");
    el.dataset.editKey = key;
    if (Object.prototype.hasOwnProperty.call(state.manualEdits, key)) {
      el.classList.add("is-edited");
    }
    el.addEventListener("input", () => {
      const val = el.innerText.replace(/\r?\n/g, "");
      if (val === baselineText) {
        delete state.manualEdits[key];
        el.classList.remove("is-edited");
      } else {
        state.manualEdits[key] = val;
        el.classList.add("is-edited");
      }
      updateManualCount();
    });
  }

  function makeParaNode(item, baseText, className, isDeleted, autoTag) {
    const tag = /^p-h[123]$/.test(className) || className.includes("title") ? "div" : "p";
    const el = document.createElement(tag);
    el.className = className;
    el.dataset.previewKey = item.key;

    const hasManual = Object.prototype.hasOwnProperty.call(state.manualEdits, item.key);
    const revs = item.key.startsWith("auto:") ? [] : getAutoRevsForKey(item.key);
    const baseline = applyRevsPlain(baseText, revs);
    const displayVal = hasManual ? state.manualEdits[item.key] : baseline;

    if (isDeleted) {
      el.classList.add("paper-fn-deleted");
      el.textContent = baseText;
      return el;
    }

    if (state.previewMode === "edit") {
      el.textContent = displayVal;
      bindEditable(el, item.key, baseline);
      if (autoTag) el.title = "自动补入声明：可直接编辑填写，导出 Word 时自动生效";
    } else {
      if (hasManual) {
        el.classList.add("is-edited");
        el.innerHTML = simpleManualDiffHtml(baseText, state.manualEdits[item.key]);
      } else if (revs.length) {
        el.innerHTML = renderDiffHtml(baseText, revs);
      } else {
        el.textContent = baseText;
      }
      if (autoTag) {
        const badge = document.createElement("span");
        badge.className = "paper-auto-tag";
        badge.textContent = "自动补入";
        el.appendChild(badge);
      }
    }
    return el;
  }

  function renderPreview() {
    const sheet = $("paperSheet");
    if (!sheet || !state.preview) return;
    sheet.className = `paper-sheet ${state.edition === "zh" ? "paper-zh" : "paper-en"}`;
    sheet.innerHTML = "";

    const { blocks, footnotes, endnotes, autoInsert } = state.preview;

    if (state.edition === "zh") {
      let autoInserted = false;
      const appendAutoZh = () => {
        if (autoInserted || !autoInsert.length) return;
        autoInserted = true;
        for (const a of autoInsert) {
          sheet.appendChild(makeParaNode(a, a.text, `p-${a.role}`, false, true));
        }
      };

      for (const blk of blocks) {
        if (blk.type === "tbl") {
          const tbl = document.createElement("table");
          tbl.className = "paper-table";
          for (const row of blk.rows) {
            const tr = document.createElement("tr");
            for (const c of row) {
              const td = document.createElement("td");
              td.textContent = c;
              tr.appendChild(td);
            }
            tbl.appendChild(tr);
          }
          sheet.appendChild(tbl);
          continue;
        }
        if (blk.role === "image") {
          const ph = document.createElement("div");
          ph.className = "paper-img-placeholder";
          ph.textContent = "[原稿图片占位符：导出 Word 时完整保留原图]";
          sheet.appendChild(ph);
          continue;
        }
        if (blk.role === "back_heading" && /^参考文献/.test(blk.text.trim())) {
          appendAutoZh();
        }
        const baseText = typeof blk.editableText === "string" && blk.editableText.length ? blk.editableText : blk.text;
        sheet.appendChild(makeParaNode(blk, baseText, `p-${blk.role}`, false, false));
      }
      appendAutoZh();
    } else {
      const hdr = document.createElement("div");
      hdr.className = "paper-en-header";
      const bodyWrap = document.createElement("div");
      bodyWrap.className = "paper-en-body";
      let inBodyCol = false;
      const hdrRoles = new Set(["en_title", "zh_subtitle", "en_author", "en_affil", "en_author_meta", "en_abstract", "en_keywords"]);
      let autoInserted = false;
      const appendAutoEn = () => {
        if (autoInserted || !autoInsert.length) return;
        autoInserted = true;
        for (const a of autoInsert) {
          bodyWrap.appendChild(makeParaNode(a, a.text, `p-${a.role}`, false, true));
        }
      };

      for (const blk of blocks) {
        if (blk.type === "tbl") {
          const tbl = document.createElement("table");
          tbl.className = "paper-table";
          for (const row of blk.rows) {
            const tr = document.createElement("tr");
            for (const c of row) {
              const td = document.createElement("td");
              td.textContent = c;
              tr.appendChild(td);
            }
            tbl.appendChild(tr);
          }
          bodyWrap.appendChild(tbl);
          continue;
        }
        if (blk.role === "image") {
          const ph = document.createElement("div");
          ph.className = "paper-img-placeholder";
          ph.textContent = "[Figure preserved in exported .docx]";
          bodyWrap.appendChild(ph);
          continue;
        }
        if (!inBodyCol && !hdrRoles.has(blk.role)) inBodyCol = true;
        if (blk.role === "en_back_heading" && /^References?/i.test(blk.text.trim())) {
          appendAutoEn();
        }
        const baseText = typeof blk.editableText === "string" && blk.editableText.length ? blk.editableText : blk.text;
        const node = makeParaNode(blk, baseText, `p-${blk.role}`, false, false);
        (inBodyCol ? bodyWrap : hdr).appendChild(node);
      }
      appendAutoEn();
      sheet.appendChild(hdr);
      sheet.appendChild(bodyWrap);
    }

    if (footnotes && footnotes.length) {
      const div = document.createElement("div");
      div.className = "paper-section-divider";
      div.innerHTML = "<span>首页脚注（word/footnotes.xml）</span>";
      sheet.appendChild(div);
      for (const fn of footnotes) {
        const deleted = state.edition === "zh" && isFnDeletedByRule(fn.id, fn.pIdxInFn);
        const node = makeParaNode(fn, fn.text, "paper-fn-item", deleted, false);
        if (deleted && state.previewMode === "edit") {
          node.title = "已识别为冗余作者简介，导出 Word 时将通过原生修订删除";
        }
        sheet.appendChild(node);
      }
    }

    if (endnotes && endnotes.length) {
      const div = document.createElement("div");
      div.className = "paper-section-divider";
      div.innerHTML = "<span>尾注参考文献（word/endnotes.xml · GB/T 7714-2025 自动修订）</span>";
      sheet.appendChild(div);
      for (const en of endnotes) {
        const node = makeParaNode(en, en.rawText || en.text, "paper-en-item", false, false);
        sheet.appendChild(node);
      }
    }
  }

  function focusPreviewForIssue(it) {
    if (state.viewMode === "list") return;
    let key = `body:${it.paraIdx}`;
    if (it.target === "footnote") key = `fn:${it.fnId}:${it.fnParaIdx}`;
    else if (it.target === "endnote") key = `en:${it.endnoteId}:${it.endnoteParaIdx || 0}`;
    const el = $("paperSheet").querySelector(`[data-preview-key="${CSS.escape(key)}"]`);
    if (!el) return;
    el.scrollIntoView({ behavior: "smooth", block: "center" });
    el.classList.remove("is-flash");
    void el.offsetWidth;
    el.classList.add("is-flash");
    setTimeout(() => el.classList.remove("is-flash"), 1400);
  }

  function renderIssues() {
    const list = filteredIssues();
    const container = $("issueList");
    const empty = $("emptyState");
    if (!list.length) {
      container.innerHTML = "";
      empty.classList.remove("hidden");
      updateStats();
      return;
    }
    empty.classList.add("hidden");
    container.innerHTML = list
      .map((it) => {
        const badgeCls = it.action === "revise" ? "badge-revise" : "badge-comment";
        const badgeText = it.action === "revise" ? "修订模式" : "批注提醒";
        const diffHtml =
          it.action === "revise"
            ? `<div class="issue-diff">${escapeHtml(it.before)}<del>${escapeHtml(it.found)}</del><ins>${escapeHtml(it.suggest)}</ins>${escapeHtml(it.after)}</div>`
            : `<div class="issue-diff">${escapeHtml(it.before)}<strong>${escapeHtml(it.found)}</strong>${escapeHtml(it.after)} → 建议：${escapeHtml(it.suggest)}</div>`;
        return `
          <label class="issue-item" data-issue-id="${it.id}">
            <input type="checkbox" data-id="${it.id}" ${it.enabled ? "checked" : ""} />
            <div>
              <div class="issue-head">
                <span class="badge ${badgeCls}">${badgeText}</span>
                <span class="badge badge-cat">${categoryLabel(it.category)}</span>
                <span class="issue-loc">${escapeHtml(it.locLabel || `第 ${it.paraIdx + 1} 段`)}</span>
              </div>
              <p class="issue-msg">${escapeHtml(it.message)}</p>
              ${diffHtml}
            </div>
          </label>
        `;
      })
      .join("");

    container.querySelectorAll('input[type="checkbox"]').forEach((cb) => {
      cb.addEventListener("change", (e) => {
        const id = Number(e.target.dataset.id);
        const item = state.issues.find((x) => x.id === id);
        if (item) {
          item.enabled = e.target.checked;
          updateStats();
          renderPreview();
        }
      });
    });

    container.querySelectorAll(".issue-item").forEach((card) => {
      card.addEventListener("click", (e) => {
        if (e.target.tagName === "INPUT") return;
        const id = Number(card.dataset.issueId);
        const item = state.issues.find((x) => x.id === id);
        if (item) focusPreviewForIssue(item);
      });
    });

    updateStats();
  }

  async function runAnalysis() {
    if (!state.arrayBuffer) return;
    try {
      const opts = getOptions();
      const res = await window.CMC_ENGINE.analyzeDocx(
        state.arrayBuffer.slice(0),
        state.edition,
        opts
      );
      state.issues = res.issues;
      state.stats = res.stats;
      state.preview = res.preview;
      $("fileName").textContent = state.file.name;
      $("wordCount").textContent = `约 ${res.stats.totalWords} 字 · ${res.stats.paragraphCount} 段`;
      $("workspace").classList.remove("hidden");
      renderIssues();
      renderPreview();
      showToast(`本地分析完成：检出 ${res.issues.length} 项（可直接在右侧预览编辑）`);
    } catch (err) {
      console.error(err);
      showToast("解析失败：" + (err.message || err));
    }
  }

  async function handleFile(file) {
    if (!file) return;
    if (!file.name.toLowerCase().endsWith(".docx")) {
      showToast("请上传 .docx 格式的 Word 稿件");
      return;
    }
    state.file = file;
    state.manualEdits = {};
    state.arrayBuffer = await file.arrayBuffer();
    await runAnalysis();
  }

  // 刊别切换
  document.querySelectorAll(".edition-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".edition-btn").forEach((b) => {
        b.classList.remove("active");
        b.setAttribute("aria-pressed", "false");
      });
      btn.classList.add("active");
      btn.setAttribute("aria-pressed", "true");
      state.edition = btn.dataset.edition;
      state.manualEdits = {};
      if (state.arrayBuffer) runAnalysis();
    });
  });

  // 视图模式切换（分屏对照 / 仅校对清单 / 全屏在线预览与编辑）
  document.querySelectorAll(".view-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".view-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.viewMode = btn.dataset.view;
      const grid = $("workspaceGrid");
      grid.classList.remove("view-split", "view-list", "view-preview");
      grid.classList.add(`view-${state.viewMode}`);
    });
  });

  // 预览模式切换（直接编辑 / 修订痕迹对比）
  document.querySelectorAll(".pmode-btn").forEach((btn) => {
    btn.addEventListener("click", () => {
      document.querySelectorAll(".pmode-btn").forEach((b) => b.classList.remove("active"));
      btn.classList.add("active");
      state.previewMode = btn.dataset.pmode;
      renderPreview();
    });
  });

  // 撤销全部手动修改
  $("btnResetManual").addEventListener("click", () => {
    state.manualEdits = {};
    updateManualCount();
    renderPreview();
    showToast("已撤销全部手动修改");
  });

  // 拖拽上传
  const dropzone = $("dropzone");
  const fileInput = $("fileInput");
  dropzone.addEventListener("click", () => fileInput.click());
  dropzone.addEventListener("keydown", (e) => {
    if (e.key === "Enter" || e.key === " ") {
      e.preventDefault();
      fileInput.click();
    }
  });
  fileInput.addEventListener("change", (e) => handleFile(e.target.files[0]));
  ["dragenter", "dragover"].forEach((ev) => {
    dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropzone.classList.add("dragover");
    });
  });
  ["dragleave", "drop"].forEach((ev) => {
    dropzone.addEventListener(ev, (e) => {
      e.preventDefault();
      dropzone.classList.remove("dragover");
    });
  });
  dropzone.addEventListener("drop", (e) => {
    handleFile(e.dataTransfer.files[0]);
  });

  // 筛选标签
  $("filterTabs").addEventListener("click", (e) => {
    const btn = e.target.closest(".tab");
    if (!btn) return;
    document.querySelectorAll("#filterTabs .tab").forEach((t) => t.classList.remove("active"));
    btn.classList.add("active");
    state.filter = btn.dataset.filter;
    renderIssues();
  });

  // 全选 / 全不选（仅当前筛选可见项）
  $("btnSelectAll").addEventListener("click", () => {
    filteredIssues().forEach((it) => (it.enabled = true));
    renderIssues();
    renderPreview();
  });
  $("btnSelectNone").addEventListener("click", () => {
    filteredIssues().forEach((it) => (it.enabled = false));
    renderIssues();
    renderPreview();
  });

  // 重新检查
  $("btnReanalyze").addEventListener("click", runAnalysis);

  // 导出 JSON 报告
  $("btnExportJson").addEventListener("click", () => {
    if (!state.file) return;
    const payload = {
      file: state.file.name,
      edition: state.edition,
      generatedAt: new Date().toISOString(),
      stats: state.stats,
      manualEditCount: Object.keys(state.manualEdits).length,
      issues: state.issues
    };
    const blob = new Blob([JSON.stringify(payload, null, 2)], {
      type: "application/json;charset=utf-8"
    });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = state.file.name.replace(/\.docx$/i, "") + "_检查报告.json";
    a.click();
    URL.revokeObjectURL(url);
  });

  // 下载带修订模式的 Word
  $("btnDownloadDocx").addEventListener("click", async () => {
    if (!state.arrayBuffer || !state.file) return;
    try {
      const btn = $("btnDownloadDocx");
      btn.disabled = true;
      btn.textContent = "正在生成 Word…";
      const blob = await window.CMC_ENGINE.buildRevisedDocx(
        state.arrayBuffer.slice(0),
        state.edition,
        state.issues,
        getOptions(),
        state.manualEdits
      );
      const suffix = state.edition === "zh" ? "_中文版排版修订版.docx" : "_英文版排版修订版.docx";
      const outName = state.file.name.replace(/\.docx$/i, "") + suffix;
      const url = URL.createObjectURL(blob);
      const a = document.createElement("a");
      a.href = url;
      a.download = outName;
      a.click();
      URL.revokeObjectURL(url);
      showToast(`已生成：${outName}`);
    } catch (err) {
      console.error(err);
      showToast("生成失败：" + (err.message || err));
    } finally {
      const btn = $("btnDownloadDocx");
      btn.disabled = false;
      btn.textContent = "下载带修订模式的 Word";
    }
  });
})();
