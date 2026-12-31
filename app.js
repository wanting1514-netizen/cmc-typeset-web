/* 交互逻辑（纯本地浏览器内存处理） */
(function () {
  "use strict";

  const state = {
    edition: "zh",
    file: null,
    arrayBuffer: null,
    issues: [],
    stats: null,
    filter: "all",
    severity: "all"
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
      galley: $("optGalley") ? $("optGalley").checked : true,
      format: $("optFormat").checked,
      punct: $("optPunct").checked,
      words: $("optWords").checked,
      meta: $("optMeta").checked,
      refs: $("optRefs") ? $("optRefs").checked : true,
      comments: $("optComments").checked
    };
  }

  function categoryLabel(cat) {
    return { punct: "标点/间距", term: "术语/拼音/拼写", meta: "版式/结构", ref: "参考文献" }[cat] || cat;
  }

  function filteredIssues() {
    let list = state.issues;
    if (state.severity !== "all") {
      list = list.filter((it) => (it.severity || "MINOR") === state.severity);
    }
    if (state.filter === "all") return list;
    if (state.filter === "galley" || state.filter === "layout") {
      return list.filter((it) => (it.stage || (it.category === "meta" ? "layout" : "galley")) === state.filter);
    }
    if (state.filter === "revise" || state.filter === "comment") {
      return list.filter((it) => it.action === state.filter);
    }
    return list.filter((it) => it.category === state.filter);
  }

  function updateStats() {
    const active = state.issues.filter((it) => it.enabled);
    const revCount = active.filter((it) => it.action === "revise").length;
    const comCount = active.filter((it) => it.action === "comment").length;
    const galleyCount = state.issues.filter((it) => (it.stage || (it.category === "meta" ? "layout" : "galley")) === "galley").length;
    const layoutCount = state.issues.length - galleyCount;
    const sev = { CRITICAL: 0, MAJOR: 0, MINOR: 0, STYLE: 0 };
    state.issues.forEach((it) => {
      const k = it.severity || "MINOR";
      if (sev[k] !== undefined) sev[k]++;
    });
    $("statTotal").textContent = state.issues.length;
    $("statRevise").textContent = revCount;
    $("statComment").textContent = comCount;
    $("statTables").textContent = state.stats ? state.stats.tableCount : 0;
    if ($("statGalley")) $("statGalley").textContent = galleyCount;
    if ($("statLayout")) $("statLayout").textContent = layoutCount;
    if ($("sevCritical")) $("sevCritical").textContent = sev.CRITICAL;
    if ($("sevMajor")) $("sevMajor").textContent = sev.MAJOR;
    if ($("sevMinor")) $("sevMinor").textContent = sev.MINOR;
    if ($("sevStyle")) $("sevStyle").textContent = sev.STYLE;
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
        const stage = it.stage || (it.category === "meta" ? "layout" : "galley");
        const stageCls = stage === "galley" ? "badge-galley" : "badge-layout";
        const stageText = stage === "galley" ? "清样" : "版式";
        const sev = it.severity || "MINOR";
        const sevCls = `badge-sev-${sev}`;
        const diffHtml =
          it.action === "revise"
            ? `<div class="issue-diff">${escapeHtml(it.before)}<del>${escapeHtml(it.found)}</del><ins>${escapeHtml(it.suggest)}</ins>${escapeHtml(it.after)}</div>`
            : `<div class="issue-diff">${escapeHtml(it.before)}<strong>${escapeHtml(it.found)}</strong>${escapeHtml(it.after)} → 建议：${escapeHtml(it.suggest)}</div>`;
        return `
          <label class="issue-item">
            <input type="checkbox" data-id="${it.id}" ${it.enabled ? "checked" : ""} />
            <div>
              <div class="issue-head">
                <span class="issue-id">[#${it.id}]</span>
                <span class="badge ${sevCls}">${sev}</span>
                <span class="badge ${stageCls}">${stageText}</span>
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
        }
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
      $("fileName").textContent = state.file.name;
      $("wordCount").textContent = `约 ${res.stats.totalWords} 字 · ${res.stats.paragraphCount} 段`;
      $("workspace").classList.remove("hidden");
      renderIssues();
      showToast(`本地分析完成：检出 ${res.issues.length} 项`);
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
      if (state.arrayBuffer) runAnalysis();
    });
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

  // 严重度筛选（awesome-paper-proofreading 四级）
  if ($("severityBar")) {
    $("severityBar").addEventListener("click", (e) => {
      const btn = e.target.closest(".sev-pill");
      if (!btn) return;
      document.querySelectorAll("#severityBar .sev-pill").forEach((p) => p.classList.remove("active"));
      btn.classList.add("active");
      state.severity = btn.dataset.sev;
      renderIssues();
    });
  }

  // 全选 / 全不选 / 仅 CRITICAL+MAJOR / 取消 STYLE
  $("btnSelectAll").addEventListener("click", () => {
    filteredIssues().forEach((it) => (it.enabled = true));
    renderIssues();
  });
  $("btnSelectNone").addEventListener("click", () => {
    filteredIssues().forEach((it) => (it.enabled = false));
    renderIssues();
  });
  if ($("btnSelectCritMajor")) {
    $("btnSelectCritMajor").addEventListener("click", () => {
      state.issues.forEach((it) => {
        const s = it.severity || "MINOR";
        it.enabled = s === "CRITICAL" || s === "MAJOR";
      });
      renderIssues();
      showToast("已仅勾选 CRITICAL 与 MAJOR 项");
    });
  }
  if ($("btnUncheckStyle")) {
    $("btnUncheckStyle").addEventListener("click", () => {
      state.issues.forEach((it) => {
        if ((it.severity || "MINOR") === "STYLE") it.enabled = false;
      });
      renderIssues();
      showToast("已取消全部 STYLE 建议项");
    });
  }

  // 全量知识库纯本地实时检索
  (function initKbBrowser() {
    const kb = window.CMC_KB;
    if (!kb || !$("kbResults")) return;
    const catNames = {
      books: "古籍",
      herbs: "中药",
      formulas: "方剂",
      acupoints: "经穴",
      persons: "名医",
      terms: "WHO/术语"
    };
    const counts = (kb.meta && kb.meta.counts) || {};
    if ($("kbTotalCount")) $("kbTotalCount").textContent = (counts.total || 0).toLocaleString();
    if ($("kbBreakdown")) {
      $("kbBreakdown").textContent =
        `古籍 ${counts.books || 0} 部 · 中药 ${counts.herbs || 0} 味 · 方剂 ${counts.formulas || 0} 首 · ` +
        `经穴 ${counts.acupoints || 0} 个 · 名医/作者 ${counts.persons || 0} 位 · WHO 2022/CMC 术语 ${counts.terms || 0} 条` +
        `（合计 ${counts.total || 0} 条，全部保存在浏览器本地）`;
    }
    const flat = [];
    for (const cat of Object.keys(catNames)) {
      const obj = kb[cat] || {};
      for (const [zh, arr] of Object.entries(obj)) {
        flat.push({
          cat,
          catLabel: catNames[cat],
          zh,
          pinyin: arr[0] || "",
          val: arr[1] || "",
          src: arr[2] || "",
          extra: arr[3] || "",
          hay: `${zh} ${arr[0] || ""} ${arr[1] || ""} ${arr[3] || ""}`.toLowerCase()
        });
      }
    }
    const renderKb = () => {
      const cat = $("kbCategorySelect").value;
      const q = ($("kbSearchInput").value || "").trim().toLowerCase();
      const hits = [];
      let totalMatched = 0;
      for (const row of flat) {
        if (cat !== "all" && row.cat !== cat) continue;
        if (q && !row.hay.includes(q)) continue;
        totalMatched++;
        if (hits.length < 60) hits.push(row);
      }
      $("kbResults").innerHTML = hits
        .map(
          (r) =>
            `<tr><td>${escapeHtml(r.catLabel)}</td><td><strong>${escapeHtml(r.zh)}</strong></td><td>${escapeHtml(r.pinyin)}</td><td>${escapeHtml(r.val)}${r.extra ? ` <span style="color:#665f57">(${escapeHtml(r.extra)})</span>` : ""}</td><td>${escapeHtml(r.src)}</td></tr>`
        )
        .join("");
      $("kbResultHint").textContent =
        totalMatched > 60
          ? `共匹配 ${totalMatched.toLocaleString()} 条，仅展示前 60 条，请输入更精确的关键词缩小范围。`
          : `共匹配 ${totalMatched.toLocaleString()} 条。`;
    };
    $("kbCategorySelect").addEventListener("change", renderKb);
    $("kbSearchInput").addEventListener("input", renderKb);
    renderKb();
  })();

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
        getOptions()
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
