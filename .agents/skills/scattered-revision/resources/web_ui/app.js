/* -*- coding: utf-8 -*-
 * Standardized Scheme A (鼠尾草青 · 云母暖白) Desktop Frontend Controller
 * 100% Zero-Intrusion Bridge over ScatteredRevisionApp & All 6 Sub-Panels
 */
(function () {
  "use strict";

  // ---------------- Crisp Inline Vector Icons (Zero Win32 Emoji Glitch) ----------------
  const ICONS = {
    play: '<svg width="14" height="14" viewBox="0 0 24 24" fill="currentColor" aria-hidden="true"><path d="M7 5.5v13l11-6.5-11-6.5z"/></svg>',
    spin: '<svg class="spin" width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.4" stroke-linecap="round" aria-hidden="true"><path d="M21 12a9 9 0 1 1-6.2-8.56"/></svg>',
    folder: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 7a2 2 0 0 1 2-2h4l2 2h8a2 2 0 0 1 2 2v8a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V7z"/></svg>',
    upload: '<svg width="15" height="15" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M21 15v4a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2v-4"/><polyline points="17 8 12 3 7 8"/><line x1="12" y1="3" x2="12" y2="15"/></svg>',
    reset: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="M3 12a9 9 0 1 0 3-6.7L3 8"/><path d="M3 3v5h5"/></svg>',
    check: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><polyline points="20 6 9 17 4 12"/></svg>',
    key: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><circle cx="7.5" cy="15.5" r="4.5"/><path d="m21 2-9.6 9.6"/><path d="m15.5 7.5 3 3L22 7l-3-3"/></svg>',
    sliders: '<svg width="13" height="13" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><line x1="4" y1="21" x2="4" y2="14"/><line x1="4" y1="10" x2="4" y2="3"/><line x1="12" y1="21" x2="12" y2="12"/><line x1="12" y1="8" x2="12" y2="3"/><line x1="20" y1="21" x2="20" y2="16"/><line x1="20" y1="12" x2="20" y2="3"/><line x1="1" y1="14" x2="7" y2="14"/><line x1="9" y1="8" x2="15" y2="8"/><line x1="17" y1="16" x2="23" y2="16"/></svg>'
  };

  // ---------------- Navigation Groups (4 Low-Saturation Morandi Accents) ----------------
  const NAV_GROUPS = [
    {
      id: "core",
      title: "核心改点与查重",
      cls: "grp-core",
      items: [
        { key: "main", title: "零散改点整理" },
        { key: "recolor", title: "同步标记目标语颜色" },
        { key: "fa", title: "全篇改点整理" },
        { key: "dd", title: "改点稿查重" },
        { key: "ingest", title: "改点入库与通读定稿" }
      ]
    },
    {
      id: "final",
      title: "字数与分篇定稿",
      cls: "grp-final",
      items: [
        { key: "wc", title: "英文字数统计" },
        { key: "fel", title: "分part稿合并/拆分" },
        { key: "quote_check", title: "讲道稿排查神话" },
        { key: "typeset", title: "排版组登记改点" },
        { key: "book_update", title: "书籍改点更新" }
      ]
    },
    {
      id: "media",
      title: "影视诗歌与质检",
      cls: "grp-media",
      items: [
        { key: "hymn_rev", title: "诗歌改点" },
        { key: "hymn_ingest", title: "诗歌改底稿" },
        { key: "movie_suite", title: "电影排查与改编稿" },
        { key: "quality_suite", title: "术语一致性与防卡顿" },
        { key: "foreign_mix", title: "第三列掺杂外文检查" }
      ]
    },
    {
      id: "config",
      title: "全局配置",
      cls: "grp-config",
      items: [
        { key: "settings", title: "系统设置" }
      ]
    }
  ];

  const TAB_META = {};
  NAV_GROUPS.forEach((g) => {
    g.items.forEach((it) => {
      TAB_META[it.key] = { title: it.title, groupTitle: g.title, groupId: g.id };
    });
  });

  // ---------------- Live Client State ----------------
  let S = {
    version: "2.4.1",
    active_tab: "main",
    any_running: false,
    running_flags: {},
    net_health: {},
    update_info: null,
    oauth: { has_json: false, json_filename: "", project_id: "", is_authorized: false, email: "" },
    options: {
      lang_combos: ["AUTO - 自动识别（按总库目录/文件名）"],
      models: [],
      api_modes: [],
      rotations: [],
      fel_quotes: [],
      bu_groups: ["自动识别 (推荐)"],
      languages_raw: []
    },
    subtabs: { fel: 0, ingest: 0, movie: 0, quality: 0 },
    vars: { app: {}, ingest: {}, book_update: {}, hymn_rev: {}, hymn_ingest: {}, movie: {}, quality: {}, foreign_mix: {} },
    texts: {},
    tables: { rc: [], dd: [], wc: [], fel: [], fel_split: [], hi_preview: [], sm_direct_count: 0 }
  };
  let LOGS = {};

  let renderedRouteSig = "";
  const tableSignatures = {};
  const tableSelections = { rc: new Set(), dd: new Set(), wc: new Set(), fel: new Set(), fel_split: new Set(), hi_preview: new Set() };
  const lastBackendSelections = {};
  const lastLocalEdit = {};
  let rowDrag = null;
  const logSignatures = {};
  const pendingDebounces = new Map();
  const runTimers = {};
  let activeModalKind = "";
  let langSearchQuery = "";
  let keyTestState = { running: false, total: 0, done: 0, pct: 0, model: "", items: [], summary: "", prunable_count: 0 };
  let updateModalState = { phase: "idle", pct: 0, message: "", error: "" };

  // ---------------- Utilities & Host Messaging ----------------
  function esc(v) {
    return String(v == null ? "" : v)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }

  function postHost(payload) {
    if (window.chrome && window.chrome.webview && typeof window.chrome.webview.postMessage === "function") {
      window.chrome.webview.postMessage(payload);
    }
  }

  function postDropToHost(zone, fileList, label) {
    const payload = { type: "file_drop", zone: zone, label: label || "" };
    const wv = window.chrome && window.chrome.webview;
    if (wv && typeof wv.postMessageWithAdditionalObjects === "function") {
      wv.postMessageWithAdditionalObjects(payload, Array.from(fileList || []));
    } else if (wv && typeof wv.postMessage === "function") {
      wv.postMessage(payload);
    }
  }

  function flushPendingInputs() {
    pendingDebounces.forEach((entry) => {
      clearTimeout(entry.timer);
      entry.fn();
    });
    pendingDebounces.clear();
  }

  function getVar(scope, name, fallback) {
    const bucket = (S.vars && S.vars[scope]) || {};
    return name in bucket ? bucket[name] : fallback;
  }

  function sendVar(scope, name, value) {
    if (!S.vars[scope]) S.vars[scope] = {};
    S.vars[scope][name] = value;
    // `commit: true` = deliberate change (blur / Enter / pick) -> backend may remember it in path history
    postHost({ type: "set_var", scope: scope, name: name, value: value, commit: true });
    patchConditionalStates();
  }

  function sendVarDebounced(scope, name, value) {
    if (!S.vars[scope]) S.vars[scope] = {};
    S.vars[scope][name] = value;
    const key = "var:" + scope + ":" + name;
    lastLocalEdit[key] = Date.now();
    if (pendingDebounces.has(key)) clearTimeout(pendingDebounces.get(key).timer);
    const fn = () => {
      pendingDebounces.delete(key);
      postHost({ type: "set_var", scope: scope, name: name, value: value });
    };
    pendingDebounces.set(key, { timer: setTimeout(fn, 130), fn: fn });
  }

  function sendTextDebounced(name, value) {
    S.texts[name] = value;
    const key = "txt:" + name;
    lastLocalEdit[key] = Date.now();
    if (pendingDebounces.has(key)) clearTimeout(pendingDebounces.get(key).timer);
    const fn = () => {
      pendingDebounces.delete(key);
      postHost({ type: "set_text", name: name, value: value });
    };
    pendingDebounces.set(key, { timer: setTimeout(fn, 140), fn: fn });
  }

  window.sendAction = function (cmd, extra) {
    flushPendingInputs();
    postHost(Object.assign({ type: "action", cmd: cmd }, extra || {}));
  };

  window.sendTableAction = function (cmd, tableId) {
    const sel = Array.from(tableSelections[tableId] || []).sort((a, b) => a - b);
    window.sendAction(cmd, { indices: sel });
    if (cmd.indexOf("remove") >= 0 || cmd.indexOf("clear") >= 0) {
      tableSelections[tableId] = new Set();
    } else if (sel.length && /_move_(up|down)$/.test(cmd)) {
      // Optimistically follow the moved rows so rapid repeated clicks keep moving the SAME item
      const total = ((S.tables && S.tables[tableId]) || []).length;
      const up = /_move_up$/.test(cmd);
      if ((up && sel[0] > 0) || (!up && sel[sel.length - 1] < total - 1)) {
        tableSelections[tableId] = new Set(sel.map((i) => (up ? i - 1 : i + 1)));
        applyRowSelectionClasses(tableId);
      }
    }
  };

  window.switchTab = function (tabKey) {
    flushPendingInputs();
    S.active_tab = tabKey;
    postHost({ type: "switch_tab", tab: tabKey });
    syncAll();
  };

  window.switchSubtab = function (group, idx) {
    flushPendingInputs();
    S.subtabs[group] = idx;
    postHost({ type: "switch_subtab", group: group, index: idx });
    syncAll();
  };

  // ---------------- Reusable Standardized UI Builders ----------------
  function buildDropZone(zone, text, clickCmd) {
    const clickAttr = clickCmd ? `onclick="sendAction('${esc(clickCmd)}')"` : "";
    return `<div class="drop-zone" data-drop-zone="${esc(zone)}" data-drop-label="智能识别区（自动归位到对应栏位）" ${clickAttr}>
      ${ICONS.upload}
      <span>${esc(text)}</span>
    </div>`;
  }

  function buildPathRow(opts) {
    const reqHtml = opts.required ? `<span class="req-star">*</span>` : (opts.optional ? `<span class="opt-tag">可选</span>` : "");
    const dropAttr = opts.zone ? `data-drop-zone="${esc(opts.zone)}" data-drop-label="${esc(opts.label)}"` : "";
    const enAttr = opts.enableIf ? `data-enable-if="${esc(opts.enableIf)}"` : "";
    let labelCell = `<div class="form-label">${esc(opts.label)} ${reqHtml}</div>`;
    if (opts.checkVar) {
      labelCell = `<label class="chk-label" style="font-weight:600;">
        <input type="checkbox" data-var-scope="${esc(opts.scope || "app")}" data-var-name="${esc(opts.checkVar)}" />
        <span>${esc(opts.label)}</span>
      </label>`;
    }
    let btnHtml = "";
    if (opts.buttons && opts.buttons.length === 2) {
      btnHtml = `<div class="btn-pair">
        <button type="button" class="btn btn-sm" ${enAttr} onclick="sendAction('${esc(opts.buttons[0].cmd)}')">${esc(opts.buttons[0].label)}</button>
        <button type="button" class="btn btn-sm" ${enAttr} onclick="sendAction('${esc(opts.buttons[1].cmd)}')">${esc(opts.buttons[1].label)}</button>
      </div>`;
    } else if (opts.buttons && opts.buttons.length === 1) {
      btnHtml = `<button type="button" class="btn btn-sm btn-full" ${enAttr} onclick="sendAction('${esc(opts.buttons[0].cmd)}')">${esc(opts.buttons[0].label)}</button>`;
    }
    const inputHtml = `<input type="text" class="inp" data-var-scope="${esc(opts.scope || "app")}" data-var-name="${esc(opts.varName)}" placeholder="${esc(opts.placeholder || "支持直接拖入或点击右侧按钮选择...")}" ${enAttr} />`;
    const inputCell = opts.historyField
      ? `<div class="inp-hist-wrap">
          ${inputHtml}
          <button type="button" class="hist-btn" data-hist-field="${esc(opts.historyField)}" data-hist-var="${esc(opts.varName)}" data-hist-check="${esc(opts.checkVar || "")}" data-hist-label="${esc(opts.label)}" aria-haspopup="listbox" aria-expanded="false" title="常用路径历史：点击选择之前用过的路径">
            <span class="hist-btn-txt">常用</span><span class="hist-count" data-hist-count="1"></span><span class="hist-caret" aria-hidden="true">▾</span>
          </button>
        </div>`
      : inputHtml;
    return `<div class="form-row" ${dropAttr}>
      ${labelCell}
      ${inputCell}
      ${btnHtml}
    </div>`;
  }

  function buildCheck(scope, varName, label, extraAttr) {
    return `<label class="chk-label">
      <input type="checkbox" data-var-scope="${esc(scope)}" data-var-name="${esc(varName)}" ${extraAttr || ""} />
      <span>${esc(label)}</span>
    </label>`;
  }

  function buildRadio(scope, varName, val, label) {
    return `<label class="chk-label">
      <input type="radio" name="rad_${esc(scope)}_${esc(varName)}" data-radio-scope="${esc(scope)}" data-radio-name="${esc(varName)}" value="${esc(val)}" />
      <span>${esc(label)}</span>
    </label>`;
  }

  function buildSelect(scope, varName, optionsSource, extraStyle, enableIf) {
    const enAttr = enableIf ? `data-enable-if="${esc(enableIf)}"` : "";
    return `<select class="sel" style="${extraStyle || ""}" data-var-scope="${esc(scope)}" data-var-name="${esc(varName)}" data-options-src="${esc(optionsSource)}" ${enAttr}></select>`;
  }

  function buildSegTabs(group, items) {
    const cur = Number(S.subtabs[group] || 0);
    const btns = items.map((lbl, idx) => {
      const sel = idx === cur;
      return `<button type="button" role="tab" aria-selected="${sel ? "true" : "false"}" class="seg-tab ${sel ? "active" : ""}" onclick="switchSubtab('${esc(group)}', ${idx})">${esc(lbl)}</button>`;
    }).join("");
    return `<div class="seg-tabs" role="tablist" aria-label="子功能切换">${btns}</div>`;
  }

  function buildTable(tableId, headers, dropZone, emptyText, listName, extra) {
    const ths = headers.map((h) => `<th scope="col">${esc(h)}</th>`).join("");
    const dz = dropZone ? `data-drop-zone="${esc(dropZone)}"` : "";
    const ln = listName ? `data-list-name="${esc(listName)}"` : "";
    const rc = extra && extra.reorderCmd ? `data-reorder-cmd="${esc(extra.reorderCmd)}"` : "";
    return `<div class="table-wrap" tabindex="0" role="region" aria-label="${esc(tableId)} 列表" ${dz}>
      <table class="data-table" data-table-id="${esc(tableId)}" data-empty-text="${esc(emptyText || "暂无数据，支持直接拖入文件或文件夹")}" ${ln} ${rc}>
        <thead><tr>${ths}</tr></thead>
        <tbody></tbody>
      </table>
    </div>`;
  }

  function buildExecCard(cfg) {
    const secBtns = (cfg.secondary || []).map((b) =>
      `<button type="button" class="btn btn-secondary" data-run-disable="1" onclick="${b.onclick ? b.onclick : `sendAction('${esc(b.cmd)}')`}">${b.icon || ""}${esc(b.label)}</button>`
    ).join("");
    const extraRight = (cfg.extraRight || []).map((b) =>
      `<button type="button" class="btn" onclick="${b.onclick ? b.onclick : `sendAction('${esc(b.cmd)}')`}">${esc(b.label)}</button>`
    ).join("");
    const openAction = cfg.openOnclick ? cfg.openOnclick : `sendAction('${esc(cfg.openCmd)}')`;
    const resetTab = cfg.resetTab || S.active_tab;
    return `<div class="exec-card" data-prog-scope="${esc(cfg.progScope || "app")}" data-run-flag="${esc(cfg.runFlag || "app")}" data-prog-var="${esc(cfg.progVar || "progress_var")}" data-stage-var="${esc(cfg.stageVar || "stage_var")}" data-pct-var="${esc(cfg.pctVar || "pct_timer_var")}">
      <div class="exec-top">
        <div class="exec-left">
          <button type="button" class="btn btn-primary" data-primary-cta="1" data-cta-label="${esc(cfg.primaryLabel)}" onclick="sendAction('${esc(cfg.primaryCmd)}')">
            <span class="cta-icon">${ICONS.play}</span>
            <span class="cta-text">${esc(cfg.primaryLabel)}</span>
          </button>
          ${secBtns}
        </div>
        <div class="exec-right">
          ${extraRight}
          <button type="button" class="btn" onclick="${openAction}">${ICONS.folder}<span>打开输出目录</span></button>
          <button type="button" class="btn btn-ghost" data-run-disable="1" onclick="sendAction('reset_tab', { tab: '${esc(resetTab)}' })">${ICONS.reset}<span>清空重置</span></button>
        </div>
      </div>
      <div class="prog-meta">
        <span class="prog-stage" role="status" aria-live="polite" data-prog-stage-el="1">状态：就绪</span>
        <span class="prog-pct" data-prog-pct-el="1">0%</span>
      </div>
      <progress class="prog-bar" max="100" value="0" aria-label="执行进度" data-prog-bar-el="1"></progress>
    </div>`;
  }

  function buildLogCard(logKey, title) {
    return `<div class="card log-card">
      <div class="card-hdr" style="margin-bottom:6px;">
        <div class="card-title">${esc(title || "实时处理日志")}</div>
        <button type="button" class="btn btn-sm" onclick="sendAction('clear_log', { tab: '${esc(logKey)}' })">清空日志</button>
      </div>
      <div class="log-box selectable-log" data-log-key="${esc(logKey)}"></div>
    </div>`;
  }

  // ---------------- All 15 Page Templates ----------------
  function renderMainTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 文件与总库路径 <span class="card-sub">支持一键混拖中英原稿、外文三语总库文件夹与输出目录</span></div>
          <span title="开启后：「外文三语总库」「核对最新中英底稿」「关联未入库包查重」三栏用过的路径会自动加入各栏右侧「常用 ▾」下拉菜单（每栏最多 12 条，切换别的语种也不会忘记旧路径），并在批处理结束、切换重跑和下次启动时自动保留当前路径。关闭后启动保持空白、不再新增记录。">
            ${buildCheck("app", "sc1_remember_paths_var", "记住常用路径（总库 / 底稿 / 查重包）")}
          </span>
        </div>
        ${buildDropZone("sc1_smart", "将「中英原稿 (.docx / 文件夹) + 外文三语总库目录 + 输出目录」拖入此处自动归位", "sc1_browse_input_file")}
        <div class="form-stack">
          ${buildPathRow({ label: "中英原稿", required: true, varName: "input_docx_var", zone: "sc1_input", placeholder: "选择或拖入单篇中英原稿 .docx 或批量文件夹...", buttons: [{ label: "选文件", cmd: "sc1_browse_input_file" }, { label: "选目录", cmd: "sc1_browse_input_dir" }] })}
          ${buildPathRow({ label: "外文三语总库", required: true, varName: "library_dir_var", zone: "sc1_lib", historyField: "library_dir", placeholder: "选择或拖入目标语种三语总库目录...", buttons: [{ label: "选择目录", cmd: "sc1_browse_lib" }, { label: "刷新索引", cmd: "sc1_refresh_lib" }] })}
          ${buildPathRow({ label: "定稿输出目录", required: true, varName: "output_dir_var", zone: "sc1_out", placeholder: "选择输出定稿保存目录...", buttons: [{ label: "选择目录", cmd: "sc1_browse_out" }] })}
          ${buildPathRow({ label: "核对最新中英底稿", checkVar: "sc1_sync_master_var", varName: "sc1_master_path_var", zone: "sc1_master", historyField: "master_path", enableIf: "app:sc1_sync_master_var", placeholder: "勾选后选入最新中英底稿文件或目录...", buttons: [{ label: "选文件", cmd: "sc1_browse_master_file" }, { label: "选目录", cmd: "sc1_browse_master_dir" }] })}
          ${buildPathRow({ label: "关联未入库包查重", checkVar: "sc1_enable_dedup_var", varName: "sc1_dedup_dir_var", zone: "sc1_dedup", historyField: "dedup_dir", enableIf: "app:sc1_enable_dedup_var", placeholder: "勾选后选入未入库改点包文件夹自动剔重...", buttons: [{ label: "选择目录", cmd: "sc1_browse_dedup" }] })}
        </div>
      </div>

      <div class="card">
        <div class="card-hdr">
          <div class="card-title">2. 语种、命名与输出规范</div>
        </div>
        <div style="display:grid;grid-template-columns:1.2fr 1fr 1fr;gap:10px;align-items:center;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("app", "lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">in 关键词：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="sc1_keyword_var" placeholder="选填，如 fellowship" />
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">自定义名：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="doc_name_var" placeholder="自定义模式生效" />
          </div>
        </div>
        <div class="opts-row" style="margin-top:9px;padding-top:8px;border-top:1px solid var(--border);">
          <span class="form-label">命名与标色：</span>
          ${buildRadio("app", "sc1_naming_mode_var", "scattered", "零散标准命名 (God's words [in 关键词])")}
          ${buildRadio("app", "sc1_naming_mode_var", "keep", "自定义 / 保留原文档名")}
          <span style="color:var(--border-strong);">|</span>
          ${buildRadio("app", "sc1_hl_base_var", "mark_colors", "英外标色（英黄/青 ｜ 外浅蓝底纹/浅灰）")}
          ${buildRadio("app", "sc1_hl_base_var", "revisions_only", "仅输出对比修订")}
        </div>
        <div class="opts-grid" style="margin-top:8px;">
          ${buildCheck("app", "sc1_col1_underline_var", "中文列对应改点标记下划线")}
          ${buildCheck("app", "sc1_balance_cols_var", "三语列宽自动拉齐")}
          ${buildCheck("app", "dual_outputs_var", "同时输出完整留底版与无改点版")}
          ${buildCheck("app", "sc1_split_up_rv_var", "分开输出改点 (UP) 与重译 (RV) 文档")}
          ${buildCheck("app", "sc1_export_raw_var", "导出对比前的「提取三语原稿」供核对")}
          ${buildCheck("app", "sc1_exclude_blue_var", "算字数时排除英文列蓝色字体")}
          ${buildCheck("app", "sc1_enable_ai_var", "使用 AI 辅助分级与中/外精准对齐（无 Key 自动切换本地估算）")}
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "一键输出定稿", primaryCmd: "sc1_run", openCmd: "sc1_open_out", progScope: "app", runFlag: "app", progVar: "progress_var", stageVar: "stage_var", pctVar: "pct_timer_var" })}
      ${buildLogCard("main")}
    `;
  }

  function renderRecolorTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待同步改点稿列表 <span class="card-sub">严格按第 2 列人工定好的黄/青高亮与修订同步重标第 3 列目标语底色</span></div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('rc_add_files')">选择文件</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('rc_add_folder')">选择目录</button>
            <button type="button" class="btn btn-sm" onclick="sendTableAction('rc_remove_selected', 'rc')">移除选中</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('rc_clear_all')">清空列表</button>
          </div>
        </div>
        ${buildDropZone("rc_smart", "拖入已人工调整第 2 列修订或黄/青高亮的三语改点稿 (.docx 或文件夹)", "rc_add_files")}
        ${buildTable("rc", ["序号", "待同步改点稿文档名", "所在目录", "状态"], "rc_smart", "尚未载入待同步文档，请拖入 .docx 或点击右上角选择", "rc_files")}
        <div class="summary-bar" data-bind-text="app:rc_summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 输出目录与同步规则</div></div>
        <div class="form-stack">
          ${buildPathRow({ label: "输出保存目录", optional: true, varName: "rc_output_dir_var", zone: "rc_out", placeholder: "留空则默认在原文档旁自动生成同步后文档...", buttons: [{ label: "选择目录", cmd: "rc_browse_out" }] })}
        </div>
        <div style="display:grid;grid-template-columns:1.4fr 1fr;gap:12px;margin-top:8px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("app", "rc_lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">文件名日期：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="rc_date_var" placeholder="YYYYMMDD" />
          </div>
        </div>
        <div class="opts-row" style="margin-top:8px;">
          ${buildRadio("app", "rc_highlight_mode_var", "all_three", "三列同步标色（英黄/青 ｜ 外浅蓝底纹/浅灰 ｜ 中文改点下划线）")}
          ${buildRadio("app", "rc_highlight_mode_var", "en_foreign", "仅英外标色（中文不标下划线）")}
        </div>
        <div class="opts-grid" style="margin-top:6px;">
          ${buildCheck("app", "rc_balance_cols_var", "三语列宽自动拉齐")}
          ${buildCheck("app", "rc_dual_outputs_var", "同时导出完整留底版（发译者仅改点版 + 完整版）")}
          ${buildCheck("app", "rc_enable_ai_var", "使用 AI 精准对齐目标语颜色（复用系统设置密钥池）")}
          ${buildCheck("app", "rc_exclude_blue_var", "算字数时排除英文列蓝色字体（含紧贴标点）")}
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始同步标记目标语颜色", primaryCmd: "rc_run", openCmd: "rc_open_out", progScope: "app", runFlag: "app", progVar: "rc_progress_var", stageVar: "rc_stage_var", pctVar: "rc_pct_timer_var" })}
      ${buildLogCard("recolor")}
    `;
  }

  function renderFullArticleTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待提取篇目名单与总库路径</div>
          <div style="display:flex;align-items:center;gap:8px;">
            <span class="card-sub" data-bind-text="app:fa_title_count_var"></span>
            <button type="button" class="btn btn-sm" data-enable-if="app:fa_use_titles_var" onclick="sendAction('fa_import_titles')">导入标题文档</button>
            <button type="button" class="btn btn-sm btn-ghost" data-enable-if="app:fa_use_titles_var" onclick="sendAction('fa_clear_titles')">清空名单</button>
          </div>
        </div>
        ${buildDropZone("fa_smart", "支持一键拖入标题名单 (.docx/.txt)、最新中英底稿包、外文三语总库与输出目录", "fa_import_titles")}
        <div style="margin-bottom:8px;">
          ${buildCheck("app", "fa_use_titles_var", "按标题列表提取篇目（取消勾选则直接将「最新中英底稿包」与「外文三语总库」按顺序逐篇对比）")}
        </div>
        <textarea class="txt" rows="3" data-text-bind="fa_titles" data-drop-zone="fa_titles" data-enable-if="app:fa_use_titles_var" placeholder="每行粘贴一个待提取的篇目标题，或直接将含标题的 .docx / .txt 拖入此处..."></textarea>
        <div class="form-stack" style="margin-top:9px;">
          ${buildPathRow({ label: "最新中英底稿包", required: true, varName: "fa_master_dir_var", zone: "fa_master", buttons: [{ label: "选择目录", cmd: "fa_browse_master" }, { label: "刷新索引", cmd: "fa_refresh_master" }] })}
          ${buildPathRow({ label: "外文三语总库", required: true, varName: "fa_library_dir_var", zone: "fa_lib", buttons: [{ label: "选择目录", cmd: "fa_browse_lib" }, { label: "刷新索引", cmd: "fa_refresh_lib" }] })}
          ${buildPathRow({ label: "定稿输出目录", required: true, varName: "fa_output_dir_var", zone: "fa_out", buttons: [{ label: "选择目录", cmd: "fa_browse_out" }] })}
          ${buildPathRow({ label: "关联未入库包查重", checkVar: "fa_enable_dedup_var", varName: "fa_dedup_dir_var", zone: "fa_dedup", enableIf: "app:fa_enable_dedup_var", buttons: [{ label: "选择目录", cmd: "fa_browse_dedup" }] })}
        </div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 语种与全篇输出规范</div></div>
        <div style="display:grid;grid-template-columns:1.4fr 1fr;gap:12px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("app", "fa_lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">文件名日期：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="fa_date_var" placeholder="YYYYMMDD" />
          </div>
        </div>
        <div class="opts-row" style="margin-top:8px;">
          ${buildRadio("app", "fa_hl_base_var", "mark_colors", "英外标色（英黄/青 ｜ 外浅蓝底纹/浅灰）")}
          ${buildRadio("app", "fa_hl_base_var", "revisions_only", "仅输出对比修订")}
        </div>
        <div class="opts-grid" style="margin-top:6px;">
          ${buildCheck("app", "fa_keep_all_paras_var", "保留所有的段落（完整留底版）")}
          ${buildCheck("app", "fa_keep_changed_only_var", "只保留有改点的段落（给译者版）")}
          ${buildCheck("app", "fa_col1_underline_var", "中文列对应改点标记下划线")}
          ${buildCheck("app", "fa_balance_cols_var", "三语列宽自动拉齐")}
          ${buildCheck("app", "fa_split_up_rv_var", "分开输出改点 (UP) 与重译 (RV) 文档")}
          ${buildCheck("app", "fa_exclude_blue_var", "算字数时排除英文列蓝色字体")}
          ${buildCheck("app", "fa_enable_ai_var", "使用 AI 辅助分级与精准对齐目标语")}
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始全篇提取对比", primaryCmd: "fa_run", openCmd: "fa_open_out", progScope: "app", runFlag: "app", progVar: "fa_progress_var", stageVar: "fa_stage_var", pctVar: "fa_pct_timer_var" })}
      ${buildLogCard("fa")}
    `;
  }

  function renderDedupTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待查重改点稿列表</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('dd_add_files')">选择文件</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('dd_add_folder')">选择目录</button>
            <button type="button" class="btn btn-sm" onclick="sendTableAction('dd_remove_selected', 'dd')">移除选中</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('dd_clear_all')">清空列表</button>
          </div>
        </div>
        ${buildDropZone("dd_smart", "拖入待查重改点稿 (.docx 或文件夹) 与未入库改点包目录", "dd_add_files")}
        ${buildTable("dd", ["序号", "待查重文档名", "所在目录", "状态"], "dd_smart", "尚未载入待查重文档，请拖入文件或点击上方选择", "dd_files")}
        <div class="summary-bar" data-bind-text="app:dd_summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 未入库改点包与输出选项</div></div>
        <div class="form-stack">
          ${buildPathRow({ label: "未入库改点包目录", required: true, varName: "dd_pkg_dir_var", zone: "dd_pkg", buttons: [{ label: "选择目录", cmd: "dd_browse_pkg" }] })}
          ${buildPathRow({ label: "查重报告输出目录", required: true, varName: "dd_out_dir_var", zone: "dd_out", buttons: [{ label: "选择目录", cmd: "dd_browse_out" }] })}
        </div>
        <div class="opts-row" style="margin-top:8px;">
          <span class="form-label">8 位日期：</span>
          <input type="text" class="inp" style="width:140px;" data-var-scope="app" data-var-name="dd_date_var" />
          ${buildCheck("app", "dd_export_deduped_var", "同时导出剔除重复段落后的发译者定稿（自动重算字数并更新文件名）")}
          ${buildCheck("app", "dd_balance_cols_var", "三语列宽自动拉齐")}
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始中文四级查重并导出", primaryCmd: "dd_run", openCmd: "dd_open_out", progScope: "app", runFlag: "app", progVar: "dd_progress_var", stageVar: "dd_stage_var", pctVar: "dd_pct_timer_var" })}
      ${buildLogCard("dd")}
    `;
  }

  function renderIngestTab() {
    const sub = Number(S.subtabs.ingest || 0);
    const subBar = buildSegTabs("ingest", [
      "3A. 改点返稿入库（发稿 + 回稿）",
      "3B. 通读定稿入库（Google Sheets / Excel）"
    ]);
    const authCard = `<div class="card" style="padding:9px 14px;">
      <div style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;">
        <span style="font-size:12.3px;font-weight:600;color:var(--primary);" data-bind-text="ingest:oauth_status_var"></span>
        <div style="display:flex;align-items:center;gap:7px;">
          ${buildCheck("ingest", "enable_punct_regex_var", "入库后按语种正则检查标点")}
          <button type="button" class="btn btn-sm btn-secondary" onclick="openOAuthModal()">${ICONS.key}<span>Google 授权</span></button>
          <button type="button" class="btn btn-sm" onclick="sendAction('in_open_col_dialog')">${ICONS.sliders}<span>自定义列名</span></button>
          <button type="button" class="btn btn-sm" onclick="sendAction('in_open_punct_dialog')">标点正则库</button>
        </div>
      </div>
    </div>`;

    if (sub === 0) {
      return `
        ${authCard}
        ${subBar}
        <div class="card">
          <div class="card-hdr">
            <div class="card-title">1. 发稿、回稿与三语总库路径 <span class="card-sub">只读读取原总库，输出改前/改后/自检修订稿与发稿对比稿</span></div>
          </div>
          ${buildDropZone("in3a_smart", "支持直接将「发稿 / 回稿 / 三语总库目录 / 输出目录 / Excel 通读表」一键混拖入此处", "in3a_pick_sent_file")}
          <div class="form-stack">
            ${buildPathRow({ scope: "ingest", label: "发稿 (文件或目录)", required: true, varName: "sent_path_var", zone: "in3a_sent", buttons: [{ label: "选文件", cmd: "in3a_pick_sent_file" }, { label: "选目录", cmd: "in3a_pick_sent_dir" }] })}
            ${buildPathRow({ scope: "ingest", label: "回稿 (文件或目录)", required: true, varName: "ret_path_var", zone: "in3a_ret", buttons: [{ label: "选文件", cmd: "in3a_pick_ret_file" }, { label: "选目录", cmd: "in3a_pick_ret_dir" }] })}
            ${buildPathRow({ scope: "ingest", label: "三语总库目录 (只读)", required: true, varName: "lib_dir_var", zone: "in3a_lib", buttons: [{ label: "选择目录", cmd: "in3a_pick_lib_dir" }] })}
            ${buildPathRow({ scope: "ingest", label: "入库定稿输出目录", required: true, varName: "out_dir_var", zone: "in3a_out", buttons: [{ label: "选择目录", cmd: "in3a_pick_out_dir" }] })}
          </div>
          <div style="margin-top:9px;">
            <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:4px;">
              <span class="form-label">可选：叠加通读定稿表（粘贴 Google Sheets 链接，或拖入本地 .xlsx/.csv）</span>
              <button type="button" class="btn btn-sm" onclick="sendAction('in3a_add_xlsx')">+ 添加本地 Excel</button>
            </div>
            <textarea class="txt" rows="2" data-text-bind="in3a_proofread" data-drop-zone="in3a_pr" placeholder="选填：每行一个 Google 表格链接或本地 .xlsx 路径..."></textarea>
          </div>
          <div class="opts-row" style="margin-top:8px;padding-top:8px;border-top:1px solid var(--border);">
            <span class="form-label">总库冲突策略：</span>
            ${buildRadio("ingest", "conflict_policy_var", "keep_library", "保留总库改动（仅入库其余一致部分）")}
            ${buildRadio("ingest", "conflict_policy_var", "skip_paragraph", "跳过不一致段落（仅入库完全一致段落）")}
          </div>
          <div class="opts-row">
            <span class="form-label">修订稿汇总方式：</span>
            ${buildRadio("ingest", "rev_merge_mode_var", "single", "全部汇总为 1 份")}
            ${buildRadio("ingest", "rev_merge_mode_var", "batch", "分批次汇总，每批篇数：")}
            <input type="text" class="inp" style="width:58px;padding:3px 7px;" data-var-scope="ingest" data-var-name="rev_batch_size_var" />
            ${buildRadio("ingest", "rev_merge_mode_var", "per_article", "逐篇单独输出")}
          </div>
        </div>
        ${buildExecCard({
          primaryLabel: "一键验收并入库",
          primaryCmd: "in3a_run",
          secondary: [{ label: "仅执行验收检查", cmd: "in3a_check" }],
          openCmd: "in_open_out",
          progScope: "ingest",
          runFlag: "ingest",
          progVar: "progress_var",
          stageVar: "stage_var",
          pctVar: "pct_timer_var"
        })}
        ${buildLogCard("ingest")}
      `;
    }
    return `
      ${authCard}
      ${subBar}
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 通读定稿表格与三语总库 <span class="card-sub">支持受限/公开 Google Sheets 链接及本地 .xlsx/.csv</span></div>
          <button type="button" class="btn btn-sm" onclick="sendAction('in3b_add_sheet')">+ 添加本地表格</button>
        </div>
        ${buildDropZone("in3b_smart", "将本地通读 Excel/CSV 表格、三语总库目录与输出目录拖入此处自动识别", "in3b_add_sheet")}
        <div class="form-stack">
          ${buildPathRow({ scope: "ingest", label: "三语总库目录 (只读)", required: true, varName: "pr_lib_dir_var", zone: "in3b_lib", buttons: [{ label: "选择目录", cmd: "in3b_pick_lib_dir" }] })}
          ${buildPathRow({ scope: "ingest", label: "定稿输出目录", required: true, varName: "pr_out_dir_var", zone: "in3b_out", buttons: [{ label: "选择目录", cmd: "in3b_pick_out_dir" }] })}
        </div>
        <div style="margin-top:9px;">
          <div class="form-label" style="margin-bottom:4px;">通读定稿表（每行一个 Google Sheets 链接或本地 .xlsx / .csv 路径）：</div>
          <textarea class="txt" rows="4" data-text-bind="in3b_links" data-drop-zone="in3b_links" placeholder="粘贴 Google Sheets 链接或拖入本地通读表格..."></textarea>
        </div>
        <div class="opts-row" style="margin-top:8px;">
          ${buildCheck("ingest", "pr_enable_ai_var", "篇幅/字词大幅变动时调用 AI 核对中文语义一致性（复用系统设置密钥池）")}
        </div>
      </div>
      ${buildExecCard({
        primaryLabel: "开始通读定稿入库",
        primaryCmd: "in3b_run",
        openCmd: "in_open_out",
        progScope: "ingest",
        runFlag: "ingest",
        progVar: "progress_var",
        stageVar: "stage_var",
        pctVar: "pct_timer_var"
      })}
      ${buildLogCard("ingest")}
    `;
  }

  function renderWordCountTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待统计字数与规范命名文档列表</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('wc_add_files')">选择文件</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('wc_add_folder')">选择目录</button>
            <button type="button" class="btn btn-sm" onclick="sendTableAction('wc_remove_selected', 'wc')">移除选中</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('wc_clear_all')">清空列表</button>
          </div>
        </div>
        ${buildDropZone("wc_smart", "拖入三语或中英两列稿 (.docx 或文件夹)，按下方「统计内容」立即统计字数并预览新文件名", "wc_add_files")}
        ${buildTable("wc", ["原文件名", "语言代号", "UP 单词数", "RV 单词数", "总字数", "计算后目标文件名", "状态"], "wc_smart", "尚未载入文档，支持直接拖入多个 .docx 或文件夹", "wc_files")}
        <div class="summary-bar" data-bind-text="app:wc_summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 统计方式、命名规范与保存方式</div></div>
        <div class="opts-row">
          <span class="form-label">统计内容：</span>
          ${buildRadio("app", "wc_count_mode_var", "highlight", "只算有底色的英文（整列都没底色就全算）")}
          ${buildRadio("app", "wc_count_mode_var", "en_full", "全部英文（算单词数）")}
          ${buildRadio("app", "wc_count_mode_var", "cn_full", "全部中文（算字符数）")}
        </div>
        <div class="opts-row" style="margin-top:6px;">
          <span class="form-label">蓝色的字：</span>
          ${buildCheck("app", "wc_exclude_blue_var", "扣除蓝色的字（连同紧贴的引号、标点）")}
        </div>
        <div style="margin:6px 0 8px;padding-bottom:8px;border-bottom:1px solid var(--border);font-size:12px;opacity:.75;">
          底色规则：黄底算 UP；青底、蓝底、绿底算 RV。这里说的是文字背后的底色，不是字本身的颜色。
        </div>
        <div style="display:grid;grid-template-columns:1.3fr 0.9fr 1fr;gap:10px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("app", "wc_lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">8位日期：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="wc_date_var" />
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">in 关键词：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="wc_keyword_var" placeholder="零散命名可选" />
          </div>
        </div>
        <div class="opts-row" style="margin-top:8px;">
          <span class="form-label">命名模式：</span>
          ${buildRadio("app", "wc_naming_mode_var", "keep", "保留原文档名")}
          ${buildRadio("app", "wc_naming_mode_var", "full", "全篇改点：取首行第2列英文标题")}
          ${buildRadio("app", "wc_naming_mode_var", "scattered", "零散改点：God's words [in 关键词]")}
        </div>
        <div class="opts-grid" style="margin-top:6px;">
          ${buildCheck("app", "wc_keep_existing_lang_var", "原文件名已有语言代号（如 GR_）时优先保留")}
          ${buildCheck("app", "wc_keep_existing_date_var", "保留原文件名中的 8 位日期")}
          ${buildCheck("app", "wc_strip_draft_var", "自动去除“初筛_”前缀")}
          ${buildCheck("app", "wc_update_headers_var", "同步更新文档开头高亮说明行")}
        </div>
        <div class="opts-row" style="margin-top:8px;padding-top:8px;border-top:1px solid var(--border);">
          <span class="form-label">保存方式：</span>
          ${buildRadio("app", "wc_save_mode_var", "inplace", "直接就地更新原文档（推荐）")}
          ${buildRadio("app", "wc_save_mode_var", "copy", "另存副本到指定目录：")}
          <input type="text" class="inp" style="flex:1;min-width:180px;" data-var-scope="app" data-var-name="wc_copy_dir_var" data-drop-zone="wc_copy_dir" placeholder="选择副本保存目录..." />
          <button type="button" class="btn btn-sm" onclick="sendAction('wc_browse_copy_dir')">选择目录</button>
        </div>
      </div>

      ${buildExecCard({
        primaryLabel: "计算字数并更新文件名",
        primaryCmd: "wc_run",
        secondary: [{ label: "重新计算预览", cmd: "wc_refresh" }],
        openOnclick: "openWcOutputDir()",
        progScope: "app",
        runFlag: "app",
        progVar: "wc_progress_var",
        stageVar: "wc_pct_var",
        pctVar: ""
      })}
      ${buildLogCard("wc")}
    `;
  }

  window.openWcOutputDir = function () {
    const mode = getVar("app", "wc_save_mode_var", "inplace");
    const copyDir = getVar("app", "wc_copy_dir_var", "");
    if (mode === "copy" && copyDir) {
      window.sendAction("open_dir_direct", { path: copyDir });
    } else if ((S.tables.wc || []).length > 0) {
      window.sendAction("open_list_item_dir", { list_name: "wc_files", index: 0 });
    } else {
      window.sendAction("open_dir_direct", { path: copyDir });
    }
  };

  function renderFellowshipTab() {
    const sub = Number(S.subtabs.fel || 0);
    const subBar = buildSegTabs("fel", [
      "5A. 分part稿整理 / 多文件夹批量合并",
      "5B. 整篇按旧参考稿拆分为分part（批量拆part）"
    ]);
    if (sub === 0) {
      return `
        ${subBar}
        <div class="card">
          <div class="card-hdr">
            <div class="card-title">1. 待整理 / 合并的分part稿列表 <span class="card-sub">可按住任意行上下拖动调整合并顺序</span></div>
            <div style="display:flex;flex-wrap:wrap;gap:5px;">
              <button type="button" class="btn btn-sm" onclick="sendAction('fel_add_folder')">选择目录</button>
              <button type="button" class="btn btn-sm" onclick="sendAction('fel_add_files')">选择文件</button>
              <button type="button" class="btn btn-sm" onclick="sendTableAction('fel_move_up', 'fel')">上移</button>
              <button type="button" class="btn btn-sm" onclick="sendTableAction('fel_move_down', 'fel')">下移</button>
              <button type="button" class="btn btn-sm" onclick="sendAction('fel_auto_resort')">按Part排序</button>
              <button type="button" class="btn btn-sm" onclick="sendTableAction('fel_remove_selected', 'fel')">移除选中</button>
              <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('fel_clear_all')">清空列表</button>
            </div>
          </div>
          ${buildDropZone("fel_smart", "拖入分篇文件夹（支持多篇父目录自动分组）或含多 Part 表格的 .docx 稿件", "fel_add_folder")}
          ${buildTable("fel", ["排序", "原文档名", "分篇号", "表格行数", "预计输出文件名"], "fel_smart", "尚未载入分part文档", "fel_files", { reorderCmd: "fel_reorder" })}
          <div class="summary-bar" data-bind-text="app:fel_summary_var"></div>
        </div>

        <div class="card">
          <div class="card-hdr"><div class="card-title">2. 排版格式、引号规范与合并输出选项</div></div>
          <div class="form-stack">
            ${buildPathRow({ label: "定稿输出目录", required: true, varName: "fel_output_dir_var", zone: "fel_out", buttons: [{ label: "选择目录", cmd: "fel_browse_out" }] })}
          </div>
          <div style="display:grid;grid-template-columns:1.3fr auto 0.9fr 0.8fr;gap:10px;align-items:center;margin-top:8px;">
            <div style="display:flex;align-items:center;gap:6px;">
              <span class="form-label" style="white-space:nowrap;">目标语种：</span>
              ${buildSelect("app", "fel_lang_var", "lang_combos", "flex:1;")}
            </div>
            ${buildCheck("app", "fel_lock_lang_var", "固定语种")}
            <div style="display:flex;align-items:center;gap:6px;">
              <span class="form-label" style="white-space:nowrap;">三语前缀：</span>
              <input type="text" class="inp" data-var-scope="app" data-var-name="fel_tri_prefix_var" placeholder="如 中英西" />
            </div>
            <div style="display:flex;align-items:center;gap:6px;">
              <span class="form-label" style="white-space:nowrap;">日期：</span>
              <input type="text" class="inp" data-var-scope="app" data-var-name="fel_date_var" />
            </div>
          </div>
          <div style="display:flex;align-items:center;gap:8px;margin-top:8px;">
            <span class="form-label" style="white-space:nowrap;">引号规范：</span>
            ${buildSelect("app", "fel_quote_label_var", "fel_quotes", "max-width:360px;")}
          </div>
          <div class="opts-row" style="margin-top:8px;">
            <span class="form-label">输出模式：</span>
            ${buildRadio("app", "fel_output_mode_var", "single_only", "仅输出各单篇（单文档含多part自动合并）")}
            ${buildRadio("app", "fel_output_mode_var", "merged_only", "仅输出汇总合并总文档")}
            ${buildRadio("app", "fel_output_mode_var", "both", "各单篇 + 汇总合并总文档同时输出")}
          </div>
          <div class="opts-grid" style="margin-top:6px;">
            ${buildCheck("app", "fel_export_monolingual_var", "同时输出外文单语稿（仅保留第 3 列纯文本排版）")}
            ${buildCheck("app", "fel_sync_red_var", "同步标记红色字体到第 3 列")}
            ${buildCheck("app", "fel_delete_comments_var", "强制删除全部批注（默认保留不一致批注供审查）")}
            ${buildCheck("app", "fel_enable_ai_var", "使用 AI 自动同步第 3 列段内局部引文蓝字/加粗")}
          </div>
        </div>

        ${buildExecCard({ primaryLabel: "开始分part稿整理 / 合并", primaryCmd: "fel_run", openCmd: "fel_open_out", progScope: "app", runFlag: "app", progVar: "fel_progress_var", stageVar: "fel_stage_var", pctVar: "fel_pct_timer_var" })}
        ${buildLogCard("fel")}
      `;
    }
    return `
      ${subBar}
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待拆分的整篇文档列表</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('fel_sp_add_files')">选择文件</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('fel_sp_add_folder')">选择目录</button>
            <button type="button" class="btn btn-sm" onclick="sendTableAction('fel_sp_remove_selected', 'fel_split')">移除选中</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('fel_sp_clear_all')">清空列表</button>
          </div>
        </div>
        ${buildDropZone("fel_sp_smart", "拖入待拆分的整篇三语文档 (.docx/文件夹) 与旧版分part参考目录", "fel_sp_add_files")}
        ${buildTable("fel_split", ["序号", "待拆分整篇文档名", "所在目录"], "fel_sp_smart", "尚未载入待拆分整篇文档", "fel_split_whole_files")}
        <div class="summary-bar" data-bind-text="app:fel_split_summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 旧分part参考目录与输出目录</div></div>
        <div class="form-stack">
          ${buildPathRow({ label: "旧分part参考目录", required: true, varName: "fel_split_ref_dir_var", zone: "fel_sp_ref", buttons: [{ label: "选择目录", cmd: "fel_sp_browse_ref" }] })}
          ${buildPathRow({ label: "拆分结果输出目录", required: true, varName: "fel_split_out_dir_var", zone: "fel_sp_out", buttons: [{ label: "选择目录", cmd: "fel_sp_browse_out" }] })}
        </div>
        <div class="opts-row" style="margin-top:8px;">
          <span class="form-label">输出文件名日期：</span>
          <input type="text" class="inp" style="width:150px;" data-var-scope="app" data-var-name="fel_split_date_var" />
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始按参考稿批量拆分为分part", primaryCmd: "fel_sp_run", openCmd: "fel_sp_open_out", progScope: "app", runFlag: "app", progVar: "fel_progress_var", stageVar: "fel_stage_var", pctVar: "fel_pct_timer_var" })}
      ${buildLogCard("fel")}
    `;
  }

  function renderQuoteCheckTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待排查讲道稿来源 <span class="card-sub">支持输入篇目名单自动去搜索目录查找，或直接选入讲道稿 .docx</span></div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('sm_import_titles')">导入篇目名单</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('sm_add_files')">直接选讲道稿</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('sm_add_folder')">选讲道稿目录</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('sm_clear_all')">清空全部</button>
          </div>
        </div>
        ${buildDropZone("sm_smart", "直接拖入中英讲道稿 .docx、讲道稿文件夹或中英神话总库目录即可自动载入", "sm_add_files")}
        <textarea class="txt" rows="4" data-text-bind="sm_titles" data-drop-zone="sm_titles" placeholder="每行输入一个待排查讲道稿篇名（若已直接选入讲道稿 .docx 文件可留空）..."></textarea>
        <div class="summary-bar" data-bind-text="app:sm_summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr">
          <div class="card-title">2. 讲道稿搜索目录、中英神话总库与合并去重方式</div>
        </div>
        <div class="form-stack">
          ${buildPathRow({ label: "讲道稿所在目录", optional: true, varName: "sm_search_dir_var", zone: "sm_search", placeholder: "按篇名自动搜索时填写的讲道稿文件夹...", buttons: [{ label: "选择目录", cmd: "sm_browse_search" }] })}
          ${buildPathRow({ label: "中英神话总库目录", required: true, varName: "sm_lib_dir_var", zone: "sm_lib", buttons: [{ label: "选择目录", cmd: "sm_browse_lib" }, { label: "刷新索引", cmd: "sm_refresh_lib" }] })}
          ${buildPathRow({ label: "排查结果输出目录", required: true, varName: "sm_output_dir_var", zone: "sm_out", buttons: [{ label: "选择目录", cmd: "sm_browse_out" }] })}
        </div>
        <div class="opts-row" style="margin-top:8px;">
          <span class="form-label">输出方式：</span>
          ${buildRadio("app", "sm_output_mode_var", "merged", "汇总为一个总文档（推荐，直接衔接下一步合并出对比稿）")}
          ${buildRadio("app", "sm_output_mode_var", "per_doc", "按讲道稿分别单独输出")}
          ${buildRadio("app", "sm_output_mode_var", "both", "同时输出汇总与单篇文档")}
          <span style="margin-left:auto;display:inline-flex;align-items:center;gap:6px;">
            <span class="form-label">日期：</span>
            <input type="text" class="inp" style="width:120px;" data-var-scope="app" data-var-name="sm_date_var" />
          </span>
        </div>
        <div class="opts-row">
          ${buildCheck("app", "sm_enable_ai_var", "使用 AI 精准核对中英段落与标色边界（推荐，两步共用密钥池）")}
        </div>
      </div>

      <div class="card">
        <div class="card-hdr">
          <div class="card-title">3. 接续零散改点：生成三语对比定稿 <span class="card-sub">自动使用上方去重合并后的「讲道稿神话摘取*.docx」，直接输出可交付的对比文档</span></div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('sm_send_to_sc1')">载入到零散改点页</button>
            <button type="button" class="btn btn-sm btn-primary" onclick="sendAction('sm_run_chain_sc1')">接续生成三语对比定稿</button>
          </div>
        </div>
        <div class="opts-row" style="margin-bottom:8px;">
          ${buildCheck("app", "sm_chain_sc1_var", "排查神话完成后自动接续零散改点（勾选后点一次主按钮直接产出三语对比定稿）")}
        </div>
        <div class="summary-bar" style="margin-bottom:8px;" data-bind-text="app:sm_chain_status_var"></div>
        <div class="form-stack">
          ${buildPathRow({ label: "外文三语总库", required: true, varName: "sm_sc1_lib_dir_var", zone: "sm_sc1_lib", historyField: "library_dir", placeholder: "选择或拖入目标语种三语总库目录（供接续生成三语对比定稿）...", buttons: [{ label: "选择目录", cmd: "sm_sc1_browse_lib" }, { label: "刷新索引", cmd: "sm_sc1_refresh_lib" }] })}
          ${buildPathRow({ label: "对比定稿输出目录", optional: true, varName: "sm_sc1_output_dir_var", zone: "sm_sc1_out", placeholder: "留空默认输出至「排查结果输出目录/三语对比定稿」...", buttons: [{ label: "选择目录", cmd: "sm_sc1_browse_out" }, { label: "打开目录", cmd: "sm_sc1_open_out" }] })}
          ${buildPathRow({ label: "关联未入库包查重", checkVar: "sm_sc1_enable_dedup_var", varName: "sm_sc1_dedup_dir_var", zone: "sm_sc1_dedup", historyField: "dedup_dir", enableIf: "app:sm_sc1_enable_dedup_var", placeholder: "勾选后选入未入库改点包文件夹自动剔重...", buttons: [{ label: "选择目录", cmd: "sm_sc1_browse_dedup" }] })}
        </div>
        <div style="display:grid;grid-template-columns:1.2fr 1fr;gap:10px;align-items:center;margin-top:8px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("app", "sm_sc1_lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">in 关键词：</span>
            <input type="text" class="inp" data-var-scope="app" data-var-name="sm_sc1_keyword_var" placeholder="选填，如 fellowship" />
          </div>
        </div>
        <div class="opts-row" style="margin-top:8px;padding-top:8px;border-top:1px solid var(--border);">
          <span class="form-label">标色模式：</span>
          ${buildRadio("app", "sm_sc1_hl_base_var", "mark_colors", "英外标色（英黄/青 ｜ 外浅蓝底纹/浅灰）")}
          ${buildRadio("app", "sm_sc1_hl_base_var", "revisions_only", "仅输出对比修订")}
        </div>
        <div class="opts-grid" style="margin-top:6px;">
          ${buildCheck("app", "sm_sc1_col1_underline_var", "中文列对应改点标记下划线")}
          ${buildCheck("app", "sm_sc1_balance_cols_var", "三语列宽自动拉齐")}
          ${buildCheck("app", "sm_sc1_dual_outputs_var", "同时输出完整留底版与无改点版")}
          ${buildCheck("app", "sm_sc1_split_up_rv_var", "分开输出改点 (UP) 与重译 (RV) 文档")}
          ${buildCheck("app", "sm_sc1_export_raw_var", "导出对比前的「提取三语原稿」供核对")}
          ${buildCheck("app", "sm_sc1_exclude_blue_var", "算字数时排除英文列蓝色字体")}
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始排查讲道稿神话", primaryCmd: "sm_run", openCmd: "sm_open_out", progScope: "app", runFlag: "app", progVar: "sm_progress_var", stageVar: "sm_stage_var", pctVar: "sm_pct_timer_var" })}
      ${buildLogCard("quote_check")}
    `;
  }

  function renderTypesetTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 改前 / 改后文件夹配对 <span class="card-sub">支持同时拖入改前+改后文件夹，或直接拖入包含两者的上级总目录</span></div>
        </div>
        ${buildDropZone("ts_smart", "拖入「改前文件夹 + 改后文件夹」或上级总目录自动智能配对", "ts_browse_smart")}
        <div class="form-stack">
          ${buildPathRow({ label: "改前文件夹", required: true, varName: "ts_before_dir_var", zone: "ts_before", buttons: [{ label: "选择目录", cmd: "ts_browse_before" }, { label: "互换目录", cmd: "ts_swap_dirs" }] })}
          ${buildPathRow({ label: "改后文件夹", required: true, varName: "ts_after_dir_var", zone: "ts_after", buttons: [{ label: "选择目录", cmd: "ts_browse_after" }, { label: "刷新配对", cmd: "ts_refresh_pair" }] })}
          ${buildPathRow({ label: "登记表输出目录", required: true, varName: "ts_output_dir_var", zone: "ts_out", buttons: [{ label: "选择目录", cmd: "ts_browse_out" }] })}
        </div>
        <div class="summary-bar" data-bind-text="app:ts_summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 登记合并方案与日期</div></div>
        <div style="display:flex;flex-direction:column;gap:8px;">
          ${buildRadio("app", "ts_scheme_var", "scheme1", "方案一：按文档分项顺序登记（仅合并同一文档内五号字体短摘自，跨文档不合并）+ 输出黄底对比稿")}
          ${buildRadio("app", "ts_scheme_var", "scheme2", "方案二：按文档分项登记，同一文档内重复改点全部合并（长句排前，跨文档不合并）+ 输出黄底对比稿")}
          <div style="display:flex;align-items:center;gap:8px;margin-top:2px;">
            <span class="form-label">文件名日期：</span>
            <input type="text" class="inp" style="width:140px;" data-var-scope="app" data-var-name="ts_date_var" />
          </div>
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始提取登记改点并自检", primaryCmd: "ts_run", openCmd: "ts_open_out", progScope: "app", runFlag: "app", progVar: "ts_progress_var", stageVar: "ts_stage_var", pctVar: "ts_pct_timer_var" })}
      ${buildLogCard("typeset")}
    `;
  }

  function renderBookUpdateTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待更新单语书籍、最新三语总库与旧版神话底表</div>
        </div>
        ${buildDropZone("bu_smart", "拖入包含书籍、最新三语总库与旧版神话段落检查底表的上级文件夹一键自动识别", "bu_browse_smart")}
        <div class="form-stack">
          ${buildPathRow({ scope: "book_update", label: "待更新单语书", required: true, varName: "book_input_var", zone: "bu_book", placeholder: "选择单篇/多篇 .docx 或书籍文件夹...", buttons: [{ label: "选多篇文件", cmd: "bu_browse_book_files" }, { label: "选目录", cmd: "bu_browse_book_dir" }] })}
          ${buildPathRow({ scope: "book_update", label: "最新三语总库目录", required: true, varName: "corpus_dir_var", zone: "bu_corpus", buttons: [{ label: "选择目录", cmd: "bu_browse_corpus" }] })}
          ${buildPathRow({ scope: "book_update", label: "旧版神话检查底表", required: true, varName: "baseline_file_var", zone: "bu_baseline", placeholder: "选入《神话段落检查底表》.csv/.xlsx 或旧版 Word 库目录...", buttons: [{ label: "选底表", cmd: "bu_browse_baseline_file" }, { label: "选旧库", cmd: "bu_browse_baseline_dir" }] })}
          ${buildPathRow({ scope: "book_update", label: "附加改点登记表", optional: true, varName: "optional_edits_file_var", zone: "bu_opt_edits", placeholder: "选填：额外人工登记改点表 (.xlsx/.csv)...", buttons: [{ label: "选择文件", cmd: "bu_browse_opt_edits" }, { label: "清空", cmd: "bu_clear_opt_edits" }] })}
          ${buildPathRow({ scope: "book_update", label: "更新定稿输出目录", required: true, varName: "output_dir_var", zone: "bu_out", buttons: [{ label: "选择目录", cmd: "bu_browse_out" }] })}
        </div>
        <div class="summary-bar" data-bind-text="book_update:summary_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 语种分组与闭环自检选项</div></div>
        <div style="display:grid;grid-template-columns:1.2fr 1fr 0.8fr;gap:10px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("book_update", "lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">底表列组：</span>
            ${buildSelect("book_update", "baseline_group_var", "bu_groups", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">日期：</span>
            <input type="text" class="inp" data-var-scope="book_update" data-var-name="date_var" />
          </div>
        </div>
        <div style="display:flex;flex-direction:column;gap:6px;margin-top:9px;">
          ${buildCheck("book_update", "export_highlight_var", "同步导出「黄底高亮审阅稿」（方便人工定位改点，不影响纯净最终稿）")}
          ${buildCheck("book_update", "export_baseline_snap_var", "导出最新《神话段落检查底表 (.xlsx/.csv)》留底供下次更新使用")}
          ${buildCheck("book_update", "enable_ai_conflict_var", "启用 AI 智能对齐复杂断句边界（自动处理 1句拆2句 / 多句合并防错位，推荐开启）")}
        </div>
      </div>

      ${buildExecCard({ primaryLabel: "开始同步更新书籍并闭环自检", primaryCmd: "bu_run", openCmd: "bu_open_out", progScope: "book_update", runFlag: "book_update", progVar: "progress_var", stageVar: "stage_var", pctVar: "pct_timer_var" })}
      ${buildLogCard("book_update")}
    `;
  }

  function renderHymnRevTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待排查诗歌题目与总库路径</div>
          <div style="display:flex;align-items:center;gap:8px;">
            <span class="card-sub" data-bind-text="hymn_rev:titles_count_var"></span>
            <button type="button" class="btn btn-sm" onclick="sendAction('hr_import_titles')">导入题目文件</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('hr_clear_titles')">清空题目</button>
          </div>
        </div>
        ${buildDropZone("hr_smart", "支持直接混拖诗歌题目、SG汇总稿、最新中英神话底稿与目标语种诗歌总库", "hr_import_titles")}
        <textarea class="txt" rows="3" data-text-bind="hr_titles" data-drop-zone="hr_titles" placeholder="每行粘贴一首待排查的诗歌编号或标题（若下方已选入标浅蓝底中英稿可留空）..."></textarea>
        <div class="form-stack" style="margin-top:9px;">
          ${buildPathRow({ scope: "hymn_rev", label: "已标浅蓝底中英稿", optional: true, varName: "preshaded_path_var", zone: "hr_preshaded", placeholder: "可选：若已有现成标浅蓝底中英诗歌稿可直接选入...", buttons: [{ label: "选择文件", cmd: "hr_pick_preshaded" }, { label: "清空", cmd: "hr_clear_preshaded" }] })}
          ${buildPathRow({ scope: "hymn_rev", label: "SG 诗歌中英汇总稿", required: true, varName: "comp_path_var", zone: "hr_comp", buttons: [{ label: "选择文件", cmd: "hr_pick_comp" }, { label: "清空", cmd: "hr_clear_comp" }] })}
          ${buildPathRow({ scope: "hymn_rev", label: "最新中英神话底稿", required: true, varName: "master_path_var", zone: "hr_master", buttons: [{ label: "选文件", cmd: "hr_pick_master_file" }, { label: "选目录", cmd: "hr_pick_master_dir" }] })}
          ${buildPathRow({ scope: "hymn_rev", label: "目标语种三语诗歌库", required: true, varName: "lib_dir_var", zone: "hr_lib", buttons: [{ label: "选择目录", cmd: "hr_pick_lib_dir" }] })}
          ${buildPathRow({ scope: "hymn_rev", label: "诗歌改点输出目录", required: true, varName: "out_dir_var", zone: "hr_out", buttons: [{ label: "选择目录", cmd: "hr_pick_out_dir" }] })}
        </div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 运行模式与输出规范</div></div>
        <div class="opts-row" style="margin-bottom:8px;">
          ${buildRadio("hymn_rev", "run_mode_var", "full", "一键生成三语诗歌改点稿（提取最新中英标蓝底 → 对比三语总库定稿）")}
          ${buildRadio("hymn_rev", "run_mode_var", "bilingual_only", "仅导出两列最新中英标浅蓝底稿 (#DDEBF7)")}
        </div>
        <div style="display:grid;grid-template-columns:1.2fr 1.1fr 0.7fr;gap:10px;">
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">目标语种：</span>
            ${buildSelect("hymn_rev", "lang_var", "lang_combos", "flex:1;")}
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">文档名：</span>
            <input type="text" class="inp" data-var-scope="hymn_rev" data-var-name="doc_name_var" />
          </div>
          <div style="display:flex;align-items:center;gap:6px;">
            <span class="form-label" style="white-space:nowrap;">日期：</span>
            <input type="text" class="inp" data-var-scope="hymn_rev" data-var-name="date_var" />
          </div>
        </div>
        <div class="opts-grid" style="margin-top:8px;">
          ${buildCheck("hymn_rev", "enable_ai_var", "使用 AI 评估黄/青分级与外文对齐")}
          ${buildCheck("hymn_rev", "dual_outputs_var", "同步导出完整留底版与无改点版")}
          ${buildCheck("hymn_rev", "balance_cols_var", "三语列宽自动平衡")}
          ${buildCheck("hymn_rev", "write_report_var", "导出异常/重名/变体核查报告")}
        </div>
      </div>

      ${buildExecCard({
        primaryLabel: "开始排查诗歌并生成改点稿",
        primaryCmd: "hr_run",
        secondary: [{ label: "仅导出中英标浅蓝底稿", cmd: "hr_run_bilingual" }],
        openCmd: "hr_open_out",
        progScope: "hymn_rev",
        runFlag: "hymn_rev",
        progVar: "progress_var",
        stageVar: "stage_var",
        pctVar: "pct_timer_var"
      })}
      ${buildLogCard("hymn_rev")}
    `;
  }

  function renderHymnIngestTab() {
    return `
      <div class="card" style="padding:9px 14px;">
        <div style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;">
          <span style="font-size:12.3px;font-weight:600;color:var(--primary);" data-bind-text="hymn_ingest:oauth_status_var"></span>
          <div style="display:flex;gap:7px;">
            <button type="button" class="btn btn-sm btn-secondary" onclick="openOAuthModal()">${ICONS.key}<span>Google 授权</span></button>
            <button type="button" class="btn btn-sm" onclick="sendAction('hi_open_col_dialog')">${ICONS.sliders}<span>自定义列名</span></button>
          </div>
        </div>
      </div>

      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 三语诗歌总库与改底稿表格来源</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('hi_add_summary')">+ 选汇总表 (.xlsx/.csv)</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('hi_add_folder')">+ 本地 .xlsx 目录</button>
            <button type="button" class="btn btn-sm btn-secondary" onclick="sendAction('hi_preview')">解析预览</button>
            <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('hi_clear_sources')">清空来源</button>
          </div>
        </div>
        ${buildDropZone("hi_smart", "支持直接拖入改底稿汇总表 (.xlsx/.csv)、本地分表文件夹与三语诗歌总库目录（只读不改原库）", "hi_add_summary")}
        <div class="form-stack">
          ${buildPathRow({ scope: "hymn_ingest", label: "三语诗歌总库 (只读)", required: true, varName: "lib_dir_var", zone: "hi_lib", buttons: [{ label: "选择目录", cmd: "hi_pick_lib_dir" }] })}
          ${buildPathRow({ scope: "hymn_ingest", label: "入库定稿输出目录", required: true, varName: "out_dir_var", zone: "hi_out", buttons: [{ label: "选择目录", cmd: "hi_pick_out_dir" }] })}
        </div>
        <div style="display:flex;align-items:center;gap:8px;margin-top:8px;margin-bottom:8px;">
          <span class="form-label" style="white-space:nowrap;">目标语种：</span>
          ${buildSelect("hymn_ingest", "lang_var", "lang_combos", "max-width:340px;")}
        </div>
        <textarea class="txt" rows="3" data-text-bind="hi_sources" data-drop-zone="hi_sources" placeholder="粘贴 Google Sheets 汇总表/单表链接，或拖入本地 .xlsx 文件与文件夹..."></textarea>
        <div style="margin-top:9px;">
          ${buildTable("hi_preview", ["#", "诗歌题目 (B)", "《话》涉及篇目 (K)", "备注行 (L)", "改底稿表格链接 / 路径 (D)"], "hi_sources", "点击右上角「解析预览」可提前核验汇总表与各分表条目")}
        </div>
      </div>

      ${buildExecCard({
        primaryLabel: "开始执行诗歌改底稿入库",
        primaryCmd: "hi_run",
        extraRight: [{ label: "打开异常报告", cmd: "hi_open_report" }],
        openCmd: "hi_open_out",
        progScope: "hymn_ingest",
        runFlag: "hymn_ingest",
        progVar: "progress_var",
        stageVar: "stage_var",
        pctVar: "pct_timer_var"
      })}
      ${buildLogCard("hymn_ingest")}
    `;
  }

  function renderMovieSuiteTab() {
    const sub = Number(S.subtabs.movie || 0);
    const authCard = `<div class="card" style="padding:9px 14px;">
      <div style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;">
        <span style="font-size:12.3px;font-weight:600;color:var(--primary);" data-bind-text="movie:oauth_status_var"></span>
        <button type="button" class="btn btn-sm btn-secondary" onclick="openOAuthModal()">${ICONS.key}<span>Google 授权</span></button>
      </div>
    </div>`;
    const subBar = buildSegTabs("movie", [
      "6A 电影剧本排查神话",
      "6B 电影剧本圣经匹配",
      "9A 排查改编稿神话",
      "9B 音频稿改点对比"
    ]);

    let bodyCard = "";
    let ctaLabel = "开始电影剧本排查神话";
    let ctaCmd = "m6a_run";

    if (sub === 0) {
      bodyCard = `<div class="card">
        <div class="card-hdr"><div class="card-title">6A. 电影剧本排查神话（生成 #DDEBF7 浅蓝底标色稿）</div></div>
        ${buildDropZone("m6a_smart", "支持粘贴 Google 表格/文档链接，或拖入繁体/简体电影剧本 (.xlsx/.docx)、神话总库与输出目录", "m6a_pick_script")}
        <div class="form-stack">
          ${buildPathRow({ scope: "movie", label: "电影剧本 / 选段", required: true, varName: "m6a_script_var", zone: "m6a_script", placeholder: "本地 .xlsx/.docx 路径或 Google 表格/文档链接...", buttons: [{ label: "选择文件", cmd: "m6a_pick_script" }] })}
          ${buildPathRow({ scope: "movie", label: "最新中英/三语总库", required: true, varName: "m6a_lib_var", zone: "m6a_lib", buttons: [{ label: "选文件", cmd: "m6a_pick_lib_file" }, { label: "选目录", cmd: "m6a_pick_lib_dir" }] })}
          ${buildPathRow({ scope: "movie", label: "排查输出目录", required: true, varName: "m6a_out_var", zone: "m6a_out", buttons: [{ label: "选择目录", cmd: "m6a_pick_out_dir" }] })}
          ${buildPathRow({ scope: "movie", label: "零散改点三语总库", checkVar: "m6a_run_rev_var", varName: "m6a_rev_lib_var", zone: "m6a_rev_lib", enableIf: "movie:m6a_run_rev_var", placeholder: "勾选联动整理时可选填（上方已选三语库可留空）...", buttons: [{ label: "选择目录", cmd: "m6a_pick_rev_lib_dir" }] })}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          <span class="form-label">输入模式：</span>
          ${buildRadio("movie", "m6a_mode_var", "auto", "自动识别")}
          ${buildRadio("movie", "m6a_mode_var", "docx", "Mode A (中文选段 .docx)")}
          ${buildRadio("movie", "m6a_mode_var", "xlsx", "Mode B (电影分行 .xlsx)")}
          <span style="margin-left:auto;display:inline-flex;align-items:center;gap:6px;">
            <span class="form-label">目标语种：</span>
            ${buildSelect("movie", "m6a_lang_var", "lang_combos", "width:230px;")}
          </span>
        </div>
        <div class="opts-grid" style="margin-top:6px;">
          ${buildCheck("movie", "m6a_enable_ai_var", "使用 AI 精准对齐中英/外文标色（局部选段必须有效 Key）")}
          ${buildCheck("movie", "m6a_export_tri_var", "若总库为三语，同步导出带外文参考稿")}
        </div>
      </div>`;
    } else if (sub === 1) {
      ctaLabel = "提取圣经经文并匹配《圣经库》";
      ctaCmd = "m6b_run";
      bodyCard = `<div class="card">
        <div class="card-hdr"><div class="card-title">6B. 电影剧本圣经经文提取与《圣经库》精确匹配</div></div>
        ${buildDropZone("m6b_smart", "拖入电影剧本 (.xlsx/.docx)、《圣经库》文件与输出目录（同样支持 Google 链接）", "m6b_pick_script")}
        <div class="form-stack">
          ${buildPathRow({ scope: "movie", label: "电影剧本", required: true, varName: "m6b_script_var", zone: "m6b_script", placeholder: "本地 .xlsx/.docx 或 Google 链接...", buttons: [{ label: "选择文件", cmd: "m6b_pick_script" }] })}
          ${buildPathRow({ scope: "movie", label: "《圣经库》文件", required: true, varName: "m6b_quote_lib_var", zone: "m6b_lib", buttons: [{ label: "选择文件", cmd: "m6b_pick_lib" }] })}
          ${buildPathRow({ scope: "movie", label: "匹配结果输出目录", required: true, varName: "m6b_out_var", zone: "m6b_out", buttons: [{ label: "选择目录", cmd: "m6b_pick_out_dir" }] })}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          ${buildCheck("movie", "m6b_sent_extract_var", "遇到「库比中文多」且句数可一对一对齐时，自动句级精确截取（并保留完整圣经库参考）")}
        </div>
      </div>`;
    } else if (sub === 2) {
      ctaLabel = "开始排查改编稿神话并导出登记表";
      ctaCmd = "m9a_run";
      bodyCard = `<div class="card">
        <div class="card-hdr"><div class="card-title">9A. 排查改编稿神话（导出《改编稿神话改动登记表》）</div></div>
        ${buildDropZone("m9a_smart", "拖入改编稿剧本 (.xlsx/.docx 或 Google 链接)、最新三语神话总库目录与输出目录", "m9a_pick_script")}
        <div class="form-stack">
          ${buildPathRow({ scope: "movie", label: "改编稿剧本", required: true, varName: "m9a_script_var", zone: "m9a_script", placeholder: "本地 .xlsx/.docx 或 Google 链接...", buttons: [{ label: "选择文件", cmd: "m9a_pick_script" }] })}
          ${buildPathRow({ scope: "movie", label: "最新三语总库目录", required: true, varName: "m9a_lib_var", zone: "m9a_lib", buttons: [{ label: "选择目录", cmd: "m9a_pick_lib_dir" }] })}
          ${buildPathRow({ scope: "movie", label: "登记表输出目录", required: true, varName: "m9a_out_var", zone: "m9a_out", buttons: [{ label: "选择目录", cmd: "m9a_pick_out_dir" }] })}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          <span class="form-label">Excel 剧本列号：</span>
          <span>中文列</span><input type="text" class="inp" style="width:54px;" data-var-scope="movie" data-var-name="m9a_cn_col_var" />
          <span>英文列</span><input type="text" class="inp" style="width:54px;" data-var-scope="movie" data-var-name="m9a_en_col_var" />
          <span>目标语列</span><input type="text" class="inp" style="width:54px;" data-var-scope="movie" data-var-name="m9a_tgt_col_var" />
          <button type="button" class="btn btn-sm" onclick="sendAction('m9a_reset_cols')">恢复默认 (E / F / J)</button>
        </div>
      </div>`;
    } else {
      ctaLabel = "开始对比并导出音频稿实质性改点表";
      ctaCmd = "m9b_run";
      bodyCard = `<div class="card">
        <div class="card-hdr"><div class="card-title">9B. 音频稿实质性改点对比</div></div>
        ${buildDropZone("m9b_smart", "拖入音频稿剧本 (.xlsx/.docx 或 Google 链接)、最新总库目录、外文三语稿总库与输出目录", "m9b_pick_script")}
        <div class="form-stack">
          ${buildPathRow({ scope: "movie", label: "音频稿剧本", required: true, varName: "m9b_script_var", zone: "m9b_script", placeholder: "本地 .xlsx/.docx 或 Google 链接...", buttons: [{ label: "选择文件", cmd: "m9b_pick_script" }] })}
          ${buildPathRow({ scope: "movie", label: "最新总库目录", required: true, varName: "m9b_lib_var", zone: "m9b_lib", buttons: [{ label: "选择目录", cmd: "m9b_pick_lib_dir" }] })}
          ${buildPathRow({ scope: "movie", label: "外文三语稿总库", optional: true, varName: "m9b_trilingual_lib_var", zone: "m9b_trilingual_lib", placeholder: "可选：选入或拖入外文三语稿总库目录（填充对比表总库最新外文列并导出对应三语稿段落）...", buttons: [{ label: "选择目录", cmd: "m9b_pick_trilingual_lib_dir" }] })}
          ${buildPathRow({ scope: "movie", label: "对比表输出目录", required: true, varName: "m9b_out_var", zone: "m9b_out", buttons: [{ label: "选择目录", cmd: "m9b_pick_out_dir" }] })}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          ${buildCheck("movie", "m9b_ignore_punct_var", "过滤纯标点 / 引号 / 空格 / 大小写差异（仅保留实质性英文改点供审核）")}
        </div>
        <div class="opts-row">
          ${buildCheck("movie", "m9b_export_para_docs_var", "同步导出 2 份用到段落 Word（中英底稿段落标色版 / 对应三语稿段落标色版）")}
        </div>
      </div>`;
    }

    return `
      ${authCard}
      ${subBar}
      ${bodyCard}
      ${buildExecCard({ primaryLabel: ctaLabel, primaryCmd: ctaCmd, openCmd: "mv_open_out", progScope: "movie", runFlag: "movie", progVar: "progress_var", stageVar: "stage_var", pctVar: "pct_timer_var" })}
      ${buildLogCard("movie_suite")}
    `;
  }

  function renderQualitySuiteTab() {
    const sub = Number(S.subtabs.quality || 0);
    const subBar = buildSegTabs("quality", [
      "术语 / 俗语 / 圣经一致性巡检",
      "复杂语种 Word 防卡顿优化",
      "多语种标点与正则检查"
    ]);
    let bodyCard = "";
    let ctaLabel = "开始一致性巡检";
    let ctaCmd = "qa_run";

    if (sub === 0) {
      bodyCard = `<div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 待巡检文档与术语/俗语/圣经库</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('qa_add_files')">选择文件(多选)</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('qa_add_dir')">选择目录</button>
          </div>
        </div>
        ${buildDropZone("qa_smart", "拖入待巡检三语/双语 .docx 文档或文件夹（支持一并拖入俗语库与圣经库）", "qa_add_files")}
        <textarea class="txt" rows="3" data-text-bind="qa_inputs" data-drop-zone="qa_inputs" placeholder="待巡检文档或文件夹路径（每行一个）..."></textarea>
        <div class="form-stack" style="margin-top:9px;">
          ${buildPathRow({ scope: "quality", label: "俗语库文件", optional: true, varName: "qa_idiom_db_var", zone: "qa_idiom", buttons: [{ label: "选择文件", cmd: "qa_pick_idiom" }] })}
          ${buildPathRow({ scope: "quality", label: "《圣经库》文件", optional: true, varName: "qa_quote_db_var", zone: "qa_quote", buttons: [{ label: "选择文件", cmd: "qa_pick_quote" }] })}
          ${buildPathRow({ scope: "quality", label: "巡检报告输出目录", required: true, varName: "qa_out_dir_var", zone: "qa_out", buttons: [{ label: "选择目录", cmd: "qa_pick_out" }] })}
        </div>
        <div style="margin-top:9px;">
          <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:4px;">
            <span class="form-label">可选：自定义重点监控术语词表（每行一个中文或英文术语）</span>
            <button type="button" class="btn btn-sm" onclick="sendAction('qa_import_custom')">导入词表</button>
          </div>
          <textarea class="txt" rows="2" data-text-bind="qa_custom" data-drop-zone="qa_custom" placeholder="选填：自定义重点术语..."></textarea>
        </div>
        <div class="opts-row" style="margin-top:8px;">
          <span class="form-label">目标语种：</span>
          ${buildSelect("quality", "qa_lang_var", "lang_combos", "width:240px;")}
          <span class="form-label">最低频次：</span>
          <input type="text" class="inp" style="width:56px;" data-var-scope="quality" data-var-name="qa_min_freq_var" />
          ${buildCheck("quality", "qa_enable_ai_var", "启用 AI 辅助聚类核验")}
        </div>
      </div>`;
    } else if (sub === 1) {
      ctaLabel = "开始无损防卡顿瘦身优化";
      ctaCmd = "perf_run";
      bodyCard = `<div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 复杂语种大表格 Word 无损瘦身（输出前强校验可见文本 100% 一致）</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('perf_add_files')">选择文件(多选)</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('perf_add_dir')">选择目录</button>
          </div>
        </div>
        ${buildDropZone("perf_smart", "拖入打开缓慢或滚动卡顿的缅甸语/泰语/印地语等复杂文字 .docx 或文件夹", "perf_add_files")}
        <textarea class="txt" rows="4" data-text-bind="perf_inputs" data-drop-zone="perf_smart" placeholder="待优化 .docx 文件或文件夹路径（每行一个）..."></textarea>
        <div class="form-stack" style="margin-top:9px;">
          ${buildPathRow({ scope: "quality", label: "优化结果输出目录", optional: true, varName: "perf_out_dir_var", zone: "perf_out", placeholder: "留空则自动输出至同级「_防卡顿优化」目录...", buttons: [{ label: "选择目录", cmd: "perf_pick_out" }] })}
        </div>
        <div style="display:flex;flex-direction:column;gap:6px;margin-top:9px;">
          ${buildCheck("quality", "perf_merge_runs_var", "合并段落内相邻同格式 <w:r> 节点（严格不跨修订与批注范围边界）")}
          ${buildCheck("quality", "perf_strip_proof_var", "清除拼写校验碎片标记与冗余 rsid 属性（大幅减少重排卡顿）")}
          ${buildCheck("quality", "perf_fixed_layout_var", "强制表格固定列宽栅格（防止 Word 每次滚动实时重算整表列宽）")}
          <div style="display:flex;align-items:center;gap:8px;">
            ${buildCheck("quality", "perf_split_tables_var", "拆分超长单表格，每个子表最大行数：")}
            <input type="text" class="inp" style="width:68px;" data-var-scope="quality" data-var-name="perf_max_rows_var" data-enable-if="quality:perf_split_tables_var" />
          </div>
        </div>
      </div>`;
    } else {
      ctaLabel = "开始多语种标点与正则检查";
      ctaCmd = "punct_run";
      bodyCard = `<div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 多语种标点、特殊空格与正则规则检查</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm btn-secondary" onclick="sendAction('punct_open_manager')">管理 / 导入各语种正则库</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('punct_add_files')">选择文件(多选)</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('punct_add_dir')">选择目录</button>
          </div>
        </div>
        ${buildDropZone("punct_smart", "拖入待检查标点与特殊字符的 .docx 文档或文件夹", "punct_add_files")}
        <textarea class="txt" rows="4" data-text-bind="punct_inputs" data-drop-zone="punct_smart" placeholder="待检查 .docx 文件或文件夹路径（每行一个）..."></textarea>
        <div class="form-stack" style="margin-top:9px;">
          ${buildPathRow({ scope: "quality", label: "检查报告输出目录", optional: true, varName: "punct_out_dir_var", zone: "punct_out", placeholder: "留空则输出至原目录旁...", buttons: [{ label: "选择目录", cmd: "punct_pick_out" }] })}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          <span class="form-label">目标语种：</span>
          ${buildSelect("quality", "punct_lang_var", "lang_combos", "width:250px;")}
          ${buildCheck("quality", "punct_export_clean_var", "同时导出净化不间断空格(^s) / 窄空格 / 零宽方框(^x)后的干净文档")}
        </div>
      </div>`;
    }

    return `
      ${subBar}
      ${bodyCard}
      ${buildExecCard({ primaryLabel: ctaLabel, primaryCmd: ctaCmd, openCmd: "ql_open_out", progScope: "quality", runFlag: "quality", progVar: "progress_var", stageVar: "stage_var", pctVar: "pct_timer_var" })}
      ${buildLogCard("quality_suite")}
    `;
  }

  function renderForeignMixTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. 选择定稿三语稿（中文 / 英文 / 外文）</div>
          <div style="display:flex;gap:6px;">
            <button type="button" class="btn btn-sm" onclick="sendAction('fm_add_files')">选择文件(多选)</button>
            <button type="button" class="btn btn-sm" onclick="sendAction('fm_add_dir')">选择目录</button>
          </div>
        </div>
        ${buildDropZone("fm_smart", "拖入定稿三语稿 .docx 或文件夹，检查第三列里有没有混进中文、英文或其他语种", "fm_add_files")}
        <textarea class="txt" rows="4" data-text-bind="fm_inputs" data-drop-zone="fm_smart" placeholder="三语稿文件或文件夹路径（每行一个）..."></textarea>
        <div class="form-stack" style="margin-top:9px;">
          ${buildPathRow({ scope: "foreign_mix", label: "结果输出目录", optional: true, varName: "out_dir_var", zone: "fm_out", placeholder: "留空则放在稿件旁边的「第三列掺杂外文检查结果」文件夹...", buttons: [{ label: "选择目录", cmd: "fm_pick_out" }] })}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          <span class="form-label">第三列语种：</span>
          ${buildSelect("foreign_mix", "lang_var", "lang_combos", "width:250px;")}
          ${buildCheck("foreign_mix", "export_marked_var", "另存一份标出问题的稿件（浅红底色，原稿不改动）")}
        </div>
        <div class="opts-row" style="margin-top:9px;">
          <span class="form-label">不用报的词 <span class="opt-tag">可选</span></span>
          <input type="text" class="inp" style="flex:1;" data-var-scope="foreign_mix" data-var-name="allow_words_var" placeholder="用逗号隔开，例如：iPhone, IQ, CEO" />
        </div>
      </div>
      ${buildExecCard({ primaryLabel: "开始检查第三列", primaryCmd: "fm_run", openCmd: "fm_open_out", progScope: "foreign_mix", runFlag: "foreign_mix", progVar: "progress_var", stageVar: "stage_var", pctVar: "pct_timer_var" })}
      ${buildLogCard("foreign_mix")}
    `;
  }

  function renderSettingsTab() {
    return `
      <div class="card">
        <div class="card-hdr">
          <div class="card-title">1. AI 模型、计费通道与多密钥轮换池</div>
          <span class="card-sub" data-bind-text="app:settings_key_count_var"></span>
        </div>
        <div class="form-stack">
          <div class="form-row">
            <div class="form-label">AI 模型选择</div>
            ${buildSelect("app", "model_label", "models", "")}
            <button type="button" class="btn btn-sm btn-full" onclick="sendAction('settings_refresh_models')">加载最新模型</button>
          </div>
          <div class="form-row">
            <div class="form-label">API 计费通道</div>
            ${buildSelect("app", "api_mode_label", "api_modes", "")}
            <div></div>
          </div>
          <div class="form-row">
            <div class="form-label">多密钥轮换策略</div>
            ${buildSelect("app", "rotation_label", "rotations", "")}
            <div></div>
          </div>
          <div class="form-row">
            <div class="form-label">网络代理 <span class="opt-tag">可选</span></div>
            <input type="text" class="inp" data-var-scope="app" data-var-name="network_proxy_var" placeholder="留空自动读取系统代理，或填 http://127.0.0.1:7890" />
            <button type="button" class="btn btn-sm btn-full" onclick="sendAction('check_network')">立即检测网络</button>
          </div>
        </div>

        <div style="margin-top:11px;">
          <div style="display:flex;align-items:center;justify-content:space-between;margin-bottom:5px;">
            <span class="form-label">API 密钥列表（支持每行填写 1 个 Key，支持混填多个 Key 自动并发/轮换防超速）：</span>
            ${buildCheck("app", "remember_key_var", "本机加密记住密钥池 (Windows DPAPI)")}
          </div>
          <textarea class="txt" rows="6" data-text-bind="settings_keys" placeholder="粘贴您的 Gemini / Vertex AI API Key（每行一个，仅本机 DPAPI 加密存储，绝不上传第三方）..."></textarea>
        </div>

        <div style="display:flex;flex-wrap:wrap;align-items:center;justify-content:space-between;gap:8px;margin-top:11px;">
          <div style="display:flex;flex-wrap:wrap;gap:8px;">
            <button type="button" class="btn btn-primary" onclick="sendAction('settings_save')">${ICONS.check}<span>保存设置</span></button>
            <button type="button" class="btn btn-secondary" onclick="sendAction('settings_test_one')">测试单个连接</button>
            <button type="button" class="btn btn-secondary" onclick="openKeyTestModal()">批量检测全部 Key</button>
          </div>
          <button type="button" class="btn btn-ghost" onclick="sendAction('settings_clear_keys')">清空密钥输入</button>
        </div>
        <div class="summary-bar" style="margin-top:9px;" data-bind-text="app:settings_save_status_var"></div>
      </div>

      <div class="card">
        <div class="card-hdr"><div class="card-title">2. 排版黄标连片规则、语种字体库与双保险界面切换</div></div>
        <div class="form-stack">
          <div class="form-row">
            <div class="form-label">黄标连片间隔词数</div>
            <div style="display:flex;align-items:center;gap:8px;">
              <input type="text" class="inp" style="width:80px;" data-var-scope="app" data-var-name="yellow_gap_words_var" />
              <span class="card-sub">两处黄色改点中间相隔 ≤ N 个未改动英文词时自动连成一整片黄色（默认 3）</span>
            </div>
            <div></div>
          </div>
          <div class="form-row">
            <div class="form-label">语种与标准字体库</div>
            <div class="card-sub" style="white-space:pre-line;" data-bind-text="app:fav_summary_var"></div>
            <button type="button" class="btn btn-sm btn-secondary btn-full" onclick="openLangModal()">管理语种与字体库</button>
          </div>
          <div class="form-row">
            <div class="form-label">界面模式双保险</div>
            <div class="card-sub">当前为「方案 A：鼠尾草青 · 云母暖白」现代桌面规范界面，底层处理逻辑 100% 原生零改动；可随时无损切回经典界面。</div>
            <button type="button" class="btn btn-sm btn-full" onclick="sendAction('switch_classic_ui')">切回经典界面</button>
          </div>
        </div>
      </div>
    `;
  }

  const PAGE_RENDERERS = {
    main: renderMainTab,
    recolor: renderRecolorTab,
    fa: renderFullArticleTab,
    dd: renderDedupTab,
    ingest: renderIngestTab,
    wc: renderWordCountTab,
    fel: renderFellowshipTab,
    quote_check: renderQuoteCheckTab,
    typeset: renderTypesetTab,
    book_update: renderBookUpdateTab,
    hymn_rev: renderHymnRevTab,
    hymn_ingest: renderHymnIngestTab,
    movie_suite: renderMovieSuiteTab,
    quality_suite: renderQualitySuiteTab,
    foreign_mix: renderForeignMixTab,
    settings: renderSettingsTab
  };

  // ---------------- Sidebar & Global Header Rendering ----------------
  let sidebarBuilt = false;
  function ensureSidebarBuilt() {
    if (sidebarBuilt) return;
    const nav = document.getElementById("sidebarNav");
    if (!nav) return;
    nav.innerHTML = NAV_GROUPS.map((g) => {
      const btns = g.items.map((it) =>
        `<button type="button" class="nav-item" data-nav-key="${esc(it.key)}" data-drop-zone="nav_${esc(it.key)}" onclick="switchTab('${esc(it.key)}')">
          <span>${esc(it.title)}</span>
        </button>`
      ).join("");
      return `<div class="nav-group">
        <div class="nav-group-hdr ${esc(g.cls)}"><span class="dot"></span><span>${esc(g.title)}</span></div>
        ${btns}
      </div>`;
    }).join("");
    sidebarBuilt = true;
  }

  function patchShellHeader() {
    ensureSidebarBuilt();
    const verEl = document.getElementById("sidebarVersion");
    if (verEl) verEl.textContent = "v" + (S.version || "2.3.0");

    document.querySelectorAll("[data-nav-key]").forEach((btn) => {
      btn.classList.toggle("active", btn.getAttribute("data-nav-key") === S.active_tab);
    });

    const meta = TAB_META[S.active_tab] || TAB_META.main;
    const grpEl = document.getElementById("topGroupTag");
    const ttlEl = document.getElementById("topPageTitle");
    if (grpEl) grpEl.textContent = meta.groupTitle;
    if (ttlEl) ttlEl.textContent = meta.title;

    const idxTxt = String(getVar("app", "top_indexing_var", "") || "").trim();
    const idxEl = document.getElementById("indexingBadge");
    if (idxEl) {
      idxEl.textContent = idxTxt;
      idxEl.classList.toggle("hidden", !idxTxt);
    }

    const sumEl = document.getElementById("topStatusSummary");
    if (sumEl) {
      sumEl.textContent = String(getVar("app", "top_status_summary_var", "") || "模型: 就绪");
    }

    const instEl = document.getElementById("instanceBadge");
    if (instEl) {
      const instNo = Number(S.instance_no || 0);
      instEl.textContent = instNo >= 2 ? `窗口 #${instNo}` : "";
      instEl.classList.toggle("hidden", instNo < 2);
    }

    // Network pill
    const netEl = document.getElementById("netBadge");
    const netTxtEl = document.getElementById("netText");
    if (netEl && netTxtEl) {
      const nh = S.net_health || {};
      const rawTxt = String(getVar("app", "net_status_text_var", "网络正常") || "网络正常").replace(/^●\s*/, "");
      netTxtEl.textContent = rawTxt;
      netEl.classList.remove("net-ok", "net-warn", "net-err");
      if (nh.internet === false) netEl.classList.add("net-err");
      else if (nh.internet === true && nh.gemini === false) netEl.classList.add("net-warn");
      else netEl.classList.add("net-ok");
    }

    // Update banner
    const upInfo = S.update_info;
    const banner = document.getElementById("updateBanner");
    const bannerTxt = document.getElementById("updateBannerText");
    if (banner && bannerTxt) {
      if (upInfo && upInfo.has_update) {
        bannerTxt.textContent = `发现新版本 v${upInfo.latest_version}（点击即可更新）`;
        banner.classList.remove("hidden");
      } else {
        banner.classList.add("hidden");
      }
    }
  }

  // ---------------- Surgical Page Skeleton & Live Value Patching ----------------
  function currentRouteSignature() {
    const t = S.active_tab || "main";
    let sub = 0;
    if (t === "ingest") sub = S.subtabs.ingest || 0;
    else if (t === "fel") sub = S.subtabs.fel || 0;
    else if (t === "movie_suite") sub = S.subtabs.movie || 0;
    else if (t === "quality_suite") sub = S.subtabs.quality || 0;
    return t + ":" + sub;
  }

  function bindViewportInputs(vp) {
    vp.querySelectorAll("input[data-var-name], select[data-var-name]").forEach((el) => {
      const scope = el.getAttribute("data-var-scope") || "app";
      const name = el.getAttribute("data-var-name");
      if (el.type === "checkbox") {
        el.addEventListener("change", () => sendVar(scope, name, el.checked));
      } else if (el.tagName === "SELECT") {
        el.addEventListener("change", () => sendVar(scope, name, el.value));
      } else {
        el.addEventListener("input", () => sendVarDebounced(scope, name, el.value));
        el.addEventListener("change", () => sendVar(scope, name, el.value));
      }
    });

    vp.querySelectorAll("input[type='radio'][data-radio-name]").forEach((el) => {
      const scope = el.getAttribute("data-radio-scope") || "app";
      const name = el.getAttribute("data-radio-name");
      el.addEventListener("change", () => {
        if (el.checked) sendVar(scope, name, el.value);
      });
    });

    vp.querySelectorAll("textarea[data-text-bind]").forEach((el) => {
      const name = el.getAttribute("data-text-bind");
      el.addEventListener("input", () => sendTextDebounced(name, el.value));
      el.addEventListener("blur", () => flushPendingInputs());
    });
  }

  function patchSelectOptions(vp) {
    vp.querySelectorAll("select[data-options-src]").forEach((sel) => {
      const srcKey = sel.getAttribute("data-options-src");
      const list = (S.options && S.options[srcKey]) || [];
      const scope = sel.getAttribute("data-var-scope") || "app";
      const name = sel.getAttribute("data-var-name");
      const curVal = String(getVar(scope, name, "") || "");
      const items = curVal && list.indexOf(curVal) < 0 ? [curVal].concat(list) : list;
      const sig = JSON.stringify(items);
      if (sel.getAttribute("data-opts-sig") !== sig) {
        sel.setAttribute("data-opts-sig", sig);
        sel.innerHTML = items.map((opt) => `<option value="${esc(opt)}">${esc(opt)}</option>`).join("");
      }
      if (document.activeElement !== sel && curVal) {
        sel.value = curVal;
      }
    });
  }

  function patchConditionalStates() {
    const vp = document.getElementById("pageViewport");
    if (!vp) return;
    vp.querySelectorAll("[data-enable-if]").forEach((el) => {
      const spec = el.getAttribute("data-enable-if") || "";
      const parts = spec.split(":");
      const enabled = Boolean(getVar(parts[0] || "app", parts[1] || "", false));
      el.disabled = !enabled;
    });
  }

  function patchTables(vp) {
    vp.querySelectorAll("table[data-table-id]").forEach((tbl) => {
      const tid = tbl.getAttribute("data-table-id");
      const rows = (S.tables && S.tables[tid]) || [];
      const sig = JSON.stringify(rows);
      const tbody = tbl.querySelector("tbody");
      if (!tbody) return;

      if (tableSignatures[tid] !== sig) {
        tableSignatures[tid] = sig;
        const colCount = tbl.querySelectorAll("thead th").length || 1;
        if (!rows.length) {
          tbody.innerHTML = `<tr><td colspan="${colCount}" class="table-empty">${esc(tbl.getAttribute("data-empty-text") || "暂无记录")}</td></tr>`;
        } else {
          const selSet = tableSelections[tid] || new Set();
          const listName = tbl.getAttribute("data-list-name") || "";
          const reorderCmd = tbl.getAttribute("data-reorder-cmd") || "";
          tbody.innerHTML = rows.map((r, idx) => {
            const isSel = selSet.has(idx);
            const tds = r.map((cell) => `<td title="${esc(cell)}">${esc(cell)}</td>`).join("");
            const dragAttr = reorderCmd ? ` draggable="true" title="按住拖动可调整顺序"` : "";
            return `<tr data-row-idx="${idx}" class="${isSel ? "selected" : ""}${reorderCmd ? " row-draggable" : ""}"${dragAttr}>${tds}</tr>`;
          }).join("");
          if (reorderCmd) bindRowReorder(tbl, tid, reorderCmd);

          tbody.querySelectorAll("tr[data-row-idx]").forEach((tr) => {
            const idx = Number(tr.getAttribute("data-row-idx"));
            tr.addEventListener("click", (ev) => {
              const set = tableSelections[tid] || new Set();
              if (ev.ctrlKey || ev.metaKey) {
                if (set.has(idx)) set.delete(idx);
                else set.add(idx);
              } else {
                set.clear();
                set.add(idx);
              }
              tableSelections[tid] = set;
              tbody.querySelectorAll("tr[data-row-idx]").forEach((rowEl) => {
                rowEl.classList.toggle("selected", set.has(Number(rowEl.getAttribute("data-row-idx"))));
              });
            });
            if (listName) {
              tr.addEventListener("dblclick", () => {
                window.sendAction("open_list_item_dir", { list_name: listName, index: idx });
              });
            }
          });
        }
      }
    });
  }

  function formatElapsed(sec) {
    const s = Math.max(0, Math.floor(sec));
    const mm = String(Math.floor(s / 60)).padStart(2, "0");
    const ss = String(s % 60).padStart(2, "0");
    return mm + ":" + ss;
  }

  function patchProgressAndCta(vp) {
    const card = vp.querySelector(".exec-card");
    if (!card) return;

    const pScope = card.getAttribute("data-prog-scope") || "app";
    const rFlag = card.getAttribute("data-run-flag") || "app";
    const pVar = card.getAttribute("data-prog-var") || "progress_var";
    const sVar = card.getAttribute("data-stage-var") || "stage_var";
    const pctVar = card.getAttribute("data-pct-var") || "";

    const isThisRunning = Boolean(S.running_flags && S.running_flags[rFlag]);
    const now = Date.now();
    if (isThisRunning) {
      if (!runTimers[rFlag]) runTimers[rFlag] = now;
    } else {
      delete runTimers[rFlag];
    }

    const rawPct = Number(getVar(pScope, pVar, 0) || 0);
    const pctClamped = Math.min(100, Math.max(0, rawPct));
    const stageStr = String(getVar(pScope, sVar, "状态：就绪") || "状态：就绪");
    let pctText = pctVar ? String(getVar(pScope, pctVar, "") || "") : `${Math.round(pctClamped)}%`;
    if (!pctText) pctText = `${Math.round(pctClamped)}%`;

    if (isThisRunning && runTimers[rFlag] && pctText.indexOf("⏱") < 0 && pctText.indexOf(":") < 0) {
      const elapsedSec = (now - runTimers[rFlag]) / 1000;
      pctText = (pctClamped <= 0.2 ? "执行中" : `${Math.round(pctClamped)}%`) + ` · ⏱ ${formatElapsed(elapsedSec)}`;
    }

    const stageEl = card.querySelector("[data-prog-stage-el]");
    const pctEl = card.querySelector("[data-prog-pct-el]");
    const barEl = card.querySelector("progress[data-prog-bar-el]");
    if (stageEl) stageEl.textContent = stageStr;
    if (pctEl) pctEl.textContent = pctText;
    if (barEl) {
      if (isThisRunning && pctClamped <= 0.3) {
        barEl.removeAttribute("value");
        barEl.classList.remove("done");
      } else {
        barEl.value = pctClamped;
        barEl.classList.toggle("done", !isThisRunning && pctClamped >= 99.9);
      }
    }

    const ctaBtn = card.querySelector("[data-primary-cta]");
    if (ctaBtn) {
      ctaBtn.disabled = Boolean(S.any_running);
      const baseLbl = ctaBtn.getAttribute("data-cta-label") || "开始执行";
      const iconSpan = ctaBtn.querySelector(".cta-icon");
      const txtSpan = ctaBtn.querySelector(".cta-text");
      if (iconSpan) iconSpan.innerHTML = isThisRunning ? ICONS.spin : ICONS.play;
      if (txtSpan) txtSpan.textContent = isThisRunning ? "正在处理中..." : baseLbl;
    }

    card.querySelectorAll("[data-run-disable]").forEach((btn) => {
      btn.disabled = Boolean(S.any_running);
    });
  }

  function classifyLogLine(ln) {
    if (!ln) return "";
    if (/❌|失败|错误|异常|ERROR|Traceback/i.test(ln)) return "log-err";
    if (/⚠|警告|跳过|不一致|拦截|冲突/.test(ln)) return "log-warn";
    if (/✅|完成|成功|100%|已导出|已保存/.test(ln)) return "log-ok";
    if (/^={3,}|^-{3,}|^【|^\[阶段/.test(ln.trim())) return "log-hdr";
    if (/\[AI\]|正在|开始|配对|扫描/.test(ln)) return "log-info";
    return "";
  }

  function patchLogs(vp) {
    vp.querySelectorAll("[data-log-key]").forEach((box) => {
      const k = box.getAttribute("data-log-key");
      const raw = String(LOGS[k] || "");
      const prev = logSignatures[k];
      if (prev === raw) return;
      const nearBottom = (box.scrollHeight - box.scrollTop - box.clientHeight) < 48;
      logSignatures[k] = raw;
      if (!raw.trim()) {
        box.innerHTML = `<div class="log-line log-dim">等待任务执行，所有进度细节与校验结果将在此实时显示...</div>`;
        return;
      }
      const renderLine = (ln) => `<div class="log-line ${classifyLogLine(ln)}">${esc(ln)}</div>`;
      if (prev && prev.trim() && raw.length > prev.length && raw.startsWith(prev) && box.lastElementChild) {
        // Append-only fast path: re-render just the (possibly extended) last line + the new lines
        const prevCount = prev.split(/\r?\n/).length;
        const lines = raw.split(/\r?\n/);
        box.removeChild(box.lastElementChild);
        box.insertAdjacentHTML("beforeend", lines.slice(prevCount - 1).map(renderLine).join(""));
      } else {
        box.innerHTML = raw.split(/\r?\n/).map(renderLine).join("");
      }
      if (nearBottom) box.scrollTop = box.scrollHeight;
    });
  }

  // ---------------- Tab 1「常用路径历史 ▾」下拉菜单 ----------------
  let histMenu = null;  // { field, varName, checkVar, label, btn }

  function getPathHistory(field) {
    const h = (S && S.sc1_path_history) || {};
    return Array.isArray(h[field]) ? h[field] : [];
  }

  function splitPathTail(p) {
    const s = String(p || "").replace(/[\\/]+$/, "");
    const idx = Math.max(s.lastIndexOf("\\"), s.lastIndexOf("/"));
    return idx >= 0 ? { name: s.slice(idx + 1) || s, parent: s.slice(0, idx) } : { name: s, parent: "" };
  }

  function patchHistoryButtons(vp) {
    vp.querySelectorAll(".hist-btn[data-hist-field]").forEach((btn) => {
      const n = getPathHistory(btn.getAttribute("data-hist-field")).length;
      const badge = btn.querySelector("[data-hist-count]");
      if (badge) {
        badge.textContent = n ? String(n) : "";
        badge.classList.toggle("hidden", !n);
      }
      btn.classList.toggle("hist-empty", !n);
      if (!btn._histBound) {
        btn._histBound = true;
        btn.addEventListener("click", (ev) => {
          ev.preventDefault();
          ev.stopPropagation();
          if (histMenu && histMenu.btn === btn) closeHistoryMenu();
          else openHistoryMenu(btn);
        });
      }
    });
    if (histMenu && !document.body.contains(histMenu.btn)) closeHistoryMenu();
    else if (histMenu) renderHistoryMenu();
  }

  function ensureHistPopover() {
    let pop = document.getElementById("histPopover");
    if (!pop) {
      pop = document.createElement("div");
      pop.id = "histPopover";
      pop.className = "hist-popover hidden";
      pop.setAttribute("role", "listbox");
      pop.addEventListener("click", onHistPopoverClick);
      document.body.appendChild(pop);
    }
    return pop;
  }

  function positionHistPopover() {
    if (!histMenu) return;
    const pop = ensureHistPopover();
    const wrap = histMenu.btn.closest(".inp-hist-wrap") || histMenu.btn;
    const r = wrap.getBoundingClientRect();
    const w = Math.max(360, Math.min(r.width, window.innerWidth - 24));
    let x = Math.min(r.left, window.innerWidth - w - 12);
    x = Math.max(12, x);
    pop.style.width = w + "px";
    pop.style.left = x + "px";
    const below = window.innerHeight - r.bottom - 12;
    const h = pop.offsetHeight || 240;
    if (below < Math.min(h, 220) && r.top > below) {
      pop.style.top = Math.max(8, r.top - h - 4) + "px";
    } else {
      pop.style.top = (r.bottom + 4) + "px";
    }
  }

  function renderHistoryMenu() {
    if (!histMenu) return;
    const pop = ensureHistPopover();
    const items = getPathHistory(histMenu.field);
    const remember = Boolean(getVar("app", "sc1_remember_paths_var", false));
    const curVal = String(getVar("app", histMenu.varName, "") || "").trim().toLowerCase();
    const sig = JSON.stringify([histMenu.field, items, remember, curVal]);
    if (pop.getAttribute("data-sig") === sig) return;
    pop.setAttribute("data-sig", sig);
    const head = `<div class="hist-head"><span>${esc(histMenu.label)} · 常用路径</span><span class="hist-head-meta">${items.length} / 12</span></div>`;
    let body;
    if (!items.length) {
      body = `<div class="hist-empty-tip">${remember
        ? "暂无记录：选择、拖入或输入路径后会自动出现在这里。"
        : "暂无记录：请先勾选顶部「记住常用路径」，之后用过的路径都会记在这里。"}</div>`;
    } else {
      body = `<ul class="hist-list">${items.map((p, i) => {
        const t = splitPathTail(p);
        const isCur = curVal && String(p).trim().toLowerCase() === curVal;
        return `<li class="hist-item${isCur ? " hist-current" : ""}" role="option" data-hist-idx="${i}" title="${esc(p)}">
          <span class="hist-ico">${ICONS.folder}</span>
          <span class="hist-text"><span class="hist-name">${esc(t.name)}${isCur ? '<span class="hist-cur-tag">当前</span>' : ""}</span><span class="hist-path">${esc(p)}</span></span>
          <button type="button" class="hist-del" data-hist-del="${i}" title="删除这条记录" aria-label="删除这条记录">×</button>
        </li>`;
      }).join("")}</ul>`;
    }
    const foot = items.length
      ? `<div class="hist-foot">${remember ? "" : '<span class="hist-foot-tip">「记住常用路径」已关闭：不再新增记录</span>'}<button type="button" class="hist-clear" data-hist-clear="1">清空本栏记录</button></div>`
      : "";
    pop.innerHTML = head + body + foot;
    positionHistPopover();
  }

  function openHistoryMenu(btn) {
    closeHistoryMenu();
    histMenu = {
      field: btn.getAttribute("data-hist-field"),
      varName: btn.getAttribute("data-hist-var"),
      checkVar: btn.getAttribute("data-hist-check") || "",
      label: btn.getAttribute("data-hist-label") || "",
      btn: btn
    };
    btn.setAttribute("aria-expanded", "true");
    btn.classList.add("open");
    const pop = ensureHistPopover();
    pop.removeAttribute("data-sig");
    pop.classList.remove("hidden");
    renderHistoryMenu();
  }

  function closeHistoryMenu() {
    if (histMenu && histMenu.btn) {
      histMenu.btn.setAttribute("aria-expanded", "false");
      histMenu.btn.classList.remove("open");
    }
    histMenu = null;
    const pop = document.getElementById("histPopover");
    if (pop) pop.classList.add("hidden");
  }

  function onHistPopoverClick(ev) {
    if (!histMenu) return;
    ev.stopPropagation();
    const items = getPathHistory(histMenu.field);
    const field = histMenu.field;
    const delBtn = ev.target.closest("[data-hist-del]");
    if (delBtn) {
      const p = items[Number(delBtn.getAttribute("data-hist-del"))];
      if (p == null) return;
      S.sc1_path_history = Object.assign({}, S.sc1_path_history || {});
      S.sc1_path_history[field] = items.filter((x) => x !== p);
      window.sendAction("sc1_history_remove", { field: field, path: p });
      renderHistoryMenu();
      patchHistoryButtons(document.getElementById("pageViewport") || document);
      return;
    }
    if (ev.target.closest("[data-hist-clear]")) {
      S.sc1_path_history = Object.assign({}, S.sc1_path_history || {});
      S.sc1_path_history[field] = [];
      window.sendAction("sc1_history_clear", { field: field });
      renderHistoryMenu();
      patchHistoryButtons(document.getElementById("pageViewport") || document);
      return;
    }
    const li = ev.target.closest("[data-hist-idx]");
    if (li) {
      const p = items[Number(li.getAttribute("data-hist-idx"))];
      if (p == null) return;
      if (!S.vars.app) S.vars.app = {};
      S.vars.app[histMenu.varName] = p;
      if (histMenu.checkVar) S.vars.app[histMenu.checkVar] = true;  // auto-tick 底稿 / 查重包
      const inp = histMenu.btn.closest(".inp-hist-wrap") && histMenu.btn.closest(".inp-hist-wrap").querySelector("input");
      if (inp) {
        inp.disabled = false;
        inp.value = p;
      }
      const varName = histMenu.varName;
      closeHistoryMenu();
      window.sendAction("sc1_history_pick", { field: field, path: p, var: varName });
      patchPageValues();
    }
  }

  document.addEventListener("click", (ev) => {
    if (!histMenu) return;
    const pop = document.getElementById("histPopover");
    if (pop && pop.contains(ev.target)) return;
    if (histMenu.btn.contains(ev.target)) return;
    closeHistoryMenu();
  });
  document.addEventListener("keydown", (ev) => { if (ev.key === "Escape" && histMenu) closeHistoryMenu(); });
  window.addEventListener("resize", () => { if (histMenu) positionHistPopover(); });
  document.addEventListener("scroll", (ev) => {
    if (!histMenu) return;
    const pop = document.getElementById("histPopover");
    if (pop && pop.contains(ev.target)) return;
    positionHistPopover();
  }, true);

  window.openNewWorkbenchWindow = function () {
    window.sendAction("open_new_window");
    showToast("info", "正在打开新的工作台窗口", "新窗口为独立进程，可同时处理不同语系 / 任务；设置与常用路径会安全合并保存。", { timeout: 4500 });
  };

  function patchPageValues() {
    const vp = document.getElementById("pageViewport");
    if (!vp) return;

    patchSelectOptions(vp);

    vp.querySelectorAll("input[data-var-name]").forEach((el) => {
      const scope = el.getAttribute("data-var-scope") || "app";
      const name = el.getAttribute("data-var-name");
      const val = getVar(scope, name, el.type === "checkbox" ? false : "");
      if (el.type === "checkbox") {
        el.checked = Boolean(val);
      } else if (!isUserActivelyEditing(el, "var:" + scope + ":" + name)) {
        const strVal = String(val == null ? "" : val);
        if (el.value !== strVal) el.value = strVal;
      }
    });

    vp.querySelectorAll("input[type='radio'][data-radio-name]").forEach((el) => {
      const scope = el.getAttribute("data-radio-scope") || "app";
      const name = el.getAttribute("data-radio-name");
      const val = String(getVar(scope, name, "") || "");
      el.checked = (el.value === val);
    });

    vp.querySelectorAll("textarea[data-text-bind]").forEach((el) => {
      const name = el.getAttribute("data-text-bind");
      if (isUserActivelyEditing(el, "txt:" + name)) return;
      const val = String((S.texts && S.texts[name]) || "");
      if (el.value !== val) el.value = val;
    });

    vp.querySelectorAll("[data-bind-text]").forEach((el) => {
      const spec = el.getAttribute("data-bind-text") || "";
      const parts = spec.split(":");
      el.textContent = String(getVar(parts[0] || "app", parts[1] || "", "") || "");
    });

    patchConditionalStates();
    adoptBackendSelections();
    patchTables(vp);
    patchProgressAndCta(vp);
    patchLogs(vp);
    patchHistoryButtons(vp);
  }

  // A focused field is only protected from backend refresh while the user is REALLY typing in it.
  // (Previously any focused <input> was skipped, so a path dropped/picked while the caret sat in the
  //  box never appeared on screen and users could not tell whether the drop worked.)
  function isUserActivelyEditing(el, key) {
    if (document.activeElement !== el) return false;
    if (pendingDebounces.has(key)) return true;
    const t = lastLocalEdit[key] || 0;
    return Date.now() - t < 1500;
  }

  function adoptBackendSelections() {
    const sels = (S && S.selections) || {};
    Object.keys(sels).forEach((tid) => {
      const arr = Array.isArray(sels[tid]) ? sels[tid].map(Number) : [];
      const sig = JSON.stringify(arr);
      if (lastBackendSelections[tid] !== sig) {
        lastBackendSelections[tid] = sig;
        if (arr.length || (tableSelections[tid] && tableSelections[tid].size)) {
          tableSelections[tid] = new Set(arr);
          applyRowSelectionClasses(tid);
        }
      }
    });
  }

  function applyRowSelectionClasses(tid) {
    const set = tableSelections[tid] || new Set();
    document.querySelectorAll(`table[data-table-id="${tid}"] tbody tr[data-row-idx]`).forEach((rowEl) => {
      rowEl.classList.toggle("selected", set.has(Number(rowEl.getAttribute("data-row-idx"))));
    });
  }

  function syncAll() {
    patchShellHeader();
    const vp = document.getElementById("pageViewport");
    if (!vp) return;

    const sig = currentRouteSignature();
    if (sig !== renderedRouteSig) {
      renderedRouteSig = sig;
      closeHistoryMenu();
      Object.keys(tableSignatures).forEach((k) => delete tableSignatures[k]);
      Object.keys(logSignatures).forEach((k) => delete logSignatures[k]);
      const fn = PAGE_RENDERERS[S.active_tab] || renderMainTab;
      vp.innerHTML = fn();
      vp.scrollTop = 0;
      bindViewportInputs(vp);
      enhanceDropTargets(vp);
    }
    patchPageValues();
    if (activeModalKind === "lang") renderLangModalBody();
    else if (activeModalKind === "oauth") renderOAuthModalBody();
  }

  // Live 1-second timer refresh while any task is running
  setInterval(() => {
    if (S.any_running) {
      const vp = document.getElementById("pageViewport");
      if (vp) patchProgressAndCta(vp);
    }
  }, 1000);

  // ---------------- Native <dialog> Modals ----------------
  function getDialog() {
    return document.getElementById("modalRoot");
  }

  window.closeModal = function () {
    const dlg = getDialog();
    activeModalKind = "";
    if (dlg && dlg.open) dlg.close();
  };

  function showDialogHtml(kind, html, maxWidth) {
    const dlg = getDialog();
    if (!dlg) return;
    activeModalKind = kind;
    dlg.style.width = `min(${maxWidth || 680}px, calc(100vw - 40px))`;
    dlg.innerHTML = html;
    if (!dlg.open) dlg.showModal();
  }

  // Light dismiss fallback for WebView2 versions prior to Edge 134
  document.addEventListener("DOMContentLoaded", () => {
    const dlg = getDialog();
    if (dlg) {
      dlg.addEventListener("close", () => {
        activeModalKind = "";
        dlg.returnValue = "";
      });
      if (!("closedBy" in HTMLDialogElement.prototype)) {
        let pressedOut = false;
        const isOut = (e) => {
          const r = dlg.getBoundingClientRect();
          return e.clientX < r.left || e.clientX > r.right || e.clientY < r.top || e.clientY > r.bottom;
        };
        dlg.addEventListener("pointerdown", (e) => { pressedOut = isOut(e); });
        dlg.addEventListener("pointerup", (e) => { if (pressedOut && isOut(e)) window.closeModal(); });
      }
    }
  });

  function showToastModal(level, title, message) {
    const badgeColor = level === "error" ? "var(--err)" : (level === "warning" ? "var(--warn)" : "var(--primary)");
    const badgeBg = level === "error" ? "var(--err-bg)" : (level === "warning" ? "var(--warn-bg)" : "var(--primary-soft)");
    showDialogHtml("toast", `
      <div class="modal-hdr">
        <h1 id="modalTitle" class="modal-title" style="display:flex;align-items:center;gap:8px;">
          <span style="display:inline-block;width:9px;height:9px;border-radius:50%;background:${badgeColor};"></span>
          <span>${esc(title || "系统提示")}</span>
        </h1>
        <button type="button" class="btn btn-sm" onclick="closeModal()">关闭</button>
      </div>
      <div class="modal-body">
        <div style="background:${badgeBg};border-radius:9px;padding:12px 14px;white-space:pre-wrap;word-break:break-word;font-size:12.8px;line-height:1.58;color:var(--text-main);" class="selectable-log">${esc(message)}</div>
      </div>
      <div class="modal-foot">
        <button type="button" class="btn btn-primary" autofocus onclick="closeModal()">确定</button>
      </div>
    `, 540);
  }

  // 1) Language & Font Library Modal
  window.openLangModal = function () {
    langSearchQuery = "";
    showDialogHtml("lang", `
      <div class="modal-hdr">
        <h1 id="modalTitle" class="modal-title">多语种代号与标准排版字体库</h1>
        <button type="button" class="btn btn-sm" onclick="closeModal()">关闭</button>
      </div>
      <div class="modal-body">
        <input id="langSearchInput" type="search" class="inp" placeholder="搜索语种代号、中文名或标准字体（点击 ★ 可将高频语种置顶）..." oninput="onLangSearch(this.value)" autofocus />
        <div id="langTableHost" class="table-wrap" style="max-height:290px;"></div>
        <div style="border-top:1px solid var(--border);padding-top:10px;">
          <div class="form-label" style="margin-bottom:6px;">新增或修改语种排版标准（字号单位：半点 half-points，如 32=16pt，24=12pt，21=10.5pt）：</div>
          <div style="display:grid;grid-template-columns:78px 115px 1fr 64px 64px 64px auto;gap:6px;align-items:center;">
            <input id="leCode" type="text" class="inp" placeholder="代号 ES" />
            <input id="leName" type="text" class="inp" placeholder="名称 西班牙语" />
            <input id="leFont" type="text" class="inp" placeholder="字体 Georgia / Arial" value="Times New Roman" />
            <input id="leTitle" type="text" class="inp" placeholder="标题" value="32" title="标题字号(半点)" />
            <input id="leBody" type="text" class="inp" placeholder="正文" value="24" title="正文字号(半点)" />
            <input id="leCit" type="text" class="inp" placeholder="引文" value="21" title="引文字号(半点)" />
            <button type="button" class="btn btn-secondary" onclick="saveLangEntry()">保存语种</button>
          </div>
        </div>
      </div>
      <div class="modal-foot">
        <button type="button" class="btn btn-primary" onclick="closeModal()">完成</button>
      </div>
    `, 740);
    renderLangModalBody();
  };

  window.onLangSearch = function (q) {
    langSearchQuery = String(q || "").trim().toLowerCase();
    renderLangModalBody();
  };

  window.fillLangEditor = function (code) {
    const item = ((S.options && S.options.languages_raw) || []).find((x) => String(x.code || "").toUpperCase() === code);
    if (!item) return;
    document.getElementById("leCode").value = item.code || "";
    document.getElementById("leName").value = item.name || "";
    document.getElementById("leFont").value = item.font || "Times New Roman";
    document.getElementById("leTitle").value = item.title_sz || 32;
    document.getElementById("leBody").value = item.body_sz || 24;
    document.getElementById("leCit").value = item.citation_sz || 21;
  };

  window.saveLangEntry = function () {
    const entry = {
      code: (document.getElementById("leCode").value || "").trim().toUpperCase(),
      name: (document.getElementById("leName").value || "").trim(),
      font: (document.getElementById("leFont").value || "Times New Roman").trim(),
      title_sz: parseInt(document.getElementById("leTitle").value || "32", 10) || 32,
      body_sz: parseInt(document.getElementById("leBody").value || "24", 10) || 24,
      citation_sz: parseInt(document.getElementById("leCit").value || "21", 10) || 21
    };
    window.sendAction("lang_upsert", { entry: entry });
  };

  function renderLangModalBody() {
    const host = document.getElementById("langTableHost");
    if (!host) return;
    const raw = ((S.options && S.options.languages_raw) || []).slice();
    raw.sort((a, b) => (Number(Boolean(b.favorite)) - Number(Boolean(a.favorite))) || String(a.code || "").localeCompare(String(b.code || "")));
    const filtered = raw.filter((it) => {
      if (!langSearchQuery) return true;
      const hay = `${it.code || ""} ${it.name || ""} ${it.font || ""}`.toLowerCase();
      return hay.indexOf(langSearchQuery) >= 0;
    });
    const rowsHtml = filtered.map((it) => {
      const code = String(it.code || "").toUpperCase();
      const fav = Boolean(it.favorite);
      return `<tr>
        <td><button type="button" class="btn btn-sm ${fav ? "btn-secondary" : ""}" onclick="sendAction('lang_toggle_fav', { code: '${esc(code)}' })">${fav ? "★ 常用" : "☆ 置顶"}</button></td>
        <td style="font-family:var(--font-mono);font-weight:700;">${esc(code)}</td>
        <td>${esc(it.name || "")}</td>
        <td>${esc(it.font || "Times New Roman")}</td>
        <td style="font-family:var(--font-mono);">${esc(it.title_sz || 32)} / ${esc(it.body_sz || 24)} / ${esc(it.citation_sz || 21)}</td>
        <td>
          <button type="button" class="btn btn-sm" onclick="fillLangEditor('${esc(code)}')">编辑</button>
          <button type="button" class="btn btn-sm btn-ghost" onclick="sendAction('lang_delete', { code: '${esc(code)}' })">删除</button>
        </td>
      </tr>`;
    }).join("");
    host.innerHTML = `<table class="data-table">
      <thead><tr><th>常用置顶</th><th>代号</th><th>语种名称</th><th>标准字体</th><th>标题/正文/引文</th><th>操作</th></tr></thead>
      <tbody>${rowsHtml || '<tr><td colspan="6" class="table-empty">无匹配语种</td></tr>'}</tbody>
    </table>`;
  }

  // 2) Google OAuth Modal
  window.openOAuthModal = function () {
    showDialogHtml("oauth", `
      <div class="modal-hdr">
        <h1 id="modalTitle" class="modal-title">Google 云端表格与文档 OAuth 授权管理</h1>
        <button type="button" class="btn btn-sm" onclick="closeModal()">关闭</button>
      </div>
      <div class="modal-body" id="oauthModalBody"></div>
      <div class="modal-foot">
        <button type="button" class="btn btn-primary" autofocus onclick="closeModal()">完成</button>
      </div>
    `, 580);
    renderOAuthModalBody();
  };

  function renderOAuthModalBody() {
    const box = document.getElementById("oauthModalBody");
    if (!box) return;
    const oa = S.oauth || {};
    box.innerHTML = `
      <div class="summary-bar" style="margin-top:0;">
        当前状态：${oa.is_authorized ? `已登录授权 (${esc(oa.email || "Google 账号")})` : "未登录 Google 账号（公开只读链接可免授权直接读取；受限链接需授权）"}
        ${oa.has_json ? ` ｜ 客户端凭证：${esc(oa.json_filename || "已导入")}` : " ｜ 尚未导入 OAuth JSON"}
      </div>
      ${buildDropZone("oauth_json", "将 Google Cloud OAuth 客户端 credentials.json 拖入此处，或点击选择 JSON 文件", "oauth_pick_json")}
      <div style="display:flex;flex-wrap:wrap;gap:8px;">
        <button type="button" class="btn btn-primary" onclick="sendAction('oauth_authorize')">打开浏览器登录授权 Google 账号</button>
        <button type="button" class="btn" onclick="sendAction('oauth_pick_json')">选择 JSON 凭证文件</button>
        <button type="button" class="btn btn-ghost" onclick="sendAction('oauth_logout')">退出当前账号</button>
        <button type="button" class="btn btn-ghost" onclick="sendAction('oauth_clear')">清除全部配置</button>
      </div>
    `;
  }

  // 3) API Key Pool Batch Test Modal
  window.openKeyTestModal = function () {
    keyTestState = { running: true, total: 0, done: 0, pct: 0, model: "", items: [], summary: "正在准备并发检测密钥池...", prunable_count: 0 };
    showDialogHtml("keytest", `
      <div class="modal-hdr">
        <h1 id="modalTitle" class="modal-title">API 密钥池批量并发可用性检测</h1>
        <button type="button" class="btn btn-sm" onclick="closeModal()">关闭</button>
      </div>
      <div class="modal-body" id="keyTestModalBody"></div>
      <div class="modal-foot">
        <button id="pruneKeysBtn" type="button" class="btn btn-secondary hidden" onclick="sendAction('web_prune_failed_keys'); closeModal();">一键剔除永久失效 Key</button>
        <button type="button" class="btn btn-primary" autofocus onclick="closeModal()">关闭</button>
      </div>
    `, 680);
    renderKeyTestModalBody();
    window.sendAction("web_test_all_keys");
  };

  function renderKeyTestModalBody() {
    const box = document.getElementById("keyTestModalBody");
    if (!box) return;
    const rows = keyTestState.items.map((it, i) => {
      const cls = it.level === "ok" ? "net-ok" : (it.level === "warn" ? "net-warn" : "net-err");
      return `<tr>
        <td>${i + 1}</td>
        <td style="font-family:var(--font-mono);">${esc(it.masked)}</td>
        <td><span class="net-pill ${cls}" style="padding:2px 8px;">${esc(it.badge)}</span></td>
        <td title="${esc(it.detail)}">${esc(it.detail)}</td>
      </tr>`;
    }).join("");
    box.innerHTML = `
      <div class="prog-meta">
        <span class="prog-stage">${esc(keyTestState.summary)}</span>
        <span class="prog-pct">${keyTestState.done} / ${keyTestState.total} (${keyTestState.pct}%)</span>
      </div>
      <progress class="prog-bar ${!keyTestState.running && keyTestState.pct >= 100 ? "done" : ""}" max="100" value="${keyTestState.pct}"></progress>
      <div class="table-wrap" style="max-height:300px;margin-top:6px;">
        <table class="data-table">
          <thead><tr><th>#</th><th>密钥掩码</th><th>检测结论</th><th>返回详情</th></tr></thead>
          <tbody>${rows || '<tr><td colspan="4" class="table-empty">正在并发请求验证各密钥节点...</td></tr>'}</tbody>
        </table>
      </div>
    `;
    const pruneBtn = document.getElementById("pruneKeysBtn");
    if (pruneBtn) {
      if (!keyTestState.running && keyTestState.prunable_count > 0) {
        pruneBtn.textContent = `一键剔除永久失效 Key (${keyTestState.prunable_count} 个)`;
        pruneBtn.classList.remove("hidden");
      } else {
        pruneBtn.classList.add("hidden");
      }
    }
  }

  // 更新说明：内容来自 更新说明.md，由 web_ui_bundle.assemble_html 填入，不联网也能看
  const RELEASE_NOTES = "__RELEASE_NOTES__";

  function releaseNotesHtml() {
    const sections = RELEASE_NOTES.split(/^## /m).map((s) => s.trim()).filter(Boolean);
    return sections.map((s) => {
      const lines = s.split("\n").map((l) => l.trim()).filter(Boolean);
      const ver = lines.shift();
      const cur = ver === `v${S.version}` ? "（当前版本）" : "";
      const items = lines.map((l) => `<li style="margin:4px 0;">${esc(l.replace(/^- /, ""))}</li>`).join("");
      return `<div style="margin-bottom:14px;"><div style="font-weight:700;color:var(--primary);">${esc(ver)}${cur}</div>
        <ul style="margin:4px 0 0;padding-left:20px;line-height:1.6;">${items}</ul></div>`;
    }).join("") || "暂无更新说明。";
  }

  window.openReleaseNotes = function () {
    showDialogHtml("release_notes", `
      <div class="modal-hdr">
        <h1 id="modalTitle" class="modal-title">更新说明</h1>
        <button type="button" class="btn btn-sm" onclick="closeModal()">关闭</button>
      </div>
      <div class="modal-body selectable-log" style="max-height:60vh;overflow:auto;">${releaseNotesHtml()}</div>
      <div class="modal-foot">
        <button type="button" class="btn" autofocus onclick="closeModal()">关闭</button>
      </div>
    `, 640);
  };

  // 4) Software Update & Ed25519 Signature Verification Modal
  window.openUpdateModal = function () {
    updateModalState = { phase: "checking", pct: 0, message: "正在连接谷歌云端检查最新版本...", error: "" };
    showDialogHtml("update", `
      <div class="modal-hdr">
        <h1 id="modalTitle" class="modal-title" style="display:flex;align-items:center;gap:8px;">
          <img src="../app_logo.svg" width="24" height="24" alt="" />
          <span>软件在线更新</span>
        </h1>
        <button type="button" class="btn btn-sm" onclick="closeModal()">关闭</button>
      </div>
      <div class="modal-body" id="updateModalBody"></div>
      <div class="modal-foot">
        <button id="applyUpdateBtn" type="button" class="btn btn-primary hidden" onclick="sendAction('web_apply_update')">立即更新并重启</button>
        <button type="button" class="btn" autofocus onclick="closeModal()">关闭</button>
      </div>
    `, 600);
    renderUpdateModalBody();
    window.sendAction("web_check_update");
  };

  function renderUpdateModalBody() {
    const box = document.getElementById("updateModalBody");
    const applyBtn = document.getElementById("applyUpdateBtn");
    if (!box) return;
    const info = S.update_info;
    let statusHtml = "";
    if (updateModalState.phase === "checking") {
      statusHtml = `<div class="summary-bar" style="margin-top:0;">正在检查更新（当前版本 v${esc(S.version)}）...</div>
        <progress class="prog-bar" max="100"></progress>`;
      if (applyBtn) applyBtn.classList.add("hidden");
    } else if (updateModalState.phase === "downloading") {
      statusHtml = `<div class="prog-meta"><span class="prog-stage">${esc(updateModalState.message)}</span><span class="prog-pct">${updateModalState.pct}%</span></div>
        <progress class="prog-bar" max="100" value="${updateModalState.pct}"></progress>`;
      if (applyBtn) applyBtn.disabled = true;
    } else if (updateModalState.phase === "error") {
      statusHtml = `<div style="background:var(--err-bg);color:var(--err);padding:10px 12px;border-radius:8px;font-weight:600;">更新异常：${esc(updateModalState.error)}</div>`;
      if (applyBtn) applyBtn.disabled = false;
    } else if (updateModalState.phase === "staged") {
      statusHtml = `<div style="background:var(--ok-bg);color:var(--ok);padding:10px 12px;border-radius:8px;font-weight:600;">${esc(updateModalState.message)}</div>`;
      if (applyBtn) applyBtn.classList.add("hidden");
    } else if (info && info.has_update) {
      statusHtml = `<div class="summary-bar" style="margin-top:0;">发现新版本 <strong>v${esc(info.latest_version)}</strong>（当前版本 v${esc(S.version)}）｜ 更新包签名校验通过</div>
        <div class="log-box selectable-log" style="max-height:240px;white-space:pre-wrap;">${esc(info.release_notes || "包含功能优化与稳定性改进。")}</div>`;
      if (applyBtn) {
        applyBtn.disabled = false;
        applyBtn.classList.toggle("hidden", !!info.needs_full_install);
      }
    } else {
      statusHtml = `<div style="background:var(--ok-bg);color:var(--ok);padding:12px 14px;border-radius:9px;font-weight:600;">当前已是最新版本（v${esc(S.version)}），无需更新。</div>`;
      if (applyBtn) applyBtn.classList.add("hidden");
    }
    box.innerHTML = statusHtml;
  }

  // ---------------- Table Row Drag Reordering (分part列表鼠标拖动排序) ----------------
  function clearRowDropMarks(tbody) {
    (tbody || document).querySelectorAll("tr.row-drop-before, tr.row-drop-after, tr.row-dragging").forEach((r) => {
      r.classList.remove("row-drop-before", "row-drop-after");
    });
  }

  function bindRowReorder(tbl, tid, reorderCmd) {
    const tbody = tbl.querySelector("tbody");
    if (!tbody) return;
    tbody.querySelectorAll("tr[data-row-idx]").forEach((tr) => {
      tr.addEventListener("dragstart", (ev) => {
        const idx = Number(tr.getAttribute("data-row-idx"));
        let set = tableSelections[tid] || new Set();
        if (!set.has(idx)) {
          set = new Set([idx]);
          tableSelections[tid] = set;
          applyRowSelectionClasses(tid);
        }
        const indices = Array.from(set).sort((a, b) => a - b);
        rowDrag = { tid: tid, cmd: reorderCmd, indices: indices, target: -1 };
        tbody.querySelectorAll("tr[data-row-idx]").forEach((r) => {
          r.classList.toggle("row-dragging", set.has(Number(r.getAttribute("data-row-idx"))));
        });
        if (ev.dataTransfer) {
          ev.dataTransfer.effectAllowed = "move";
          try { ev.dataTransfer.setData("text/x-row-reorder", String(idx)); } catch (_e) { /* ignore */ }
        }
      });
      tr.addEventListener("dragover", (ev) => {
        if (!rowDrag || rowDrag.tid !== tid) return;
        ev.preventDefault();
        if (ev.dataTransfer) ev.dataTransfer.dropEffect = "move";
        const rect = tr.getBoundingClientRect();
        const idx = Number(tr.getAttribute("data-row-idx"));
        const after = ev.clientY > rect.top + rect.height / 2;
        const target = after ? idx + 1 : idx;
        if (rowDrag.target !== target) {
          rowDrag.target = target;
          clearRowDropMarks(tbody);
          tr.classList.add(after ? "row-drop-after" : "row-drop-before");
        }
      });
      tr.addEventListener("drop", (ev) => {
        if (!rowDrag || rowDrag.tid !== tid) return;
        ev.preventDefault();
        ev.stopPropagation();
        const info = rowDrag;
        rowDrag = null;
        clearRowDropMarks(tbody);
        tbody.querySelectorAll("tr.row-dragging").forEach((r) => r.classList.remove("row-dragging"));
        const target = info.target;
        if (target < 0) return;
        const n = info.indices.length;
        const first = info.indices[0];
        const contiguous = info.indices[n - 1] - first === n - 1;
        if (contiguous && target >= first && target <= first + n) return;  // dropped onto itself
        const adj = target - info.indices.filter((i) => i < target).length;
        tableSelections[tid] = new Set(info.indices.map((_v, k) => adj + k));
        window.sendAction(info.cmd, { indices: info.indices, target: target });
      });
      tr.addEventListener("dragend", () => {
        rowDrag = null;
        clearRowDropMarks(tbody);
        tbody.querySelectorAll("tr.row-dragging").forEach((r) => r.classList.remove("row-dragging"));
      });
    });
  }

  // ---------------- Non-Blocking Corner Toasts ----------------
  function ensureToastHost() {
    let host = document.getElementById("toastHost");
    if (!host) {
      host = document.createElement("div");
      host.id = "toastHost";
      host.className = "toast-host";
      host.setAttribute("role", "status");
      host.setAttribute("aria-live", "polite");
      document.body.appendChild(host);
    }
    return host;
  }

  function showToast(level, title, message, opts) {
    const o = opts || {};
    const host = ensureToastHost();
    let el = o.id ? document.getElementById(o.id) : null;
    if (!el) {
      el = document.createElement("div");
      if (o.id) el.id = o.id;
      host.appendChild(el);
    }
    const lines = String(message || "").split(/\r?\n/).filter((x) => x.trim());
    const shown = lines.slice(0, 4);
    const more = lines.length > 4 ? `<div class="toast-more">…其余 ${lines.length - 4} 行详见下方「实时处理日志」</div>` : "";
    el.className = `toast toast-${level || "info"}`;
    el.innerHTML = `<div class="toast-hdr"><span class="toast-dot"></span><span class="toast-title">${esc(title || "提示")}</span>
      <button type="button" class="toast-x" aria-label="关闭提示">×</button></div>
      ${shown.length ? `<div class="toast-body">${shown.map((ln) => `<div>${esc(ln)}</div>`).join("")}</div>` : ""}${more}`;
    const close = () => {
      el.classList.add("toast-out");
      setTimeout(() => { if (el.parentNode) el.parentNode.removeChild(el); }, 220);
    };
    el.querySelector(".toast-x").addEventListener("click", close);
    if (el._toastTimer) clearTimeout(el._toastTimer);
    const ms = o.timeout == null ? 5200 : o.timeout;
    if (ms > 0) el._toastTimer = setTimeout(close, ms);
    while (host.children.length > 4) host.removeChild(host.firstChild);
    return el;
  }

  // ---------------- Global HTML5 File Drag-and-Drop (拖放引导 + 加载反馈) ----------------
  function resolveDropZoneEl(target) {
    return target && target.closest ? target.closest("[data-drop-zone]") : null;
  }

  function dropLabelFor(el) {
    if (!el) return "当前页面（智能识别归位）";
    const explicit = el.getAttribute("data-drop-label");
    if (explicit) return explicit;
    if (el.classList.contains("nav-item")) return `「${(el.textContent || "").trim()}」页面（自动切换并智能识别）`;
    const card = el.closest(".card");
    const cardTitleEl = card ? card.querySelector(".card-title") : null;
    const cardTitle = cardTitleEl ? (cardTitleEl.childNodes[0] ? String(cardTitleEl.childNodes[0].textContent || "") : String(cardTitleEl.textContent || "")).trim().replace(/^\d+\.\s*/, "") : "";
    if (el.tagName === "TEXTAREA") {
      const ph = (el.getAttribute("placeholder") || "").trim();
      const shortPh = ph.split(/[，,。\n]/)[0].replace(/^(?:请)?(?:输入|粘贴|拖入|每行)/, "").trim().slice(0, 22);
      return shortPh ? `${shortPh}（文本框）` : (cardTitle ? `${cardTitle}（文本框）` : "文本列表框");
    }
    if (el.classList.contains("table-wrap")) return cardTitle ? `${cardTitle}` : "文件列表";
    if (el.tagName === "INPUT") {
      const ph = el.getAttribute("placeholder") || "";
      return ph ? ph.replace(/[.。…]+$/, "").slice(0, 26) : "该输入框";
    }
    return cardTitle ? `${cardTitle}（智能识别）` : "当前页面（智能识别归位）";
  }

  // Widen the effective drop area: every config card that owns a smart drop banner also accepts drops
  // anywhere on its blank surface (specific rows/inputs inside still win because `closest()` is innermost-first).
  function enhanceDropTargets(vp) {
    vp.querySelectorAll(".card").forEach((card) => {
      if (card.hasAttribute("data-drop-zone")) return;
      const smart = card.querySelector(".drop-zone[data-drop-zone]");
      if (!smart) return;
      card.setAttribute("data-drop-zone", smart.getAttribute("data-drop-zone"));
      card.setAttribute("data-drop-card", "1");
      const t = card.querySelector(".card-title");
      const tt = t ? (t.childNodes[0] ? String(t.childNodes[0].textContent || "") : String(t.textContent || "")).trim().replace(/^\d+\.\s*/, "") : "";
      card.setAttribute("data-drop-label", tt ? `${tt}（智能识别归位）` : "本卡片智能识别区");
    });
  }

  let activeDropEl = null;
  let dndActive = false;
  let dndIdleTimer = null;

  function ensureDndTip() {
    let tip = document.getElementById("dndTip");
    if (!tip) {
      tip = document.createElement("div");
      tip.id = "dndTip";
      tip.className = "dnd-tip hidden";
      document.body.appendChild(tip);
    }
    return tip;
  }

  function clearDropHighlight() {
    if (activeDropEl) {
      activeDropEl.classList.remove("drop-hover", "drop-hover-row", "drop-hover-card");
      activeDropEl = null;
    }
  }

  function endFileDragUi() {
    dndActive = false;
    clearDropHighlight();
    document.body.classList.remove("dnd-active");
    const tip = document.getElementById("dndTip");
    if (tip) tip.classList.add("hidden");
    if (dndIdleTimer) { clearTimeout(dndIdleTimer); dndIdleTimer = null; }
  }

  function isFileDrag(e) {
    const dt = e.dataTransfer;
    if (!dt) return false;
    const types = Array.from(dt.types || []);
    return types.indexOf("Files") >= 0 || types.indexOf("application/x-moz-file") >= 0;
  }

  function setDropHighlight(zEl) {
    if (zEl === activeDropEl) return;
    clearDropHighlight();
    if (!zEl) return;
    activeDropEl = zEl;
    if (zEl.classList.contains("drop-zone") || zEl.classList.contains("nav-item")) zEl.classList.add("drop-hover");
    else if (zEl.getAttribute("data-drop-card") === "1") zEl.classList.add("drop-hover-card");
    else zEl.classList.add("drop-hover-row");
  }

  function positionDndTip(e, label, hasZone) {
    const tip = ensureDndTip();
    tip.innerHTML = `<span class="dnd-tip-ico">${ICONS.upload}</span><span>松手即可加载到：<strong>${esc(label)}</strong></span>`;
    tip.classList.toggle("dnd-tip-fallback", !hasZone);
    tip.classList.remove("hidden");
    const pad = 16;
    const w = tip.offsetWidth || 260;
    const h = tip.offsetHeight || 34;
    let x = e.clientX + pad;
    let y = e.clientY + pad;
    if (x + w > window.innerWidth - 8) x = Math.max(8, e.clientX - w - pad);
    if (y + h > window.innerHeight - 8) y = Math.max(8, e.clientY - h - pad);
    tip.style.transform = `translate(${Math.round(x)}px, ${Math.round(y)}px)`;
  }

  function flashDropTarget(el) {
    if (!el) return;
    el.classList.remove("drop-flash");
    void el.offsetWidth;
    el.classList.add("drop-flash");
    setTimeout(() => el.classList.remove("drop-flash"), 1500);
  }

  function showDropBadge(zone, text, ok) {
    const vp = document.getElementById("pageViewport");
    if (!vp || !zone) return;
    const row = vp.querySelector(`.form-row[data-drop-zone="${zone}"]`)
      || vp.querySelector(`.drop-zone[data-drop-zone="${zone}"]`)
      || vp.querySelector(`textarea[data-drop-zone="${zone}"]`);
    if (!row) return;
    const isTa = row.tagName === "TEXTAREA";
    const host = isTa ? (row.parentElement || row) : row;
    let badge = host.querySelector(`:scope > .drop-badge[data-badge-zone="${zone}"]`) || host.querySelector(":scope > .drop-badge");
    if (!badge) {
      badge = document.createElement("div");
      badge.className = "drop-badge";
      badge.setAttribute("data-badge-zone", zone);
      if (isTa && row.nextSibling) host.insertBefore(badge, row.nextSibling);
      else host.appendChild(badge);
    }
    badge.classList.toggle("drop-badge-err", !ok);
    badge.textContent = (ok ? "✓ 已加载：" : "⚠ 未加载：") + text;
    badge.title = text;
    if (badge._t) clearTimeout(badge._t);
    badge._t = setTimeout(() => { if (badge.parentNode) badge.parentNode.removeChild(badge); }, 12000);
  }

  // Capture phase on `document` guarantees we see (and cancel) every file drag BEFORE native <input>/<textarea>
  // editing logic, whether or not the caret/focus is currently inside a text box.
  document.addEventListener("dragenter", (e) => {
    if (rowDrag || !isFileDrag(e)) return;
    e.preventDefault();
    if (!dndActive) {
      dndActive = true;
      document.body.classList.add("dnd-active");
    }
  }, true);

  document.addEventListener("dragover", (e) => {
    if (rowDrag) return;
    e.preventDefault();
    if (!isFileDrag(e)) {
      if (e.dataTransfer) e.dataTransfer.dropEffect = "none";
      return;
    }
    if (e.dataTransfer) e.dataTransfer.dropEffect = "copy";
    if (!dndActive) {
      dndActive = true;
      document.body.classList.add("dnd-active");
    }
    const zEl = resolveDropZoneEl(e.target);
    setDropHighlight(zEl);
    positionDndTip(e, dropLabelFor(zEl), Boolean(zEl));
    if (dndIdleTimer) clearTimeout(dndIdleTimer);
    dndIdleTimer = setTimeout(endFileDragUi, 350);  // dragover fires continuously while inside the window
  }, true);

  document.addEventListener("dragleave", (e) => {
    if (rowDrag) return;
    if (!e.relatedTarget || e.relatedTarget === document.documentElement) {
      endFileDragUi();
    }
  }, true);

  document.addEventListener("dragend", () => { if (!rowDrag) endFileDragUi(); }, true);

  document.addEventListener("drop", (e) => {
    if (rowDrag) return;
    e.preventDefault();
    e.stopPropagation();
    const zEl = resolveDropZoneEl(e.target);
    const zone = zEl ? zEl.getAttribute("data-drop-zone") : "fallback";
    const label = dropLabelFor(zEl);
    endFileDragUi();
    const files = e.dataTransfer && e.dataTransfer.files;
    if (!files || !files.length) return;
    // Release focus from any text box so the newly loaded path is rendered immediately
    const ae = document.activeElement;
    if (ae && (ae.tagName === "INPUT" || ae.tagName === "TEXTAREA") && ae.closest("#pageViewport")) {
      flushPendingInputs();
      try { ae.blur(); } catch (_e) { /* ignore */ }
    }
    flashDropTarget(zEl);
    const names = Array.from(files).slice(0, 3).map((f) => f.name).join("、") + (files.length > 3 ? ` 等 ${files.length} 项` : "");
    showToast("info", `正在加载到：${label}`, names, { id: "dropToast", timeout: 6000 });
    postDropToHost(zone, files, label);
  }, true);

  function handleDropFeedback(msg) {
    const ok = Boolean(msg.ok);
    const label = msg.label || "当前页面";
    if (ok) {
      const items = (msg.items || []).slice(0, 3);
      showToast("success", `已加载到：${label}`, [msg.summary || ""].concat(items.length > 1 ? items : []).join("\n"), { id: "dropToast", timeout: 6500 });
      showDropBadge(msg.zone, msg.summary || "", true);
    } else {
      showToast("warning", `拖入未成功：${label}`, msg.error || "未能读取拖入的文件。", { id: "dropToast", timeout: 9000 });
      showDropBadge(msg.zone, msg.error || "未能读取拖入的文件", false);
    }
  }

  // ---------------- Incoming Bridge Messages ----------------
  function handleBridgePayload(msg) {
    if (!msg || typeof msg !== "object") return;
    if (msg.type === "full_state") {
      if (msg.state) S = msg.state;
      if (msg.logs) LOGS = msg.logs;
      syncAll();
    } else if (msg.type === "state_sync") {
      if (msg.state) S = msg.state;
      if (msg.logs) Object.assign(LOGS, msg.logs);
      if (msg.logs_append) {
        Object.keys(msg.logs_append).forEach((k) => {
          LOGS[k] = String(LOGS[k] || "") + String(msg.logs_append[k] || "");
        });
      }
      syncAll();
    } else if (msg.type === "toast_modal") {
      showToastModal(msg.level, msg.title, msg.message);
    } else if (msg.type === "toast") {
      showToast(msg.level === "success" ? "success" : (msg.level || "info"), msg.title, msg.message, { timeout: 7000 });
    } else if (msg.type === "drop_feedback") {
      handleDropFeedback(msg);
    } else if (msg.type === "key_test_event") {
      if (msg.phase === "start") {
        keyTestState.running = true;
        keyTestState.total = msg.total || 0;
        keyTestState.done = 0;
        keyTestState.pct = 0;
        keyTestState.items = [];
        keyTestState.summary = `正在并发检测 ${msg.total || 0} 个 API Key（模型：${msg.model || ""}）...`;
      } else if (msg.phase === "item") {
        keyTestState.done = msg.done || 0;
        keyTestState.total = msg.total || keyTestState.total;
        keyTestState.pct = msg.pct || 0;
        keyTestState.items.push({ masked: msg.masked, badge: msg.badge, level: msg.level, detail: msg.detail });
      } else if (msg.phase === "done") {
        keyTestState.running = false;
        keyTestState.pct = 100;
        keyTestState.summary = msg.summary || "检测完成";
        keyTestState.prunable_count = msg.prunable_count || 0;
      }
      if (activeModalKind === "keytest") renderKeyTestModalBody();
    } else if (msg.type === "update_event") {
      if (msg.phase === "checking") {
        updateModalState.phase = "checking";
      } else if (msg.phase === "checked") {
        S.update_info = msg.info;
        updateModalState.phase = "checked";
        patchShellHeader();
      } else if (msg.phase === "downloading") {
        updateModalState.phase = "downloading";
        updateModalState.pct = msg.pct || 0;
        updateModalState.message = msg.message || "正在下载更新包...";
      } else if (msg.phase === "staged") {
        updateModalState.phase = "staged";
        updateModalState.message = msg.message || "已准备就绪";
      } else if (msg.phase === "error") {
        updateModalState.phase = "error";
        updateModalState.error = msg.error || "未知错误";
      }
      if (activeModalKind === "update") renderUpdateModalBody();
    }
  }

  window.__receiveHostMessage = handleBridgePayload;

  // Native macOS WKWebView drag-and-drop bridge (reuses exact highlight/tooltip/flash behavior)
  window.__macNativeDrag = {
    hover(x, y) {
      if (rowDrag) return;
      if (!dndActive) {
        dndActive = true;
        document.body.classList.add("dnd-active");
      }
      const target = document.elementFromPoint(x, y);
      const zEl = resolveDropZoneEl(target);
      setDropHighlight(zEl);
      positionDndTip({ clientX: x, clientY: y }, dropLabelFor(zEl), Boolean(zEl));
    },
    leave() {
      if (!rowDrag) endFileDragUi();
    },
    drop(x, y, fileNames) {
      if (rowDrag) return { zone: "fallback", label: "" };
      const target = document.elementFromPoint(x, y);
      const zEl = resolveDropZoneEl(target);
      const zone = zEl ? zEl.getAttribute("data-drop-zone") : "fallback";
      const label = dropLabelFor(zEl);
      endFileDragUi();
      const ae = document.activeElement;
      if (ae && (ae.tagName === "INPUT" || ae.tagName === "TEXTAREA") && ae.closest("#pageViewport")) {
        flushPendingInputs();
        try { ae.blur(); } catch (_e) { /* ignore */ }
      }
      flashDropTarget(zEl);
      const names = Array.isArray(fileNames) ? fileNames : [];
      if (names.length) {
        const preview = names.slice(0, 3).join("、") + (names.length > 3 ? ` 等 ${names.length} 项` : "");
        showToast("info", `正在加载到：${label}`, preview, { id: "dropToast", timeout: 6000 });
      }
      return { zone, label };
    },
  };

  if (window.chrome && window.chrome.webview) {
    window.chrome.webview.addEventListener("message", (ev) => {
      handleBridgePayload(ev.data);
    });
  }

  document.addEventListener("DOMContentLoaded", () => {
    syncAll();
    postHost({ type: "ui_ready" });
  });
})();
