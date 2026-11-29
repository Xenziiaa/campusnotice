/* ============================================================
   CampusNotice · 前端逻辑
   纯原生 JS，无构建步骤。所有 AI 结果均来自服务端 /api/analyze，
   前端不持有 API Key，也不存在任何"假数据"分支。
   ============================================================ */
(function () {
  "use strict";

  const MAX_CHARS = 20000;
  const SOFT_LIMIT = 12000;
  const MIN_CHARS = 20;
  const HISTORY_KEY = "campusnotice.history.v1";
  const DRAFT_KEY = "campusnotice.draft.v1";
  const HISTORY_MAX = 20;

  const EXAMPLE_NOTICE = [
    "【示例·模拟数据】本文为产品演示用模拟通知，非真实校内文件。",
    "",
    "关于开展 2026 年“星火计划”大学生创新实践项目申报的通知",
    "",
    "各学院、各位同学：",
    "为进一步提升本科生创新实践能力，学校决定开展 2026 年“星火计划”大学生创新实践项目申报工作。现将有关事项通知如下：",
    "",
    "一、申报对象",
    "全日制在校本科生（含专升本），以团队形式申报，每队 3—5 人，须有 1 名指导教师。2026 级新生可参与项目，但不得担任项目负责人。",
    "",
    "二、申报条件",
    "1. 项目负责人上一学年综合素质测评排名须位于本专业前 50%；",
    "2. 每人限报 1 项，已立项但未结题的项目负责人不得申报；",
    "3. 项目须有明确的实践地点或合作单位。",
    "",
    "三、时间安排",
    "1. 申报材料提交：11 月 10 日—11 月 24 日 17:00，逾期不再受理；",
    "2. 学院初审：11 月 25 日—11 月 28 日；",
    "3. 校级评审及答辩：12 月 5 日（具体安排另行通知）；",
    "4. 立项结果公示：12 月中旬。",
    "",
    "四、材料要求",
    "1.《“星火计划”项目申报书》一式两份（电子版 + 纸质版）；",
    "2. 项目负责人学生证复印件；",
    "3. 指导教师签字的指导承诺书；",
    "4. 项目预算表（总预算不超过 5000 元）。",
    "",
    "五、申报流程",
    "1. 登录“学生事务大厅”—“创新实践”模块在线填报；",
    "2. 导出申报书，经指导教师签字后交至学院教科办（行政楼 305）；",
    "3. 学院汇总后统一报送校团委。",
    "",
    "六、其他",
    "项目结题须提交结题报告及成果佐证材料。联系人：校团委张老师，电话 0571-8888XXXX。",
    "说明：本通知未明确校级答辩地点，请关注后续通知。"
  ].join("\n");

  const $ = (id) => document.getElementById(id);

  const el = {
    input: $("noticeInput"),
    charCount: $("charCount"),
    btnAnalyze: $("btnAnalyze"),
    analyzeLabel: $("analyzeLabel"),
    btnClear: $("btnClear"),
    btnExample: $("btnExample"),
    inputHint: $("inputHint"),
    configBanner: $("configBanner"),

    statusChip: $("statusChip"),
    statusText: $("statusText"),

    stateEmpty: $("stateEmpty"),
    stateLoading: $("stateLoading"),
    stateError: $("stateError"),
    loadingText: $("loadingText"),
    loadingElapsed: $("loadingElapsed"),
    errTitle: $("errTitle"),
    errMessage: $("errMessage"),
    errAdvice: $("errAdvice"),
    errDetail: $("errDetail"),
    errDetailWrap: $("errDetailWrap"),
    btnRetry: $("btnRetry"),

    resultRoot: $("resultRoot"),
    rTitle: $("rTitle"),
    rSummary: $("rSummary"),
    rMeta: $("rMeta"),
    cTarget: $("cTarget"),
    cRequirements: $("cRequirements"),
    cDeadlines: $("cDeadlines"),
    cMaterials: $("cMaterials"),
    cSteps: $("cSteps"),
    cTasks: $("cTasks"),
    taskProgress: $("taskProgress"),
    cWarnings: $("cWarnings"),

    btnCopy: $("btnCopy"),
    btnExportMd: $("btnExportMd"),
    btnExportTxt: $("btnExportTxt"),

    btnHistory: $("btnHistory"),
    historyCount: $("historyCount"),
    historyModal: $("historyModal"),
    historyBody: $("historyBody"),
    btnCloseHistory: $("btnCloseHistory"),
    btnClearHistory: $("btnClearHistory"),

    toastRoot: $("toastRoot")
  };

  const state = {
    loading: false,
    current: null,      // { id, ts, data, meta }
    history: [],
    health: null,
    elapsedTimer: null,
    rotateTimer: null
  };

  /* ------------------------------------------------ 小工具 */
  function escapeHtml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  }

  function uid() {
    return Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
  }

  function pad(n) { return n < 10 ? "0" + n : "" + n; }

  function fmtTime(ts) {
    const d = new Date(ts);
    return d.getFullYear() + "-" + pad(d.getMonth() + 1) + "-" + pad(d.getDate()) +
           " " + pad(d.getHours()) + ":" + pad(d.getMinutes());
  }

  function fmtFileStamp(ts) {
    const d = new Date(ts || Date.now());
    return d.getFullYear() + pad(d.getMonth() + 1) + pad(d.getDate()) + "-" + pad(d.getHours()) + pad(d.getMinutes());
  }

  function toast(message, kind) {
    const node = document.createElement("div");
    node.className = "toast" + (kind ? " " + kind : "");
    const icon = kind === "ok" ? "i-check" : kind === "err" ? "i-warn" : "i-spark";
    node.innerHTML = '<svg class="ic"><use href="#' + icon + '"/></svg><span>' +
      escapeHtml(message) + "</span>";
    el.toastRoot.appendChild(node);
    setTimeout(() => {
      node.style.transition = "opacity .25s ease, transform .25s ease";
      node.style.opacity = "0";
      node.style.transform = "translateY(6px)";
      setTimeout(() => node.remove(), 260);
    }, kind === "err" ? 3600 : 2200);
  }

  /* ------------------------------------------------ 视图切换 */
  function showState(name) {
    el.stateEmpty.classList.toggle("hidden", name !== "empty");
    el.stateLoading.classList.toggle("hidden", name !== "loading");
    el.stateError.classList.toggle("hidden", name !== "error");
    el.resultRoot.classList.toggle("hidden", name !== "result");
  }

  function setLoading(on) {
    state.loading = on;
    el.btnAnalyze.disabled = on;
    el.btnAnalyze.classList.toggle("loading", on);
    el.analyzeLabel.textContent = on ? "分析中…" : "开始智能分析";
    el.btnClear.disabled = on;
    el.btnExample.disabled = on;
  }

  function showInputHint(msg) {
    if (!msg) {
      el.inputHint.classList.add("hidden");
      el.inputHint.textContent = "";
      return;
    }
    el.inputHint.textContent = msg;
    el.inputHint.classList.remove("hidden");
  }

  /* ------------------------------------------------ 字符计数 */
  function updateCounter() {
    const n = el.input.value.length;
    el.charCount.textContent = n.toLocaleString("zh-CN") + " 字";
    el.charCount.classList.toggle("over", n > MAX_CHARS);
    el.charCount.classList.toggle("near", n > SOFT_LIMIT && n <= MAX_CHARS);
    if (n === 0) showInputHint("");
  }

  /* ------------------------------------------------ 草稿持久化 */
  function saveDraft() {
    try { localStorage.setItem(DRAFT_KEY, el.input.value); } catch (e) { /* 忽略：隐私模式 */ }
  }
  function restoreDraft() {
    try {
      const v = localStorage.getItem(DRAFT_KEY);
      if (v) el.input.value = v;
    } catch (e) { /* 忽略 */ }
  }

  /* ------------------------------------------------ 健康检查 */
  async function checkHealth() {
    try {
      const res = await fetch("/api/health", { cache: "no-store" });
      if (!res.ok) throw new Error("HTTP " + res.status);
      const data = await res.json();
      state.health = data;
      if (data.configured) {
        el.statusChip.className = "chip chip-ok";
        el.statusText.textContent = "已连接 DeepSeek · " + data.model;
        el.configBanner.classList.add("hidden");
      } else {
        el.statusChip.className = "chip chip-warn";
        el.statusText.textContent = "未配置 API Key";
        el.configBanner.classList.remove("hidden");
      }
    } catch (err) {
      el.statusChip.className = "chip chip-err";
      el.statusText.textContent = "服务未连接";
      el.configBanner.classList.add("hidden");
    }
  }

  /* ------------------------------------------------ 分析 */
  function validate(text) {
    if (!text) return { code: "EMPTY_INPUT", message: "请先粘贴一份校园通知，再点击开始分析。" };
    if (text.length < MIN_CHARS) {
      return { code: "TOO_SHORT", message: "内容太短（" + text.length + " 字），至少需要 " + MIN_CHARS + " 字。请粘贴完整的通知原文。" };
    }
    if (text.length > MAX_CHARS) {
      return { code: "TOO_LONG", message: "内容过长（" + text.length.toLocaleString("zh-CN") + " 字），单次最多 " + MAX_CHARS.toLocaleString("zh-CN") + " 字。请分段分析。" };
    }
    return null;
  }

  async function analyze() {
    if (state.loading) return;               // 防重复提交
    const text = el.input.value.trim();
    showInputHint("");

    const bad = validate(text);
    if (bad) {
      showInputHint(bad.message);
      el.input.focus();
      return;
    }

    if (state.health && state.health.configured === false) {
      renderError({
        code: "NO_KEY",
        message: "服务端没有读取到 DEEPSEEK_API_KEY，无法进行真实 AI 分析。",
        detail: ""
      });
      return;
    }

    setLoading(true);
    showState("loading");
    startLoadingTimers();
    saveDraft();

    const startedAt = Date.now();
    try {
      const res = await fetch("/api/analyze", {
        method: "POST",
        headers: { "Content-Type": "application/json" },
        body: JSON.stringify({ text: text })
      });

      let payload = null;
      try { payload = await res.json(); } catch (e) { payload = null; }

      if (!res.ok || !payload || payload.ok !== true) {
        const err = (payload && payload.error) || {};
        renderError({
          code: err.code || "HTTP_" + res.status,
          message: err.message || ("请求失败（HTTP " + res.status + "）"),
          detail: err.detail || ""
        });
        return;
      }

      const record = {
        id: uid(),
        ts: Date.now(),
        data: payload.data,
        meta: payload.meta || {}
      };
      state.current = record;
      renderResult(record);
      pushHistory(record);
      showState("result");
      toast("分析完成", "ok");
      const secs = ((Date.now() - startedAt) / 1000).toFixed(1);
      console.log("[CampusNotice] 分析耗时 " + secs + "s");
    } catch (err) {
      const isNetwork = err instanceof TypeError || /Failed to fetch|NetworkError/i.test(String(err));
      renderError({
        code: isNetwork ? "NETWORK" : "CLIENT_ERROR",
        message: isNetwork
          ? "无法连接到本地服务。请确认运行 python3 server.py 的终端窗口没有被关闭。"
          : "前端发生未知错误：" + (err && err.message ? err.message : String(err)),
        detail: ""
      });
    } finally {
      stopLoadingTimers();
      setLoading(false);
    }
  }

  function startLoadingTimers() {
    const start = Date.now();
    const hints = [
      "正在请求 DeepSeek 分析通知…",
      "仍在等待模型返回，较长的通知可能需要 30 秒…",
      "模型正在整理时间节点与材料清单…"
    ];
    let i = 0;
    el.loadingText.textContent = hints[0];
    el.loadingElapsed.textContent = "0.0";
    state.elapsedTimer = setInterval(() => {
      el.loadingElapsed.textContent = ((Date.now() - start) / 1000).toFixed(1);
    }, 100);
    state.rotateTimer = setInterval(() => {
      i = (i + 1) % hints.length;
      el.loadingText.textContent = hints[i];
    }, 6000);
  }

  function stopLoadingTimers() {
    if (state.elapsedTimer) clearInterval(state.elapsedTimer);
    if (state.rotateTimer) clearInterval(state.rotateTimer);
    state.elapsedTimer = null;
    state.rotateTimer = null;
  }

  /* ------------------------------------------------ 错误渲染 */
  const ADVICE = {
    NO_KEY: "配置方法：在项目目录创建 .env 文件，写入 DEEPSEEK_API_KEY=你的密钥，然后重启服务（Ctrl+C 后重新执行 python3 server.py）。本页不会展示任何模拟结果。",
    UPSTREAM_AUTH: "请检查 .env 中的 API Key 是否复制完整、是否已过期。可运行 python3 server.py --check 单独验证密钥。",
    UPSTREAM_BALANCE: "登录 DeepSeek 开放平台为账户充值后重试。",
    UPSTREAM_RATE_LIMIT: "稍等 30—60 秒再试，或避开高峰时段。",
    UPSTREAM_TIMEOUT: "网络较慢或通知过长。可以先把通知拆成两段分别分析。",
    NETWORK: "检查本机网络连接与代理设置；确认终端里的服务仍在运行。",
    BAD_JSON: "模型这次没有按结构返回。点“重试”通常即可解决；连续出现可换用更短的原文片段。",
    TOO_LONG: "把通知拆成两段（例如“报名部分”和“材料部分”）分别分析。",
    TOO_SHORT: "请粘贴完整通知，而不是标题。",
    EMPTY_INPUT: "请先粘贴通知原文。"
  };

  function renderError(err) {
    el.errTitle.textContent = errTitleOf(err.code);
    el.errMessage.textContent = err.message || "未知错误";
    const advice = ADVICE[err.code] || "请稍后重试；若持续失败，请把“技术细节”里的内容提供给开发者。";
    el.errAdvice.textContent = advice;
    if (err.detail) {
      el.errDetail.textContent = err.detail;
      el.errDetailWrap.classList.remove("hidden");
    } else {
      el.errDetailWrap.classList.add("hidden");
      el.errDetail.textContent = "";
    }
    showState("error");
  }

  function errTitleOf(code) {
    const map = {
      NO_KEY: "尚未配置 API Key",
      UPSTREAM_AUTH: "API Key 校验失败",
      UPSTREAM_BALANCE: "账户余额不足",
      UPSTREAM_RATE_LIMIT: "请求太频繁",
      UPSTREAM_TIMEOUT: "请求超时",
      NETWORK: "无法连接服务",
      BAD_JSON: "AI 返回格式异常",
      TOO_LONG: "内容过长",
      TOO_SHORT: "内容太短",
      EMPTY_INPUT: "还没有输入内容"
    };
    return map[code] || "分析失败";
  }

  /* ------------------------------------------------ 结果渲染 */
  function renderResult(record) {
    const d = record.data || {};
    el.rTitle.textContent = d.title || "未命名通知";
    el.rSummary.textContent = d.summary || "未明确";

    el.cTarget.textContent = d.target || "未明确";

    fillList(el.cRequirements, d.requirements, "原文未明确列出报名条件");
    fillList(el.cMaterials, d.materials, "原文未明确列出所需材料");
    fillList(el.cWarnings, d.warnings, "本次未发现明显需要注意的地方");
    fillList(el.cSteps, d.steps, "原文未给出明确的操作流程");

    renderDeadlines(d.deadlines || []);
    renderTasks(d.tasks || []);

    // meta
    const m = record.meta || {};
    const bits = [];
    if (m.model) bits.push("模型 " + m.model);
    if (m.elapsed_ms) bits.push("耗时 " + (m.elapsed_ms / 1000).toFixed(1) + " 秒");
    bits.push("生成于 " + fmtTime(record.ts));
    if (m.attempts && m.attempts > 1) bits.push("已自动修复一次格式");
    if (m.usage && (m.usage.prompt_tokens || m.usage.completion_tokens)) {
      bits.push("tokens " + (m.usage.prompt_tokens || 0) + " / " + (m.usage.completion_tokens || 0));
    }
    el.rMeta.innerHTML = bits.map(function (t) { return "<span>" + escapeHtml(t) + "</span>"; }).join("");
  }

  function fillList(node, items, emptyText) {
    if (!items || !items.length) {
      node.innerHTML = '<li class="empty">' + escapeHtml(emptyText) + "</li>";
      return;
    }
    node.innerHTML = items.map(function (t) {
      return "<li>" + escapeHtml(t) + "</li>";
    }).join("");
  }

  function renderDeadlines(items) {
    if (!items.length) {
      el.cDeadlines.innerHTML = '<li><span class="deadline-event">原文未明确时间节点</span>' +
        '<span class="deadline-date tbd">未明确</span></li>';
      return;
    }
    el.cDeadlines.innerHTML = items.map(function (it) {
      const date = it.date || "未明确";
      const tbd = /未明确|待定|另行通知|不详/.test(date);
      return '<li><span class="deadline-event">' + escapeHtml(it.event || "时间节点") + "</span>" +
             '<span class="deadline-date' + (tbd ? " tbd" : "") + '">' + escapeHtml(date) + "</span></li>";
    }).join("");
  }

  function renderTasks(items) {
    if (!items.length) {
      el.cTasks.innerHTML = '<li class="empty" style="border:0;padding-left:0">未生成待办事项</li>';
      el.taskProgress.textContent = "";
      return;
    }
    el.cTasks.innerHTML = items.map(function (t, i) {
      const id = "task_" + i;
      const checked = !!t.completed;
      return '<li class="' + (checked ? "done" : "") + '">' +
        '<input type="checkbox" id="' + id + '" data-idx="' + i + '"' + (checked ? " checked" : "") + " />" +
        '<label for="' + id + '">' + escapeHtml(t.content) + "</label></li>";
    }).join("");
    updateTaskProgress();
  }

  function updateTaskProgress() {
    if (!state.current) return;
    const tasks = state.current.data.tasks || [];
    const done = tasks.filter(function (t) { return t.completed; }).length;
    el.taskProgress.textContent = done + " / " + tasks.length + " 已完成";
  }

  function onTaskToggle(ev) {
    const box = ev.target.closest('input[type="checkbox"]');
    if (!box || !state.current) return;
    const idx = Number(box.dataset.idx);
    state.current.data.tasks[idx].completed = box.checked;
    box.closest("li").classList.toggle("done", box.checked);
    updateTaskProgress();
    const rec = state.history.find(function (r) { return r.id === state.current.id; });
    if (rec) {
      rec.data = state.current.data;
      saveHistory();
    }
  }

  /* ------------------------------------------------ 文本导出 */
  function buildText(d, format) {
    const L = [];
    const md = format === "md";
    if (md) {
      L.push("# " + (d.title || "未命名通知"), "");
    } else {
      L.push(d.title || "未命名通知", "");
    }
    L.push("【摘要】", d.summary || "未明确", "");
    L.push("【适用对象】", d.target || "未明确", "");

    L.push("【报名条件】");
    (d.requirements && d.requirements.length ? d.requirements : ["未明确"]).forEach(function (t) {
      L.push((md ? "- " : "· ") + t);
    });
    L.push("");

    L.push("【重要时间】");
    (d.deadlines && d.deadlines.length ? d.deadlines : [{ event: "时间节点", date: "未明确" }]).forEach(function (t) {
      L.push((md ? "- " : "· ") + t.event + "：" + t.date);
    });
    L.push("");

    L.push("【所需材料】");
    (d.materials && d.materials.length ? d.materials : ["未明确"]).forEach(function (t) {
      L.push((md ? "- " : "· ") + t);
    });
    L.push("");

    L.push("【操作流程】");
    (d.steps && d.steps.length ? d.steps : ["未明确"]).forEach(function (t, i) {
      L.push((i + 1) + ". " + t);
    });
    L.push("");

    L.push("【待办事项】");
    (d.tasks && d.tasks.length ? d.tasks : []).forEach(function (t) {
      L.push("- [" + (t.completed ? "x" : " ") + "] " + t.content);
    });
    if (!d.tasks || !d.tasks.length) L.push("- 未生成");
    L.push("");

    L.push("【注意事项】");
    (d.warnings && d.warnings.length ? d.warnings : ["无"]).forEach(function (t) {
      L.push((md ? "> " : "! ") + t);
    });
    L.push("");
    L.push("---");
    L.push("由 CampusNotice 校园通知智能解读助手生成 · " +
      fmtTime(state.current ? state.current.ts : Date.now()));
    L.push("内容由 AI 依据原文提取，关键信息请以学校官方通知为准。");
    return L.join("\n");
  }

  async function copyResult() {
    if (!state.current) return;
    const text = buildText(state.current.data, "txt");
    try {
      if (navigator.clipboard && window.isSecureContext) {
        await navigator.clipboard.writeText(text);
      } else {
        const ta = document.createElement("textarea");
        ta.value = text;
        ta.style.position = "fixed";
        ta.style.opacity = "0";
        document.body.appendChild(ta);
        ta.select();
        document.execCommand("copy");
        ta.remove();
      }
      toast("已复制完整分析结果", "ok");
    } catch (e) {
      toast("复制失败，请手动选择文本复制", "err");
    }
  }

  function download(filename, content, mime) {
    const blob = new Blob([content], { type: mime + ";charset=utf-8" });
    const url = URL.createObjectURL(blob);
    const a = document.createElement("a");
    a.href = url;
    a.download = filename;
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(function () { URL.revokeObjectURL(url); }, 2000);
  }

  function exportResult(format) {
    if (!state.current) return;
    const d = state.current.data;
    const base = "CampusNotice-" + fmtFileStamp(state.current.ts);
    if (format === "md") {
      download(base + ".md", buildText(d, "md"), "text/markdown");
      toast("已导出 Markdown 文件", "ok");
    } else {
      download(base + ".txt", buildText(d, "txt"), "text/plain");
      toast("已导出 TXT 文件", "ok");
    }
  }

  /* ------------------------------------------------ 历史记录 */
  function loadHistory() {
    try {
      const raw = localStorage.getItem(HISTORY_KEY);
      const arr = raw ? JSON.parse(raw) : [];
      state.history = Array.isArray(arr) ? arr.slice(0, HISTORY_MAX) : [];
    } catch (e) {
      state.history = [];
    }
    updateHistoryBadge();
  }

  function saveHistory() {
    try {
      localStorage.setItem(HISTORY_KEY, JSON.stringify(state.history.slice(0, HISTORY_MAX)));
    } catch (e) {
      toast("本地存储已满，历史记录未能保存", "err");
    }
    updateHistoryBadge();
  }

  function updateHistoryBadge() {
    el.historyCount.textContent = String(state.history.length);
  }

  function pushHistory(record) {
    state.history = state.history.filter(function (r) { return r.id !== record.id; });
    state.history.unshift(record);
    if (state.history.length > HISTORY_MAX) state.history = state.history.slice(0, HISTORY_MAX);
    saveHistory();
  }

  function renderHistory() {
    if (!state.history.length) {
      el.historyBody.innerHTML = '<div class="history-empty">还没有历史记录。<br>完成一次分析后，结果会自动保存在本机浏览器中。</div>';
      return;
    }
    el.historyBody.innerHTML = state.history.map(function (r) {
      const d = r.data || {};
      const snippet = (d.summary || d.title || "").slice(0, 90);
      return '<div class="history-item" data-id="' + escapeHtml(r.id) + '">' +
        '<div class="history-main" data-open="1">' +
          '<p class="history-title">' + escapeHtml(d.title || "未命名通知") + "</p>" +
          '<p class="history-snippet">' + escapeHtml(snippet) + "</p>" +
          '<p class="history-time">' + fmtTime(r.ts) + "</p>" +
        "</div>" +
        '<button class="history-del" type="button" data-del="1" aria-label="删除这条记录">' +
          '<svg class="ic"><use href="#i-trash"/></svg></button>' +
      "</div>";
    }).join("");
  }

  function openHistory() {
    renderHistory();
    el.historyModal.classList.remove("hidden");
  }
  function closeHistory() {
    el.historyModal.classList.add("hidden");
  }

  function onHistoryClick(ev) {
    const item = ev.target.closest(".history-item");
    if (!item) return;
    const id = item.dataset.id;

    if (ev.target.closest("[data-del]")) {
      state.history = state.history.filter(function (r) { return r.id !== id; });
      saveHistory();
      renderHistory();
      if (state.current && state.current.id === id) {
        state.current = null;
        showState("empty");
      }
      toast("已删除该条记录");
      return;
    }

    if (ev.target.closest("[data-open]")) {
      const rec = state.history.find(function (r) { return r.id === id; });
      if (!rec) return;
      state.current = rec;
      renderResult(rec);
      showState("result");
      closeHistory();
      el.resultRoot.scrollTop = 0;
    }
  }

  function clearHistory() {
    if (!state.history.length) { toast("历史记录已经是空的"); return; }
    if (!window.confirm("确定要清空全部 " + state.history.length + " 条历史记录吗？此操作不可撤销。")) return;
    state.history = [];
    saveHistory();
    renderHistory();
    toast("历史记录已清空", "ok");
  }

  /* ------------------------------------------------ 事件绑定 */
  function bind() {
    el.input.addEventListener("input", function () {
      updateCounter();
      saveDraft();
      // 字符接近上限时即时提示
      const n = el.input.value.length;
      if (n > MAX_CHARS) {
        showInputHint("内容超过 " + MAX_CHARS.toLocaleString("zh-CN") + " 字上限，请分段分析。");
      } else if (n > SOFT_LIMIT) {
        showInputHint("内容较长（" + n.toLocaleString("zh-CN") + " 字），分析可能需要更久，且更容易遗漏细节。建议拆分后分别分析。");
      } else {
        showInputHint("");
      }
    });

    el.btnAnalyze.addEventListener("click", analyze);
    el.btnRetry.addEventListener("click", function () { analyze(); });

    el.btnClear.addEventListener("click", function () {
      el.input.value = "";
      updateCounter();
      saveDraft();
      showInputHint("");
      el.input.focus();
    });

    el.btnExample.addEventListener("click", function () {
      el.input.value = EXAMPLE_NOTICE;
      updateCounter();
      saveDraft();
      showInputHint("");
      el.input.focus();
      el.input.scrollTop = 0;
      toast("已载入示例通知（模拟数据）");
    });

    el.input.addEventListener("keydown", function (ev) {
      if ((ev.metaKey || ev.ctrlKey) && ev.key === "Enter") {
        ev.preventDefault();
        analyze();
      }
    });

    el.btnCopy.addEventListener("click", copyResult);
    el.btnExportMd.addEventListener("click", function () { exportResult("md"); });
    el.btnExportTxt.addEventListener("click", function () { exportResult("txt"); });

    el.cTasks.addEventListener("change", onTaskToggle);

    el.btnHistory.addEventListener("click", openHistory);
    el.btnCloseHistory.addEventListener("click", closeHistory);
    el.historyModal.addEventListener("click", function (ev) {
      if (ev.target === el.historyModal) closeHistory();
    });
    el.historyBody.addEventListener("click", onHistoryClick);
    el.btnClearHistory.addEventListener("click", clearHistory);

    document.addEventListener("keydown", function (ev) {
      if (ev.key === "Escape" && !el.historyModal.classList.contains("hidden")) closeHistory();
    });

    window.addEventListener("beforeunload", function (ev) {
      if (state.loading) {
        ev.preventDefault();
        ev.returnValue = "";
      }
    });
  }

  /* ------------------------------------------------ 启动 */
  function init() {
    loadHistory();
    restoreDraft();
    updateCounter();
    bind();
    checkHealth();
    showState("empty");
  }

  // 供自动化视觉检查与二次开发使用（不含任何密钥或模拟 AI 结果）
  window.CampusNotice = {
    render: function (record) {
      state.current = record;
      renderResult(record);
      showState("result");
    },
    buildText: buildText,
    state: state
  };

  document.addEventListener("DOMContentLoaded", init);
})();
