/* 交互层 v1：路由、主题、多维筛选、练习判分（单题计时/答题卡/错因即时标注/键盘快捷键）、Excel v1双向导入导出 */
"use strict";

const $ = id => document.getElementById(id);
let practiceQueue = [], practiceIdx = 0, practiceAnswers = {}, practiceStart = 0, qStart = 0, timerId = null, currentMode = "练习";

/* ---------- 主题 ---------- */
function applyTheme(t) {
  document.documentElement.dataset.theme = t;
  $("btnTheme").textContent = t === "dark" ? "☀️ 浅色" : "🌙 深色";
  localStorage.setItem("gk_theme", t);
}
function initTheme() {
  const saved = localStorage.getItem("gk_theme");
  applyTheme(saved || (matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light"));
  $("btnTheme").onclick = () => applyTheme(document.documentElement.dataset.theme === "dark" ? "light" : "dark");
}

/* ---------- 路由 ---------- */
function switchView(name) {
  document.querySelectorAll(".tabs button").forEach(b => b.classList.toggle("active", b.dataset.view === name));
  document.querySelectorAll(".view").forEach(v => v.classList.toggle("active", v.id === "view-" + name));
  if (name !== "practice") stopTimer();
  if (name === "dashboard") renderDashboard();
  if (name === "bank") renderBankList(filteredBank());
  if (name === "wrong") renderWrongList();
  if (name === "analysis") renderAnalysis();
  if (name === "report") renderReport();
}

function filteredBank() {
  const y = $("fYear") ? $("fYear").value : "";
  const p = $("fPaper") ? $("fPaper").value : "";
  const m = $("fModule") ? $("fModule").value : "";
  const kp = $("fKp") ? $("fKp").value : "";
  const kw = ($("fKeyword") ? $("fKeyword").value : "").trim().toLowerCase();

  return Store.bank().filter(q => {
    if (y && String(q.year) !== y) return false;
    if (p && q.paper !== p) return false;
    if (m && q.module !== m) return false;
    if (kp && q.kpId !== kp) return false;
    if (kw) {
      const hay = [q.id, q.stem, q.kpId, q.kpName, q.sub, q.tags, q.notes, q.source, q.method].join(" ").toLowerCase();
      if (!hay.includes(kw)) return false;
    }
    return true;
  });
}

/* ---------- 计时 ---------- */
function elapsedText() {
  const s = Math.floor((Date.now() - practiceStart) / 1000);
  return `${String(Math.floor(s / 60)).padStart(2, "0")}:${String(s % 60).padStart(2, "0")}`;
}
function startTimer() {
  stopTimer();
  practiceStart = Date.now();
  qStart = Date.now();
  timerId = setInterval(() => {
    const el = document.querySelector(".timer");
    if (el) el.textContent = "⏱ " + elapsedText();
  }, 1000);
}
function stopTimer() { if (timerId) { clearInterval(timerId); timerId = null; } }

/* ---------- 练习 ---------- */
function startPractice(list, modeOverride) {
  if (!list.length) { alert("没有符合条件的题目，请调整筛选条件或恢复内置真题库。"); return; }
  currentMode = modeOverride || ($("pMode") ? $("pMode").value : "练习");
  if ($("pShuffle") && $("pShuffle").checked) list = list.slice().sort(() => Math.random() - 0.5);
  const n = Math.max(1, Math.min(Number($("pCount").value) || 12, 200));
  practiceQueue = list.slice(0, n);
  practiceIdx = 0;
  practiceAnswers = {};
  switchView("practice");
  $("sheetPanel").hidden = false;
  startTimer();
  renderQuestion();
}

function renderSheet() {
  $("answerSheet").innerHTML = practiceQueue.map((q, i) => {
    const a = practiceAnswers[i];
    const cls = (i === practiceIdx ? "cur " : "") + (a ? (a.my === q.answer ? "s-ok" : "s-no") : "");
    return `<button data-i="${i}" class="${cls}" title="${esc(q.id)}">${i + 1}</button>`;
  }).join("");
  $("answerSheet").querySelectorAll("button").forEach(b => {
    b.onclick = () => { practiceIdx = Number(b.dataset.i); renderQuestion(); };
  });
}

function renderQuestion() {
  const area = $("practiceArea");
  if (practiceIdx >= practiceQueue.length) { finishPractice(); return; }
  const q = practiceQueue[practiceIdx];
  const answered = practiceAnswers[practiceIdx];
  const done = Object.keys(practiceAnswers).length;
  const pct = Math.round(done / practiceQueue.length * 100);
  const mat = q.materialId ? Store.materialsMap()[q.materialId] : null;
  qStart = Date.now();

  area.innerHTML = `<div class="qcard">
    <div class="progress-line">
      <span>模式：<b>${esc(currentMode)}</b> ｜ 第 <b>${practiceIdx + 1}</b> / ${practiceQueue.length} 题 ｜ 已答 ${done} 题</span>
      <span class="timer">⏱ ${elapsedText()}</span>
    </div>
    <div class="progress-track"><div class="progress-fill" style="width:${pct}%"></div></div>
    <div class="qmeta">
      <b>${esc(q.id)}</b> ｜ ${esc(q.year)} · ${esc(q.paper)} · <span class="badge">${esc(q.module)}</span>
      ${q.kpId ? `<span class="badge">${esc(q.kpId)} · ${esc(q.kpName || q.sub)}</span>` : `<span class="badge">${esc(q.sub)}</span>`}
      <span class="badge ${q.verified === "已核验" ? "green" : "amber"}">${esc(q.verified || "已核验")}</span>
    </div>
    ${mat && !q.stem.includes("【材料】") ? `<div class="material-box"><span class="mat-tag">📄 共用资料（${esc(mat.material_id)}）</span>${esc(mat.text)}</div>` : ""}
    <div class="qstem">${esc(q.stem)}</div>
    ${["A", "B", "C", "D"].map(k => `<button class="opt" data-k="${k}"><span class="letter">${k}</span><span>${esc(q.options[k])}</span></button>`).join("")}
    <div id="methodBox" class="method-box" hidden></div>
    <div class="analysis-box" id="anaBox" hidden></div>
    <div class="row" style="margin-top:12px;">
      ${practiceIdx > 0 ? `<button id="btnPrev">← 上一题</button>` : ""}
      <button id="btnNext" class="primary" hidden>${practiceIdx === practiceQueue.length - 1 ? "完成并查看本轮统计" : "下一题 (Enter) →"}</button>
    </div>
  </div>`;

  area.querySelectorAll(".opt").forEach(btn => { btn.onclick = () => answerCurrent(btn.dataset.k); });
  if ($("btnPrev")) $("btnPrev").onclick = () => { practiceIdx--; renderQuestion(); };
  if (answered) showAnsweredState(q, answered.my, answered.sec, false);
  $("btnNext").onclick = () => { practiceIdx++; renderQuestion(); };
  renderSheet();
}

function answerCurrent(my) {
  const i = practiceIdx, q = practiceQueue[i];
  if (practiceAnswers[i]) return;
  const sec = Math.max(1, Math.round((Date.now() - qStart) / 1000));
  practiceAnswers[i] = { my, sec };
  Store.recordAnswer(q, my, sec, currentMode);
  showAnsweredState(q, my, sec, true);
  renderSheet();
}

function showAnsweredState(q, my, sec, fresh) {
  const area = $("practiceArea");
  area.querySelectorAll(".opt").forEach(b => {
    b.disabled = true;
    if (b.dataset.k === q.answer) b.classList.add("correct");
    else if (b.dataset.k === my) b.classList.add("wrong");
  });

  if (q.method) {
    const mBox = $("methodBox");
    mBox.hidden = false;
    mBox.innerHTML = `💡 <b>核心解题方法（${esc(q.kpId || q.module)}）</b>：${esc(q.method)}`;
  }

  const isVerified = (q.verified || "已核验") === "已核验";
  const isOk = my === q.answer;
  const rec = Store.records()[q.id] || {};
  const box = $("anaBox");
  box.hidden = false;

  const statusNote = !isVerified
    ? "（本题未核验，结果显示为「待核验」，不计入正确率与错题）"
    : (isOk
      ? `（回答正确 ｜ 用时 ${sec || 10}s${rec.everWrong ? ` ｜ 错后连续答对 ${rec.streak} 次 → ${rec.mastery}` : ""}）`
      : `（回答错误，已记入错题本与复习计划 ｜ 用时 ${sec || 10}s ｜ 连续答对清零 → 未掌握）`);

  const reasonHtml = (!isOk && isVerified)
    ? `<div class="row" style="margin:8px 0;padding:8px 10px;background:var(--panel);border-radius:8px;">
        <span>📌 <b>立即标注错因（将同步至作答记录 CSV）</b>：</span>
        ${REASONS.map(r => `<button type="button" class="reason-chip ${rec.reason === r ? "primary" : ""}" data-r="${r}" style="padding:4px 10px;font-size:12.5px;">${r}</button>`).join("")}
      </div>`
    : "";

  box.innerHTML = `<b>正确答案：${esc(q.answer)}</b> ${esc(statusNote)}${reasonHtml}<div style="margin-top:6px;">${esc(q.analysis || "暂无解析")}</div>`;

  box.querySelectorAll(".reason-chip").forEach(btn => {
    btn.onclick = () => {
      Store.patchRecord(q.id, { reason: btn.dataset.r });
      box.querySelectorAll(".reason-chip").forEach(b => b.classList.toggle("primary", b.dataset.r === btn.dataset.r));
    };
  });

  $("btnNext").hidden = false;
  if (fresh) $("btnNext").focus();
}

function finishPractice() {
  stopTimer();
  $("sheetPanel").hidden = true;
  const entries = Object.entries(practiceAnswers);
  const vals = entries.map(([, a]) => a);
  const right = entries.filter(([i, a]) => a.my === practiceQueue[i].answer).length;
  const rate = vals.length ? Math.round(right / vals.length * 1000) / 10 : 0;
  $("practiceArea").innerHTML = `<div class="panel"><h2>🎉 本轮${esc(currentMode)}完成</h2>
    <p>总用时 <b>${elapsedText()}</b>，共作答 <b>${vals.length}</b> 题，答对 <b>${right}</b> 题，正确率 <b>${rate}%</b>。</p>
    <p class="tip">所有作答流水已自动记录，可点击下方按钮直接导出 CSV 粘贴到 Excel「作答记录」A:G。</p>
    <div class="row" style="margin-top:12px;">
      <button class="primary" id="btnAgain">再练一轮</button>
      <button id="btnGoWrong">查看错题与复习计划</button>
      <button id="btnFinishExportLog">📥 导出作答记录 CSV（Excel A:G）</button>
    </div></div>`;
  $("btnAgain").onclick = () => startPractice(practiceQueue, currentMode);
  $("btnGoWrong").onclick = () => switchView("wrong");
  $("btnFinishExportLog").onclick = () => downloadFile("作答记录_粘贴至Excel_A至G列.csv", answerLogsToCsv(), "text/csv");
}

/* ---------- 键盘快捷键 ---------- */
document.addEventListener("keydown", e => {
  if (!$("view-practice").classList.contains("active") || practiceIdx >= practiceQueue.length) return;
  if (/^(INPUT|SELECT|TEXTAREA)$/.test(e.target.tagName)) return;
  const k = e.key.toUpperCase();
  if (["A", "B", "C", "D"].includes(k) && !practiceAnswers[practiceIdx]) {
    answerCurrent(k);
  } else if ((e.key === "Enter" || e.key === "ArrowRight") && practiceAnswers[practiceIdx]) {
    e.preventDefault();
    practiceIdx++;
    renderQuestion();
  } else if (e.key === "ArrowLeft" && practiceIdx > 0) {
    e.preventDefault();
    practiceIdx--;
    renderQuestion();
  }
});

/* ---------- 导入导出与事件绑定 ---------- */
function importQuestions(list, sourceName) {
  if (!list.length) { alert("未解析到有效题目（注意：题目ID或题干为空的行会被忽略）。"); return; }
  const map = {};
  Store.bank().forEach(q => { map[q.id] = q; });
  list.forEach(q => { map[q.id] = q; });
  Store.saveBank(Object.values(map));
  alert(`已从 ${sourceName} 导入 ${list.length} 题（按题目ID去重合并），当前题库共 ${Store.bank().length} 题。`);
  switchView("bank");
}

function bindEvents() {
  document.querySelectorAll(".tabs button").forEach(b => { b.onclick = () => switchView(b.dataset.view); });
  $("btnFilter").onclick = () => renderBankList(filteredBank());
  $("btnResetFilter").onclick = () => {
    ["fYear", "fPaper", "fModule", "fKp", "fKeyword"].forEach(id => { if ($(id)) $(id).value = ""; });
    renderBankList(Store.bank());
  };
  if ($("fKeyword")) {
    $("fKeyword").oninput = () => renderBankList(filteredBank());
  }
  ["fYear", "fPaper", "fModule", "fKp"].forEach(id => {
    if ($(id)) $(id).onchange = () => renderBankList(filteredBank());
  });

  $("btnStartFiltered").onclick = () => startPractice(filteredBank(), "练习");
  $("btnStart").onclick = () => {
    const y = $("pYear") ? $("pYear").value : "";
    const p = $("pPaper") ? $("pPaper").value : "";
    const m = $("pModule") ? $("pModule").value : "";
    let list = Store.bank().filter(q => (!y || String(q.year) === y) && (!p || q.paper === p) && (!m || q.module === m));
    let mode = $("pMode") ? $("pMode").value : "练习";

    if ($("pDueOnly") && $("pDueOnly").checked) {
      const ids = new Set(Store.dueList().map(r => r.qid));
      list = list.filter(q => ids.has(q.id));
      mode = "重做";
    } else if ($("pWrongOnly") && $("pWrongOnly").checked) {
      const ids = new Set(Store.wrongList().filter(r => r.mastery !== "已掌握").map(r => r.qid));
      list = list.filter(q => ids.has(q.id));
      mode = "重做";
    }
    startPractice(list, mode);
  };

  $("btnRetryWrong").onclick = () => {
    const ids = new Set(Store.wrongList().filter(r => r.mastery !== "已掌握").map(r => r.qid));
    startPractice(Store.bank().filter(q => ids.has(q.id)), "重做");
  };
  if ($("btnRetryDue")) {
    $("btnRetryDue").onclick = () => {
      const ids = new Set(Store.dueList().map(r => r.qid));
      startPractice(Store.bank().filter(q => ids.has(q.id)), "重做");
    };
  }

  if ($("wFilterMastery")) $("wFilterMastery").onchange = () => renderWrongList();
  if ($("wFilterStatus")) $("wFilterStatus").onchange = () => renderWrongList();

  if ($("btnReloadDefault")) {
    $("btnReloadDefault").onclick = () => {
      importQuestions(typeof DEFAULT_BANK !== "undefined" ? DEFAULT_BANK : [], "内置核验真题库");
    };
  }
  $("btnSample").onclick = () => importQuestions(SAMPLE_QUESTIONS, "示例题");
  $("btnClearBank").onclick = () => {
    if (confirm("确定清空当前题库？您随时可点击「恢复内置核验真题库（72题）」重新载入。")) {
      localStorage.setItem(LS_BANK, "[]");
      renderBankList([]);
    }
  };
  if ($("btnClearLogs")) {
    $("btnClearLogs").onclick = () => {
      if (confirm("确定清空所有作答记录与错题记录？建议清空前先导出 CSV 备份。")) {
        Store.clearAllLogs();
        renderWrongList();
      }
    };
  }

  $("btnExportBank").onclick = () => downloadFile("题库总表_v1.json", JSON.stringify(Store.bank(), null, 2), "application/json");
  if ($("btnExportBankCsv")) {
    $("btnExportBankCsv").onclick = () => downloadFile("题库总表_23列标准格式.csv", bankToCsv(), "text/csv");
  }
  if ($("btnQuickExportLog")) {
    $("btnQuickExportLog").onclick = () => downloadFile("作答记录_粘贴至Excel_A至G列.csv", answerLogsToCsv(), "text/csv");
  }
  if ($("btnExportAnswerLogCsv")) {
    $("btnExportAnswerLogCsv").onclick = () => downloadFile("作答记录_粘贴至Excel_A至G列.csv", answerLogsToCsv(), "text/csv");
  }
  $("btnExportWrong").onclick = () => downloadFile("错题记录_v1.json", JSON.stringify(Store.wrongList(), null, 2), "application/json");
  $("btnExportWrongCsv").onclick = () => downloadFile("错题汇总_v1.csv", recordsToCsv(), "text/csv");
  $("btnExportReport").onclick = () => downloadFile("阶段性学习报告_v1.txt", buildReportText());

  $("btnImportJson").onclick = () => $("fileJson").click();
  $("fileJson").onchange = e => {
    const f = e.target.files[0]; if (!f) return;
    const reader = new FileReader();
    reader.onload = () => {
      try {
        const data = JSON.parse(reader.result);
        importQuestions(Array.isArray(data) ? data : (data.questions || []), "JSON");
      } catch (err) { alert("JSON 解析失败：" + err.message); }
    };
    reader.readAsText(f, "utf-8");
    e.target.value = "";
  };
  $("btnImportCsv").onclick = () => $("fileCsv").click();
  $("fileCsv").onchange = e => {
    const f = e.target.files[0]; if (!f) return;
    const reader = new FileReader();
    reader.onload = () => importQuestions(csvToQuestions(reader.result), "Excel CSV");
    reader.readAsText(f, "utf-8");
    e.target.value = "";
  };
}

function initFilters() {
  YEARS.forEach(y => {
    $("fYear").insertAdjacentHTML("beforeend", `<option value="${y}">${y}年</option>`);
    if ($("pYear")) $("pYear").insertAdjacentHTML("beforeend", `<option value="${y}">${y}年</option>`);
  });
  MODULES.forEach(m => {
    $("fModule").insertAdjacentHTML("beforeend", `<option value="${m}">${m}</option>`);
    $("pModule").insertAdjacentHTML("beforeend", `<option value="${m}">${m}</option>`);
  });
  if ($("fKp")) {
    Store.knowledgePoints().forEach(kp => {
      $("fKp").insertAdjacentHTML("beforeend", `<option value="${kp.id}">${kp.id} · ${kp.name}</option>`);
    });
  }
}

initTheme();
initFilters();
bindEvents();
switchView("dashboard");
