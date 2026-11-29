/* 数据层 v1：与《国考行测真题与智能错题本（2022—2026）· 数据底库 v1》11张工作表完全同构 */
"use strict";

const MODULES = ["政治理论", "常识判断", "言语理解与表达", "数量关系", "判断推理", "资料分析"];
const YEARS = [2022, 2023, 2024, 2025, 2026];
const REASONS = ["知识盲区", "方法不熟", "计算失误", "审题错误", "时间不够", "蒙猜"];
const PAPER_CODES = {
  "副省级": "FSJ",
  "地市级": "DSJ",
  "市地级": "DSJ",
  "行政执法类": "XZZF",
  "行政执法": "XZZF",
  "省考联考": "SKLK",
  "定向选调": "DXXD"
};

const LS_BANK = "gk_bank_v1";
const LS_REC = "gk_records_v1";
const LS_LOGS = "gk_answer_logs_v1";

function todayStr() {
  return new Date().toISOString().slice(0, 10);
}

function nowTimeStr() {
  const d = new Date();
  const pad = n => String(n).padStart(2, "0");
  return `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())} ${pad(d.getHours())}:${pad(d.getMinutes())}:${pad(d.getSeconds())}`;
}

function addDaysStr(dateStr, days) {
  const d = new Date((dateStr || todayStr()).slice(0, 10) + "T00:00:00");
  d.setDate(d.getDate() + Number(days || 1));
  return d.toISOString().slice(0, 10);
}

function calcReviewInterval(streak) {
  const s = Number(streak || 0);
  if (s >= 3) return 15;
  if (s === 2) return 7;
  if (s === 1) return 3;
  return 1;
}

function calcMastery(streak) {
  const s = Number(streak || 0);
  if (s >= 3) return "已掌握";
  if (s >= 1) return "基本掌握";
  return "未掌握";
}

function calcReviewStatus(mastery, nextDate) {
  if (mastery === "已掌握") return "完成";
  return (nextDate && nextDate <= todayStr()) ? "到期" : "待复习";
}

const Store = {
  bank() {
    try {
      const raw = localStorage.getItem(LS_BANK);
      if (raw) {
        const parsed = JSON.parse(raw);
        if (Array.isArray(parsed) && parsed.length > 0) return parsed;
      }
    } catch (e) {}
    if (typeof DEFAULT_BANK !== "undefined" && Array.isArray(DEFAULT_BANK) && DEFAULT_BANK.length) {
      this.saveBank(DEFAULT_BANK);
      return DEFAULT_BANK.slice();
    }
    return [];
  },
  saveBank(list) {
    localStorage.setItem(LS_BANK, JSON.stringify(list));
  },
  resetDefaultBank() {
    if (typeof DEFAULT_BANK !== "undefined" && Array.isArray(DEFAULT_BANK)) {
      this.saveBank(DEFAULT_BANK);
      return DEFAULT_BANK.length;
    }
    return 0;
  },
  materialsMap() {
    const map = {};
    if (typeof DEFAULT_MATERIALS !== "undefined" && Array.isArray(DEFAULT_MATERIALS)) {
      DEFAULT_MATERIALS.forEach(m => { map[m.material_id] = m; });
    }
    return map;
  },
  knowledgePoints() {
    return (typeof DEFAULT_KNOWLEDGE_POINTS !== "undefined" && Array.isArray(DEFAULT_KNOWLEDGE_POINTS))
      ? DEFAULT_KNOWLEDGE_POINTS
      : [];
  },
  logs() {
    try { return JSON.parse(localStorage.getItem(LS_LOGS)) || []; } catch (e) { return []; }
  },
  saveLogs(list) {
    localStorage.setItem(LS_LOGS, JSON.stringify(list));
  },
  records() {
    try { return JSON.parse(localStorage.getItem(LS_REC)) || {}; } catch (e) { return {}; }
  },
  saveRecords(r) {
    localStorage.setItem(LS_REC, JSON.stringify(r));
  },
  clearAllLogs() {
    localStorage.removeItem(LS_LOGS);
    localStorage.removeItem(LS_REC);
  },

  /* 记录一次作答：同步写入流水表（对标 Excel「作答记录」）与错题聚合状态（对标 Excel「错题记录/复习计划」） */
  recordAnswer(q, my, sec = 30, mode = "练习", reason = "") {
    const isVerified = (q.verified || "已核验") === "已核验";
    const isOk = my === q.answer;
    const resultStr = !isVerified ? "待核验" : (isOk ? "对" : "错");
    const tsFull = nowTimeStr();
    const dateOnly = tsFull.slice(0, 10);

    // 1. 写入作答流水日志
    const logs = this.logs();
    const logId = `R${String(logs.length + 1).padStart(4, "0")}`;
    logs.push({
      id: logId,
      ts: tsFull,
      qid: q.id,
      my,
      sec: Math.max(1, Math.round(Number(sec) || 15)),
      mode: mode || "练习",
      reason: (!isOk && reason) ? reason : "",
      year: q.year,
      paper: q.paper,
      module: q.module,
      kpId: q.kpId || "",
      kpName: q.kpName || q.sub || "",
      correct: q.answer,
      verified: q.verified || "已核验",
      result: resultStr
    });
    this.saveLogs(logs);

    // 2. 只有「已核验」的题目才计入正确率与错题记录（严格遵循 v1 核验规则）
    if (!isVerified) {
      return { qid: q.id, my, correct: q.answer, ok: isOk, verified: q.verified, result: "待核验" };
    }

    const recs = this.records();
    const prev = recs[q.id];
    const attempts = (prev ? (prev.attempts || 1) : 0) + 1;
    const wrongCount = (prev ? (prev.wrongCount || (prev.ok ? 0 : 1)) : 0) + (isOk ? 0 : 1);
    const everWrong = wrongCount > 0;

    // 计算最近一次答错之后的连续答对次数
    let streak = prev ? (prev.streak || 0) : 0;
    if (!isOk) {
      streak = 0;
    } else if (everWrong) {
      streak += 1;
    }

    const mastery = everWrong ? calcMastery(streak) : "已掌握";
    const interval = calcReviewInterval(streak);
    const nextReview = addDaysStr(dateOnly, interval);

    recs[q.id] = {
      qid: q.id,
      year: q.year,
      paper: q.paper,
      num: q.num,
      module: q.module,
      kpId: q.kpId || "",
      kpName: q.kpName || q.sub || "",
      stem: q.stem,
      method: q.method || "",
      my: !isOk ? my : (prev && prev.lastWrongAns ? prev.lastWrongAns : my),
      lastWrongAns: !isOk ? my : (prev ? prev.lastWrongAns : ""),
      lastAns: my,
      correct: q.answer,
      ok: isOk,
      everWrong,
      attempts,
      wrongCount,
      streak,
      mastery,
      interval,
      ts: dateOnly,
      lastTime: tsFull,
      nextReview,
      reason: !isOk ? (reason || (prev ? prev.reason : "")) : (prev ? prev.reason : ""),
      reviews: attempts
    };
    this.saveRecords(recs);
    return recs[q.id];
  },

  patchRecord(qid, patch) {
    const recs = this.records();
    if (recs[qid]) {
      Object.assign(recs[qid], patch);
      if (patch.streak !== undefined) {
        recs[qid].mastery = calcMastery(recs[qid].streak);
        recs[qid].interval = calcReviewInterval(recs[qid].streak);
        recs[qid].nextReview = addDaysStr(recs[qid].ts, recs[qid].interval);
      }
      this.saveRecords(recs);
    }
    // 同步更新最近一条该题错题流水的错因
    if (patch.reason !== undefined) {
      const logs = this.logs();
      for (let i = logs.length - 1; i >= 0; i--) {
        if (logs[i].qid === qid && logs[i].result === "错") {
          logs[i].reason = patch.reason;
          this.saveLogs(logs);
          break;
        }
      }
    }
  },

  /* 错题记录：所有曾经答错过的已核验题目（对标 Excel「错题记录」工作表） */
  wrongList() {
    const qMap = {};
    this.bank().forEach(q => { qMap[q.id] = q; });
    return Object.values(this.records())
      .filter(r => r.everWrong || !r.ok)
      .map((r, idx) => {
        const q = qMap[r.qid] || {};
        const streak = Number(r.streak || 0);
        const mastery = r.mastery || calcMastery(streak);
        const interval = r.interval || calcReviewInterval(streak);
        const nextReview = r.nextReview || addDaysStr(r.ts, interval);
        const status = calcReviewStatus(mastery, nextReview);
        return Object.assign({}, r, {
          seq: idx + 1,
          kpName: r.kpName || q.kpName || q.sub || "",
          stem: r.stem || q.stem || "",
          method: r.method || q.method || "",
          streak,
          mastery,
          interval,
          nextReview,
          status
        });
      })
      .sort((a, b) => (a.lastTime < b.lastTime ? 1 : -1));
  },

  dueList() {
    return this.wrongList().filter(r => r.status === "到期" && r.mastery !== "已掌握");
  },

  stats() {
    const bankList = this.bank();
    const verifiedTotal = bankList.filter(q => (q.verified || "已核验") === "已核验").length;
    const validLogs = this.logs().filter(l => l.result === "对" || l.result === "错");
    const recs = Object.values(this.records());

    // 若有流水则按流水统计作答次数，同时兼顾旧版记录
    const totalAttempts = validLogs.length || recs.length;
    const rightAttempts = validLogs.length
      ? validLogs.filter(l => l.result === "对").length
      : recs.filter(r => r.ok).length;
    const wList = this.wrongList();
    const unmastered = wList.filter(r => r.mastery === "未掌握").length;
    const due = wList.filter(r => r.status === "到期").length;
    const avgSec = validLogs.length
      ? Math.round(validLogs.reduce((s, l) => s + (Number(l.sec) || 0), 0) / validLogs.length * 10) / 10
      : 0;

    return {
      total: bankList.length,
      verifiedTotal,
      done: totalAttempts,
      right: rightAttempts,
      wrong: wList.length,
      unmastered,
      due,
      avgSec,
      rate: totalAttempts ? Math.round(rightAttempts / totalAttempts * 1000) / 10 : 0
    };
  }
};

function downloadFile(name, content, mime) {
  const blob = new Blob(["\uFEFF" + content], { type: (mime || "text/plain") + ";charset=utf-8" });
  const a = document.createElement("a");
  a.href = URL.createObjectURL(blob);
  a.download = name;
  a.click();
  URL.revokeObjectURL(a.href);
}

function csvCell(v) {
  return `"${String(v == null ? "" : v).replace(/"/g, '""')}"`;
}

function parseCsvLine(line) {
  const out = []; let cur = "", inQ = false;
  for (let i = 0; i < line.length; i++) {
    const ch = line[i];
    if (inQ) {
      if (ch === '"' && line[i + 1] === '"') { cur += '"'; i++; }
      else if (ch === '"') inQ = false;
      else cur += ch;
    } else if (ch === '"') inQ = true;
    else if (ch === ",") { out.push(cur); cur = ""; }
    else cur += ch;
  }
  out.push(cur);
  return out;
}

/* 支持 Excel「题库总表」v1（23列）与旧版（16列）CSV 导入，自动忽略题目ID为空的预留行 */
function csvToQuestions(text) {
  const lines = text.replace(/^\uFEFF/, "").split(/\r?\n/).filter(l => l.trim());
  if (lines.length < 2) return [];
  const header = parseCsvLine(lines[0]).map(h => h.trim());
  const isV1 = header.includes("考点ID") || header.length >= 20;

  return lines.slice(1).map((l, idx) => {
    const c = parseCsvLine(l);
    if (isV1) {
      const year = Number(c[1]) || 2025;
      const paper = (c[2] || "地市级").trim();
      const num = Number(c[3]) || (idx + 1);
      const code = PAPER_CODES[paper] || paper;
      const id = (c[0] || "").trim() || (c[1] && c[2] && c[3] ? `${year}-${code}-${String(num).padStart(3, "0")}` : "");
      return {
        id,
        year,
        paper,
        num,
        module: (c[4] || "").trim(),
        kpId: (c[5] || "").trim(),
        kpName: (c[6] || "").trim(),
        sub: (c[6] || c[5] || "").trim(),
        materialId: (c[7] || "").trim(),
        stem: (c[8] || "").trim(),
        options: { A: c[9] || "", B: c[10] || "", C: c[11] || "", D: c[12] || "" },
        stemImg: c[13] || "",
        optImg: c[14] || "",
        answer: (c[15] || "").trim().toUpperCase(),
        analysis: c[16] || "",
        method: c[17] || "",
        sourceType: c[18] || "第三方整理",
        source: c[19] || "",
        verified: c[20] || "已核验",
        notes: c[21] || "",
        tags: c[21] || ""
      };
    } else {
      return {
        id: (c[0] || "").trim(),
        year: Number(c[1]) || 2025,
        paper: (c[2] || "").trim(),
        module: (c[3] || "").trim(),
        sub: (c[4] || "").trim(),
        kpId: "",
        kpName: (c[4] || "").trim(),
        num: Number(c[5]) || (idx + 1),
        stem: (c[6] || "").trim(),
        options: { A: c[7] || "", B: c[8] || "", C: c[9] || "", D: c[10] || "" },
        answer: (c[11] || "").trim().toUpperCase(),
        analysis: c[12] || "",
        method: "",
        tags: c[13] || "",
        notes: c[13] || "",
        sourceType: "第三方整理",
        source: c[14] || "",
        verified: c[15] || "已核验"
      };
    }
  }).filter(q => q.id && q.stem);
}

/* 导出 Excel「题库总表」标准 23 列 CSV */
function bankToCsv() {
  const head = "题目ID,年份,试卷类型,题号,模块,考点ID,考点名称,材料ID,题干,选项A,选项B,选项C,选项D,题干图路径,选项图路径,正确答案,解析,解题方法,来源类型,来源说明,核验状态,备注,校验";
  const rows = Store.bank().map(q => [
    q.id, q.year, q.paper, q.num, q.module, q.kpId || "", q.kpName || q.sub || "", q.materialId || "",
    q.stem, q.options.A, q.options.B, q.options.C, q.options.D, q.stemImg || "", q.optImg || "",
    q.answer, q.analysis || "", q.method || "", q.sourceType || "第三方整理", q.source || "",
    q.verified || "已核验", q.notes || q.tags || "", "正常"
  ].map(csvCell).join(","));
  return head + "\n" + rows.join("\n");
}

/* 导出 Excel「作答记录」A:G 标准 7 列 CSV（可直接粘贴到 Excel 作答记录 A:G 第一个空行） */
function answerLogsToCsv() {
  const head = "记录ID,作答时间,题目ID,所选答案,用时(秒),模式,错因";
  let logs = Store.logs();
  // 若旧版 records 存在但 logs 为空，则从 records 自动转换生成
  if (!logs.length) {
    const recs = Object.values(Store.records());
    logs = recs.map((r, i) => ({
      id: `R${String(i + 1).padStart(4, "0")}`,
      ts: r.lastTime || r.ts || todayStr(),
      qid: r.qid,
      my: r.lastAns || r.my,
      sec: 30,
      mode: "练习",
      reason: r.reason || ""
    }));
  }
  const rows = logs.map(l => [l.id, l.ts, l.qid, l.my, l.sec, l.mode, l.reason].map(csvCell).join(","));
  return head + "\n" + rows.join("\n");
}

/* 导出错题汇总 CSV（对标 Excel「错题记录」核心列） */
function recordsToCsv() {
  const head = "序号,题目ID,年份,试卷类型,题号,模块,考点,题干,我的错选(最近一次),正确答案,错误原因(最近一次),解题思路,作答次数,错误次数,最近作答时间,最近一次结果,连续答对次数,掌握程度,下次复习日期,复习状态";
  const rows = Store.wrongList().map(r => [
    r.seq, r.qid, r.year, r.paper, r.num || "", r.module, r.kpName || "", r.stem || "",
    r.lastWrongAns || r.my, r.correct, r.reason || "", r.method || "",
    r.attempts || 1, r.wrongCount || 1, r.lastTime || r.ts, r.ok ? "对" : "错",
    r.streak || 0, r.mastery, r.nextReview, r.status
  ].map(csvCell).join(","));
  return head + "\n" + rows.join("\n");
}

/* 示例题：仅用于功能测试，题干为自编，非真题 */
const SAMPLE_QUESTIONS = [
  { id: "2025-DSJ-901", year: 2025, paper: "地市级", num: 901, module: "数量关系", kpId: "SL-01", kpName: "工程", sub: "工程",
    stem: "【示例】甲单独做一项工程需10天，乙单独做需15天，两人合作需要几天？",
    options: { A: "5天", B: "6天", C: "7天", D: "8天" },
    answer: "B", analysis: "合作效率 1/10 + 1/15 = 1/6，所以需要 6 天。",
    method: "工程问题：设总量为1，效率相加", sourceType: "第三方整理", source: "自拟示例（非真题）", verified: "已核验", tags: "工程问题;合作效率" }
];
