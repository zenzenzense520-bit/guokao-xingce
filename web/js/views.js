/* 视图层 v1：仪表盘（含模块×年份矩阵）、题库列表、错题与复习计划、知识点库与年度统计、学习报告 */
"use strict";

function esc(s) {
  return String(s == null ? "" : s).replace(/[&<>"]/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]));
}

function makeChart(id, option) {
  const el = document.getElementById(id);
  if (!el) return;
  if (typeof echarts !== "undefined") {
    const prev = echarts.getInstanceByDom(el);
    const chart = prev || echarts.init(el);
    chart.setOption(option, true);
    window.addEventListener("resize", () => chart.resize());
    return;
  }
  // 内置零依赖离线 SVG 图表引擎（避免外部 CDN 超时阻塞页面）
  const series = option.series || [];
  if (!series.length) return;

  // 1. 环形饼图（错误原因分布）
  if (series[0].type === "pie") {
    const data = series[0].data || [];
    const total = data.reduce((s, d) => s + (Number(d.value) || 0), 0) || 1;
    const colors = ["#2f5597", "#e06666", "#f6b26b", "#4cd97b", "#8e7cc3", "#3d85c6", "#999999"];
    let acc = 0;
    const cx = 140, cy = 135, rOut = 92, rIn = 52;
    const paths = data.map((d, idx) => {
      const val = Number(d.value) || 0;
      const frac = val / total;
      const a1 = acc * 2 * Math.PI - Math.PI / 2;
      acc += frac;
      const a2 = acc * 2 * Math.PI - Math.PI / 2;
      const color = colors[idx % colors.length];
      if (frac >= 0.999) {
        return `<circle cx="${cx}" cy="${cy}" r="${(rOut + rIn) / 2}" fill="none" stroke="${color}" stroke-width="${rOut - rIn}">
          <title>${esc(d.name)}: ${val}</title></circle>`;
      }
      const x1 = cx + rOut * Math.cos(a1), y1 = cy + rOut * Math.sin(a1);
      const x2 = cx + rOut * Math.cos(a2), y2 = cy + rOut * Math.sin(a2);
      const x3 = cx + rIn * Math.cos(a2), y3 = cy + rIn * Math.sin(a2);
      const x4 = cx + rIn * Math.cos(a1), y4 = cy + rIn * Math.sin(a1);
      const large = frac > 0.5 ? 1 : 0;
      return `<path d="M ${x1} ${y1} A ${rOut} ${rOut} 0 ${large} 1 ${x2} ${y2} L ${x3} ${y3} A ${rIn} ${rIn} 0 ${large} 0 ${x4} ${y4} Z" fill="${color}" stroke="var(--panel)" stroke-width="2">
        <title>${esc(d.name)}: ${val} (${Math.round(frac * 100)}%)</title></path>`;
    }).join("");

    const legend = data.map((d, idx) => {
      const color = colors[idx % colors.length];
      const pct = Math.round((Number(d.value) || 0) / total * 100);
      return `<div style="display:flex;align-items:center;gap:8px;margin:6px 0;font-size:13px;">
        <span style="width:12px;height:12px;border-radius:3px;background:${color};display:inline-block;"></span>
        <span>${esc(d.name)}：<b>${d.value}</b> (${pct}%)</span>
      </div>`;
    }).join("");

    el.innerHTML = `<div style="display:flex;align-items:center;justify-content:space-around;height:100%;flex-wrap:wrap;padding:10px;">
      <svg width="280" height="270" viewBox="0 0 280 270">${paths}
        <text x="${cx}" y="${cy + 5}" text-anchor="middle" fill="var(--text)" font-size="14" font-weight="bold">分布统计</text>
      </svg>
      <div>${legend}</div>
    </div>`;
    return;
  }

  // 2. 柱状图 / 折线组合图
  const cats = (option.xAxis && option.xAxis.data) || [];
  const w = 520, h = 290, padL = 44, padR = 36, padT = 28, padB = 58;
  const plotW = w - padL - padR, plotH = h - padT - padB;
  const barSeries = series.filter(s => s.type === "bar");
  const lineSeries = series.filter(s => s.type === "line");
  const maxBar = Math.max(5, ...barSeries.flatMap(s => s.data.map(v => Number(v) || 0)));
  const stepW = plotW / Math.max(1, cats.length);

  let gridSvg = "";
  for (let i = 0; i <= 4; i++) {
    const y = padT + plotH - (i / 4) * plotH;
    const val = Math.round((i / 4) * maxBar);
    gridSvg += `<line x1="${padL}" y1="${y}" x2="${w - padR}" y2="${y}" stroke="var(--border)" stroke-dasharray="3,3"/>
      <text x="${padL - 6}" y="${y + 4}" text-anchor="end" fill="var(--muted)" font-size="11">${val}</text>`;
  }

  let barsSvg = "";
  const barCount = Math.max(1, barSeries.length);
  const barW = Math.min(26, (stepW * 0.62) / barCount);

  cats.forEach((cat, cIdx) => {
    const centerX = padL + cIdx * stepW + stepW / 2;
    barSeries.forEach((s, sIdx) => {
      const val = Number(s.data[cIdx]) || 0;
      const bh = (val / maxBar) * plotH;
      const x = centerX - (barCount * barW) / 2 + sIdx * barW;
      const y = padT + plotH - bh;
      const color = (s.itemStyle && s.itemStyle.color) || "#2f5597";
      barsSvg += `<rect x="${x}" y="${y}" width="${barW - 2}" height="${Math.max(2, bh)}" rx="3" fill="${color}">
        <title>${esc(cat)} - ${esc(s.name || "数值")}: ${val}</title></rect>
        <text x="${x + (barW - 2) / 2}" y="${y - 5}" text-anchor="middle" fill="var(--muted)" font-size="11">${val}</text>`;
    });
    barsSvg += `<text x="${centerX}" y="${padT + plotH + 20}" text-anchor="middle" fill="var(--text)" font-size="11.5">${esc(cat)}</text>`;
  });

  let lineSvg = "";
  lineSeries.forEach(s => {
    const color = (s.itemStyle && s.itemStyle.color) || "#1e7e34";
    const pts = cats.map((cat, cIdx) => {
      const val = Math.min(100, Math.max(0, Number(s.data[cIdx]) || 0));
      const x = padL + cIdx * stepW + stepW / 2;
      const y = padT + plotH - (val / 100) * plotH;
      return { x, y, val, cat };
    });
    if (pts.length > 1) {
      lineSvg += `<polyline fill="none" stroke="${color}" stroke-width="2.5" points="${pts.map(p => `${p.x},${p.y}`).join(" ")}"/>`;
    }
    pts.forEach(p => {
      lineSvg += `<circle cx="${p.x}" cy="${p.y}" r="4" fill="${color}" stroke="var(--panel)" stroke-width="1.5">
        <title>${esc(p.cat)} - ${esc(s.name || "正确率")}: ${p.val}%</title></circle>
        <text x="${p.x}" y="${p.y - 8}" text-anchor="middle" fill="${color}" font-size="11" font-weight="bold">${p.val}%</text>`;
    });
  });

  const legendHtml = series.filter(s => s.name).map(s => {
    const color = (s.itemStyle && s.itemStyle.color) || "#2f5597";
    return `<span style="display:inline-flex;align-items:center;gap:5px;font-size:12px;margin:0 8px;">
      <i style="width:10px;height:10px;border-radius:2px;background:${color};display:inline-block;"></i>${esc(s.name)}</span>`;
  }).join("");

  el.innerHTML = `<div style="display:flex;flex-direction:column;height:100%;justify-content:space-between;">
    <svg viewBox="0 0 ${w} ${h}" style="width:100%;height:285px;overflow:visible;">${gridSvg}${barsSvg}${lineSvg}</svg>
    <div style="text-align:center;padding-bottom:4px;">${legendHtml}</div>
  </div>`;
}

/* 按模块聚合统计（对标 Excel「模块统计」工作表） */
function moduleAgg() {
  const bank = Store.bank();
  const validLogs = Store.logs().filter(l => l.result === "对" || l.result === "错");
  const recs = Object.values(Store.records());
  const wList = Store.wrongList();

  return MODULES.map(m => {
    const qCount = bank.filter(q => q.module === m).length;
    const mLogs = validLogs.filter(l => l.module === m);
    const mRecs = recs.filter(r => r.module === m);
    const done = mLogs.length || mRecs.length;
    const right = mLogs.length ? mLogs.filter(l => l.result === "对").length : mRecs.filter(r => r.ok).length;
    const mWrong = wList.filter(r => r.module === m);
    const wrong = mWrong.length;
    const unmastered = mWrong.filter(r => r.mastery === "未掌握").length;
    const avgSec = mLogs.length
      ? Math.round(mLogs.reduce((s, l) => s + (Number(l.sec) || 0), 0) / mLogs.length * 10) / 10
      : 0;
    return {
      module: m,
      qCount,
      done,
      right,
      wrong,
      unmastered,
      avgSec,
      rate: done ? Math.round(right / done * 1000) / 10 : 0
    };
  });
}

/* 按年份聚合统计（对标 Excel「年度统计」工作表） */
function yearAgg() {
  const bank = Store.bank();
  const validLogs = Store.logs().filter(l => l.result === "对" || l.result === "错");
  const wList = Store.wrongList();

  return YEARS.map(yr => {
    const sys = yr >= 2025 ? "六模块" : "五模块";
    const yBank = bank.filter(q => Number(q.year) === yr);
    const qCount = yBank.length;
    const verifiedCount = yBank.filter(q => (q.verified || "已核验") === "已核验").length;
    const yLogs = validLogs.filter(l => Number(l.year) === yr);
    const done = yLogs.length;
    const right = yLogs.filter(l => l.result === "对").length;
    const yWrong = wList.filter(r => Number(r.year) === yr);
    const avgSec = done ? Math.round(yLogs.reduce((s, l) => s + (Number(l.sec) || 0), 0) / done * 10) / 10 : "";
    return {
      year: yr,
      sys,
      qCount,
      verifiedCount,
      done,
      right,
      rate: done ? (Math.round(right / done * 1000) / 10 + "%") : "—",
      wrong: yWrong.length,
      unmastered: yWrong.filter(r => r.mastery === "未掌握").length,
      avgSec: avgSec === "" ? "—" : avgSec
    };
  });
}

/* 模块 × 年份 正确率矩阵（对标 Excel「模块统计」下部矩阵） */
function buildModuleYearMatrixHtml() {
  const bank = Store.bank();
  const validLogs = Store.logs().filter(l => l.result === "对" || l.result === "错");

  const rowsHtml = MODULES.map(m => {
    const cells = YEARS.map(yr => {
      const qCnt = bank.filter(q => q.module === m && Number(q.year) === yr).length;
      const cellLogs = validLogs.filter(l => l.module === m && Number(l.year) === yr);
      if (!cellLogs.length) {
        return `<td class="num-col" title="题库 ${qCnt} 题，尚无作答"><span class="tip">${qCnt ? `(${qCnt}题)` : "—"}</span></td>`;
      }
      const right = cellLogs.filter(l => l.result === "对").length;
      const pct = Math.round(right / cellLogs.length * 1000) / 10;
      const cls = pct >= 75 ? "green" : (pct < 50 ? "red" : "amber");
      return `<td class="num-col"><span class="badge ${cls}">${pct}%</span></td>`;
    }).join("");
    return `<tr><td><b>${esc(m)}</b></td>${cells}</tr>`;
  }).join("");

  return `<table class="mini">
    <thead><tr><th>模块</th>${YEARS.map(y => `<th class="num-col">${y}</th>`).join("")}</tr></thead>
    <tbody>${rowsHtml}</tbody>
  </table>`;
}

function renderDashboard() {
  const s = Store.stats();
  document.getElementById("statCards").innerHTML = [
    [s.total, `题库总题数（已核验 ${s.verifiedTotal}）`],
    [s.done, "有效作答流水（次）"],
    [s.rate + "%", "累计总正确率"],
    [`${s.wrong} / ${s.unmastered}`, "错题总数 / 未掌握"],
    [s.due, "今日到期需复习"],
    [s.avgSec ? (s.avgSec + "s") : "—", "平均单题用时"]
  ].map(([n, l]) => `<div class="card"><div class="num">${n}</div><div class="label">${l}</div></div>`).join("");

  const agg = moduleAgg();
  makeChart("chartModule", {
    tooltip: { trigger: "axis" },
    legend: { data: ["题库题数", "正确率%"], bottom: 0 },
    grid: { left: 45, right: 45, top: 30, bottom: 65 },
    xAxis: { type: "category", data: agg.map(a => a.module), axisLabel: { interval: 0, rotate: 15 } },
    yAxis: [
      { type: "value", name: "题数", minInterval: 1 },
      { type: "value", name: "正确率%", max: 100 }
    ],
    series: [
      { name: "题库题数", type: "bar", data: agg.map(a => a.qCount), itemStyle: { color: "#7c93ff" } },
      { name: "正确率%", type: "line", yAxisIndex: 1, data: agg.map(a => a.rate), itemStyle: { color: "#1e7e34" },
        label: { show: true, position: "top", formatter: "{c}%" } }
    ]
  });

  const matrixWrap = document.getElementById("dashMatrixWrap");
  if (matrixWrap) matrixWrap.innerHTML = buildModuleYearMatrixHtml();

  document.getElementById("dashTip").textContent = s.total === 0
    ? "题库为空：请到「历年真题库」点击「恢复内置核验真题库（72题）」或导入 Excel 题库总表 CSV。"
    : `已内置加载 ${s.total} 道六大模块核验真题；刷题后可随时点击右上角「导出作答记录 CSV」粘贴到 Excel「作答记录」A:G 自动更新全表统计。`;
}

function renderBankList(list) {
  const all = Store.bank();
  const verifiedCnt = all.filter(q => (q.verified || "已核验") === "已核验").length;
  document.getElementById("bankCount").textContent = all.length;
  const verEl = document.getElementById("bankVerifiedCount");
  if (verEl) verEl.textContent = verifiedCnt;
  const matchEl = document.getElementById("filterMatchCount");
  if (matchEl) matchEl.textContent = list.length;

  const box = document.getElementById("bankList");
  if (!list.length) {
    box.innerHTML = '<div class="panel"><p class="tip">无匹配题目，请调整筛选条件或点击「重置」。</p></div>';
    return;
  }
  const matMap = Store.materialsMap();

  box.innerHTML = list.map(q => {
    const mat = q.materialId ? matMap[q.materialId] : null;
    const verCls = q.verified === "已核验" ? "green" : (q.verified === "存疑" ? "red" : "amber");
    return `<div class="qcard">
      <div class="qmeta">
        <b>${esc(q.id)}</b> ｜ ${esc(q.year)} · ${esc(q.paper)} · 第${esc(q.num)}题 ｜
        <span class="badge">${esc(q.module)}</span>
        ${q.kpId ? `<span class="badge">${esc(q.kpId)} · ${esc(q.kpName || q.sub)}</span>` : `<span class="badge">${esc(q.sub)}</span>`}
        <span class="badge ${verCls}">${esc(q.verified || "已核验")}</span>
        ${q.materialId ? `<span class="badge amber">材料 ${esc(q.materialId)}</span>` : ""}
      </div>
      ${mat && !q.stem.includes("【材料】") ? `<div class="material-box"><span class="mat-tag">📄 共用材料（${esc(mat.material_id)}）</span>${esc(mat.text)}</div>` : ""}
      <div class="qstem">${esc(q.stem)}</div>
      <div class="row" style="font-size:14px;margin-bottom:6px;">
        ${["A", "B", "C", "D"].map(k => `<span style="margin-right:14px;"><b>${k}.</b> ${esc(q.options[k])}</span>`).join("")}
      </div>
      <details class="bank-detail">
        <summary>查看标准答案、解题方法与深度解析</summary>
        <div style="margin-top:8px;">
          <span class="badge green">正确答案：${esc(q.answer)}</span>
          ${q.sourceType ? `<span class="badge">${esc(q.sourceType)}</span>` : ""}
          ${q.source ? `<span class="badge">${esc(q.source)}</span>` : ""}
          ${q.method ? `<div class="method-box">💡 解题方法：${esc(q.method)}</div>` : ""}
          <div class="analysis-box">${esc(q.analysis || "暂无解析")}</div>
        </div>
      </details>
    </div>`;
  }).join("");
}

function renderWrongList() {
  const allWrong = Store.wrongList();
  const dueCnt = Store.dueList().length;
  const dueEl = document.getElementById("dueCountBadge");
  if (dueEl) dueEl.textContent = dueCnt;
  const logCntEl = document.getElementById("logTotalCount");
  if (logCntEl) logCntEl.textContent = Store.logs().length;

  const fMastery = document.getElementById("wFilterMastery") ? document.getElementById("wFilterMastery").value : "";
  const fStatus = document.getElementById("wFilterStatus") ? document.getElementById("wFilterStatus").value : "";
  const list = allWrong.filter(r => (!fMastery || r.mastery === fMastery) && (!fStatus || r.status === fStatus));

  const box = document.getElementById("wrongList");
  if (!list.length) {
    box.innerHTML = '<div class="panel"><p class="tip">当前筛选下暂无错题记录。快去「模拟练习」刷题检验吧！</p></div>';
    return;
  }

  box.innerHTML = list.map(r => {
    const mCls = r.mastery === "已掌握" ? "green" : (r.mastery === "基本掌握" ? "amber" : "red");
    const stCls = r.status === "完成" ? "green" : (r.status === "到期" ? "red" : "amber");
    return `<div class="qcard" data-qid="${esc(r.qid)}">
      <div class="qmeta">
        <b>#${r.seq} ｜ ${esc(r.qid)}</b> ｜ ${esc(r.year)} · ${esc(r.paper)} · ${esc(r.module)} · ${esc(r.kpId ? (r.kpId + " " + r.kpName) : r.kpName)}
        ｜ 最近作答：${esc(r.lastTime || r.ts)}
      </div>
      <div class="qstem" style="font-size:14.5px;">${esc(r.stem)}</div>
      <div class="row" style="margin-bottom:8px;">
        <span class="badge red">最近错选：${esc(r.lastWrongAns || r.my)}</span>
        <span class="badge green">正确答案：${esc(r.correct)}</span>
        <span class="badge">作答 ${r.attempts || 1} 次 / 错 ${r.wrongCount || 1} 次</span>
        <span class="badge">错后连续答对：<b>${r.streak || 0}</b> 次</span>
        <span class="badge ${mCls}">掌握程度：${esc(r.mastery)}</span>
        <span class="badge">间隔 ${r.interval} 天 → 下次复习：${esc(r.nextReview)}</span>
        <span class="badge ${stCls}">状态：${esc(r.status)}</span>
      </div>
      ${r.method ? `<div class="method-box" style="margin-bottom:8px;">💡 解题思路：${esc(r.method)}</div>` : ""}
      <div class="row">
        <label>错误原因（对标字典6类）
          <select class="wReason">
            <option value="">未标注</option>
            ${REASONS.map(x => `<option value="${x}" ${r.reason === x ? "selected" : ""}>${x}</option>`).join("")}
          </select>
        </label>
        <label>连续答对次数调整
          <select class="wStreak">
            ${[0, 1, 2, 3].map(n => `<option value="${n}" ${Number(r.streak || 0) === n ? "selected" : ""}>${n} 次 (${calcMastery(n)})</option>`).join("")}
          </select>
        </label>
      </div>
    </div>`;
  }).join("");

  box.querySelectorAll(".qcard").forEach(card => {
    const qid = card.dataset.qid;
    card.querySelector(".wReason").onchange = e => {
      Store.patchRecord(qid, { reason: e.target.value });
    };
    card.querySelector(".wStreak").onchange = e => {
      Store.patchRecord(qid, { streak: Number(e.target.value) });
      renderWrongList();
    };
  });
}

function renderAnalysis() {
  const wrong = Store.wrongList();
  const reasonData = REASONS.map(x => ({ name: x, value: wrong.filter(r => r.reason === x).length }))
    .concat([{ name: "未标注", value: wrong.filter(r => !r.reason).length }])
    .filter(d => d.value > 0);

  makeChart("chartReason", {
    tooltip: { trigger: "item" },
    legend: { bottom: 0 },
    series: [{
      type: "pie",
      radius: ["35%", "62%"],
      center: ["50%", "45%"],
      data: reasonData.length ? reasonData : [{ name: "暂无错题", value: 1 }],
      label: { formatter: "{b}: {c}" }
    }]
  });

  const agg = moduleAgg();
  makeChart("chartWrong", {
    tooltip: { trigger: "axis" },
    legend: { data: ["错题数", "未掌握错题数"], bottom: 0 },
    grid: { left: 40, right: 20, top: 30, bottom: 65 },
    xAxis: { type: "category", data: agg.map(a => a.module), axisLabel: { interval: 0, rotate: 15 } },
    yAxis: { type: "value", minInterval: 1 },
    series: [
      { name: "错题数", type: "bar", data: agg.map(a => a.wrong), itemStyle: { color: "#e06666" } },
      { name: "未掌握错题数", type: "bar", data: agg.map(a => a.unmastered), itemStyle: { color: "#c00000" } }
    ]
  });

  // 1. 年度统计表（对标 Excel「年度统计」）
  const yRows = yearAgg();
  const yWrap = document.getElementById("yearStatTable");
  if (yWrap) {
    yWrap.innerHTML = `<table class="mini">
      <thead>
        <tr><th>年份</th><th>模块体系</th><th class="num-col">题库题数</th><th class="num-col">已核验题数</th><th class="num-col">作答次数</th><th class="num-col">答对次数</th><th class="num-col">正确率</th><th class="num-col">错题数</th><th class="num-col">未掌握错题数</th><th class="num-col">平均用时(秒)</th></tr>
      </thead>
      <tbody>
        ${yRows.map(r => `<tr>
          <td class="num-col"><b>${r.year}</b></td>
          <td>${r.sys}</td>
          <td class="num-col">${r.qCount}</td>
          <td class="num-col">${r.verifiedCount}</td>
          <td class="num-col">${r.done}</td>
          <td class="num-col">${r.right}</td>
          <td class="num-col">${r.rate}</td>
          <td class="num-col">${r.wrong}</td>
          <td class="num-col">${r.unmastered}</td>
          <td class="num-col">${r.avgSec}</td>
        </tr>`).join("")}
      </tbody>
    </table>`;
  }

  // 2. 知识点库统计表（对标 Excel「知识点库」24个考点）
  const kps = Store.knowledgePoints();
  const validLogs = Store.logs().filter(l => l.result === "对" || l.result === "错");
  const bank = Store.bank();
  const kpWrap = document.getElementById("kpStatTable");
  if (kpWrap) {
    kpWrap.innerHTML = `<table class="mini">
      <thead>
        <tr><th>考点ID</th><th>模块</th><th>二级考点</th><th>常用解题方法</th><th>易错点</th><th class="num-col">题数</th><th class="num-col">作答次数</th><th class="num-col">答对次数</th><th class="num-col">正确率</th><th class="num-col">错题数</th></tr>
      </thead>
      <tbody>
        ${kps.map(kp => {
          const qCnt = bank.filter(q => q.kpId === kp.id).length;
          const kLogs = validLogs.filter(l => l.kpId === kp.id);
          const done = kLogs.length;
          const right = kLogs.filter(l => l.result === "对").length;
          const rate = done ? (Math.round(right / done * 1000) / 10 + "%") : "—";
          const wCnt = wrong.filter(w => w.kpId === kp.id).length;
          return `<tr>
            <td class="num-col"><b>${esc(kp.id)}</b></td>
            <td>${esc(kp.module)}</td>
            <td><b>${esc(kp.name)}</b></td>
            <td>${esc(kp.method)}</td>
            <td>${esc(kp.pitfall)}</td>
            <td class="num-col">${qCnt}</td>
            <td class="num-col">${done}</td>
            <td class="num-col">${right}</td>
            <td class="num-col">${rate}</td>
            <td class="num-col">${wCnt}</td>
          </tr>`;
        }).join("")}
      </tbody>
    </table>`;
  }
}

function buildReportText() {
  const s = Store.stats();
  const agg = moduleAgg();
  const weak = agg.filter(a => a.done > 0).sort((a, b) => a.rate - b.rate)[0];
  const lines = [
    `================ 国考行测 · 智能错题本（数据底库 v1）阶段性学习报告 ================`,
    `生成日期：${todayStr()}`,
    `题库规模：共 ${s.total} 题（已核验 ${s.verifiedTotal} 题）`,
    `作答统计：累计有效作答 ${s.done} 次，答对 ${s.right} 次，总正确率 ${s.rate}%，平均用时 ${s.avgSec || 0} 秒/题`,
    `错题与复习：累计错题 ${s.wrong} 题，其中未掌握 ${s.unmastered} 题，今日到期需复习 ${s.due} 题`,
    "",
    "【各模块作答明细】",
    ...agg.map(a => `- ${a.module}：题库 ${a.qCount} 题 ｜ 作答 ${a.done} 次 ｜ 正确率 ${a.rate}% ｜ 错题 ${a.wrong} 题（未掌握 ${a.unmastered} 题）`),
    "",
    weak ? `【薄弱模块预警】当前「${weak.module}」正确率最低（${weak.rate}%），建议在「错题与复习计划」中优先重练该模块未掌握错题。` : "【学习建议】请先在「模拟练习」中完成至少一轮测试以生成薄弱点诊断。",
    "",
    "【与 Excel 数据底库 v1 双向同步指南】",
    "1. 网页 → Excel 作答记录：点击顶部或错题页「导出作答记录 CSV」，打开下载的 CSV 复制数据行，粘贴到 Excel「作答记录」工作表 A:G 列（蓝色表头列）的第一个空行；Excel 的「错题记录」「复习计划」「年度统计」「模块统计」「知识点库」将全部通过公式自动重算更新！",
    "2. Excel → 网页题库：在 Excel「题库总表」蓝色表头列新增或修改题目后，另存为 CSV，在网页「历年真题库」点击「导入题库 CSV」即可无损合并（题目ID为空的预留行自动忽略）。"
  ];
  return lines.join("\n");
}

function renderReport() {
  const s = Store.stats();
  const agg = moduleAgg();
  document.getElementById("reportBody").innerHTML = `
    <p>生成日期：<b>${todayStr()}</b> ｜ 题库总题数 <b>${s.total}</b>（已核验 <b>${s.verifiedTotal}</b>）｜ 有效作答 <b>${s.done}</b> 次 ｜ 总正确率 <b>${s.rate}%</b> ｜ 错题 <b>${s.wrong}</b>（未掌握 <b>${s.unmastered}</b> / 到期 <b>${s.due}</b>）</p>
    <div class="table-scroll">
      <table class="mini">
        <thead><tr><th>模块</th><th class="num-col">题库题数</th><th class="num-col">作答次数</th><th class="num-col">答对次数</th><th class="num-col">正确率</th><th class="num-col">错题数</th><th class="num-col">未掌握错题数</th><th class="num-col">平均用时(秒)</th></tr></thead>
        <tbody>
          ${agg.map(a => `<tr>
            <td><b>${a.module}</b></td>
            <td class="num-col">${a.qCount}</td>
            <td class="num-col">${a.done}</td>
            <td class="num-col">${a.right}</td>
            <td class="num-col">${a.rate}%</td>
            <td class="num-col">${a.wrong}</td>
            <td class="num-col">${a.unmastered}</td>
            <td class="num-col">${a.avgSec || "—"}</td>
          </tr>`).join("")}
        </tbody>
      </table>
    </div>
    <div class="analysis-box" style="margin-top:14px;"><b>📊 Excel 数据底库 v1（11张工作表）双向同步流程：</b>
1. <b>题库 → 网页</b>：在 Excel「题库总表」蓝色表头列填写或修改题目，另存为 CSV 后在网页「历年真题库」导入（题目ID为空的预留行自动忽略）。
2. <b>网页 → 作答记录</b>：在网页刷题后，点击右上角「📥 导出作答记录 CSV」，将导出的 A:G 七列流水（记录ID、作答时间、题目ID、所选答案、用时、模式、错因）粘贴到 Excel「作答记录」A:G 的第一个空行。
3. <b>全表公式自动更新</b>：粘贴后，Excel 中的「错题记录」「复习计划」「年度统计」「模块统计（含模块×年份矩阵）」「知识点库」全部自动联动更新，无需手工修改灰底公式列。</div>`;
}
