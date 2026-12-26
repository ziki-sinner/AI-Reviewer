"use strict";
const XLSX = require("xlsx");

function norm(s) {
  return String(s == null ? "" : s)
    .normalize("NFKC")
    .replace(/\s+/g, "")
    .replace(/[\u200b-\u200d\ufeff]/g, "");
}

function parseLoc(loc) {
  const s = String(loc || "");
  const i = s.lastIndexOf("!");
  if (i <= 0) return { sheet: "", addr: "" };
  const addr = s.slice(i + 1).trim().toUpperCase();
  const m = /^([A-Z]+)(\d+)$/.exec(addr);
  return { sheet: s.slice(0, i).trim(), addr, col: m ? m[1] : "", row: m ? Number(m[2]) : 0 };
}

function bigrams(s) {
  const set = new Set();
  for (let i = 0; i < s.length - 1; i++) set.add(s.slice(i, i + 2));
  return set;
}

function commonCount(a, b) {
  const A = bigrams(a);
  const B = bigrams(b);
  let n = 0;
  for (const x of A) if (B.has(x)) n++;
  return n;
}

function findRule(dim, ruleId) {
  if (!dim || !ruleId) return null;
  return (dim.rules || []).find((r) => r.id === ruleId) || null;
}

/**
 * 把 gaps 与扣分明细合并成统一的问题卡片列表：
 * 每条卡片包含 原文 / 问题点 / 修改建议 / 优先级 / 位置 / 规则编号 / 维度 / 扣分。
 */
function buildIssues(result, rubric) {
  const dims = (rubric && rubric.dimensions) || [];
  const dimById = new Map(dims.map((d) => [d.id, d]));
  const deductions = [];
  for (const s of (result && result.scores) || []) {
    const dim = dimById.get(s.dimension_id);
    for (const d of s.deductions || []) {
      const rule = findRule(dim, d.rule_id);
      deductions.push({
        dimensionId: s.dimension_id || "",
        dimensionName: s.dimension || (dim && dim.name) || "",
        ruleId: d.rule_id || "",
        ruleDesc: rule ? rule.desc || "" : "",
        points: Number(d.points) || 0,
        reason: d.reason || "",
        loc: d.loc || "",
        quote: d.quote || "",
        used: false
      });
    }
  }

  const gaps = Array.isArray(result && result.gaps) ? result.gaps : [];
  const issues = [];
  for (const g of gaps) {
    const gl = norm(g.loc);
    const gq = norm(g.quote);
    const gtext = norm(`${g.current || ""}${g.requirement || ""}${g.suggestion || ""}`);
    let best = null;
    let bestScore = 0;
    const isTip = g.severity === "提示";
    for (const d of deductions) {
      if (isTip) break;
      if (d.used) continue;
      if (norm(d.loc) !== gl) continue;
      let sc = 10;
      const dq = norm(d.quote);
      if (gq && dq && gq === dq) sc += 10;
      else if (gq && dq && (dq.includes(gq) || gq.includes(dq))) sc += 6;
      else if (!gq && !dq) sc += 2;
      const dtext = norm(`${d.reason || ""}${d.ruleDesc || ""}`);
      if (dtext && gtext) sc += Math.min(6, commonCount(dtext, gtext));
      if (sc > bestScore) {
        bestScore = sc;
        best = d;
      }
    }
    if (best && bestScore >= 12) best.used = true;
    else best = null;
    issues.push({
      id: g.id || "G-" + String(issues.length + 1).padStart(2, "0"),
      gapId: g.id || "",
      severity: g.severity === "提示" ? "提示" : "一般问题",
      type: g.type || "其他",
      dimensionId: best ? best.dimensionId : "",
      dimensionName: best ? best.dimensionName : "",
      ruleId: best ? best.ruleId : "",
      ruleDesc: best ? best.ruleDesc : "",
      points: best ? best.points : 0,
      loc: g.loc || (best && best.loc) || "",
      quote: g.quote != null ? String(g.quote) : "",
      requirement: g.requirement || "",
      current: g.current || "",
      suggestion: g.suggestion || "",
      source: "gap"
    });
  }

  let extra = 0;
  for (const d of deductions) {
    if (d.used) continue;
    extra++;
    issues.push({
      id: "D-" + String(extra).padStart(2, "0"),
      gapId: "",
      severity: "一般问题",
      type: "扣分项",
      dimensionId: d.dimensionId,
      dimensionName: d.dimensionName,
      ruleId: d.ruleId,
      ruleDesc: d.ruleDesc,
      points: d.points,
      loc: d.loc,
      quote: d.quote,
      requirement: d.ruleDesc || "",
      current: d.reason,
      suggestion: "请对照上述标准要求，核实并补充/修正本位置内容。",
      source: "deduction"
    });
  }
  return issues;
}

function buildStats(result, issues, rubric) {
  const list = Array.isArray(issues) ? issues : [];
  const dims = (rubric && rubric.dimensions) || [];
  const byDim = {};
  for (const d of dims) byDim[d.id] = { id: d.id, name: d.name, count: 0, general: 0, tips: 0 };
  for (const i of list) {
    if (!i.dimensionId || !byDim[i.dimensionId]) continue;
    byDim[i.dimensionId].count++;
    if (i.severity === "提示") byDim[i.dimensionId].tips++;
    else byDim[i.dimensionId].general++;
  }
  const locs = new Set();
  const rows = new Set();
  for (const i of list) {
    const l = parseLoc(i.loc);
    if (!l.addr) continue;
    locs.add(norm(i.loc));
    if (l.row) rows.add(l.row);
  }
  return {
    total: list.length,
    general: list.filter((i) => i.severity !== "提示").length,
    tips: list.filter((i) => i.severity === "提示").length,
    cells: locs.size,
    rows: rows.size,
    deductions: (result && Array.isArray(result.scores)
      ? result.scores.reduce((n, s) => n + ((s && s.deductions && s.deductions.length) || 0), 0)
      : 0),
    byDim
  };
}

function bigramSet(s) {
  const t = norm(s);
  const set = new Set();
  for (let i = 0; i < t.length - 1; i++) set.add(t.slice(i, i + 2));
  return set;
}

function similarity(a, b) {
  const A = bigramSet(a);
  const B = bigramSet(b);
  if (!A.size && !B.size) return 1;
  if (!A.size || !B.size) return 0;
  let n = 0;
  for (const x of A) if (B.has(x)) n++;
  return (2 * n) / (A.size + B.size);
}

function locAddr(loc) {
  const l = parseLoc(loc);
  return l.addr ? l.addr.toUpperCase() : "";
}

/**
 * 比较上一轮与本轮问题清单：按“位置 + 规则编号（提示项按类型）”匹配，
 * 返回 { fixed, remaining, added } 三类问题。
 */
function diffIssues(prevIssues, nextIssues) {
  const prev = Array.isArray(prevIssues) ? prevIssues : [];
  const next = Array.isArray(nextIssues) ? nextIssues : [];
  const used = new Set();
  const fixed = [];
  const remaining = [];
  const added = [];
  prev.forEach((p) => {
    const pa = locAddr(p.loc);
    let best = -1;
    let bestScore = 0;
    next.forEach((n, ni) => {
      if (used.has(ni)) return;
      const na = locAddr(n.loc);
      const sameAddr = pa && na ? pa === na : norm(p.loc) === norm(n.loc);
      if (!sameAddr) return;
      const pr = String(p.ruleId || "").trim();
      const nr = String(n.ruleId || "").trim();
      if (pr || nr) {
        if (pr !== nr) return;
      }
      let score = 5;
      if (pr && nr) score += 4;
      else score += 2;
      if (p.type && n.type && p.type === n.type) score += 1;
      score += 3 * similarity(p.current, n.current);
      score += similarity(p.suggestion, n.suggestion);
      if (score > bestScore) {
        bestScore = score;
        best = ni;
      }
    });
    if (best >= 0) {
      used.add(best);
      remaining.push({ ...next[best], prevId: p.id });
    } else {
      fixed.push(p);
    }
  });
  next.forEach((n, ni) => {
    if (!used.has(ni)) added.push(n);
  });
  return { fixed, remaining, added };
}

function esc(s) {
  return String(s == null ? "" : s)
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;");
}

function gradeClass(grade) {
  const g = String(grade || "");
  if (g.startsWith("A")) return "g-a";
  if (g.startsWith("B")) return "g-b";
  if (g.startsWith("C")) return "g-c";
  if (g.startsWith("D")) return "g-d";
  if (g.startsWith("E")) return "g-e";
  return "g-d";
}

function buildHtmlReport(session, rubric) {
  const r = session.result || {};
  const issues = Array.isArray(session.issues) && session.issues.length ? session.issues : buildIssues(r, rubric);
  const stats = buildStats(r, issues, rubric);
  const time = session.createdAt ? new Date(session.createdAt).toLocaleString("zh-CN") : "";
  const dims = (r.scores || [])
    .map((s) => {
      const pct = s.max ? Math.max(0, Math.min(100, (Number(s.score) / Number(s.max)) * 100)) : 0;
      const cls = Number(s.score) <= 0 ? "bar zero" : pct < 60 ? "bar low" : "bar";
      return `<div class="dim">
        <div class="dim-top"><span class="dim-name">${esc(s.dimension_id)} ${esc(s.dimension)}</span><span class="dim-score">${esc(s.score)} / ${esc(s.max)}</span></div>
        <div class="track"><div class="${cls}" style="width:${pct.toFixed(1)}%"></div></div>
      </div>`;
    })
    .join("");

  const rounds = Array.isArray(session.rounds) ? session.rounds : [];
  const hasRounds = rounds.length >= 2;
  const latestRound = rounds.length ? rounds[rounds.length - 1] : null;
  const changes = latestRound && Array.isArray(latestRound.changes) ? latestRound.changes : [];

  const roundTable = hasRounds
    ? `<h2>复审对比（共 ${rounds.length} 轮）</h2>
  <table>
    <thead><tr><th style="width:10%">轮次</th><th style="width:20%">审核时间</th><th style="width:9%">总分</th><th style="width:16%">等级 / 结论</th><th style="width:12%">一般问题</th><th style="width:10%">提示</th><th style="width:23%">修改处数</th></tr></thead>
    <tbody>${rounds
      .map((rd) => {
        const rr = rd.result || {};
        const st = rd.stats || buildStats(rr, rd.issues || [], rubric);
        return `<tr>
          <td>第 ${esc(rd.n || "")} 轮</td>
          <td>${esc(rd.reviewedAt ? new Date(rd.reviewedAt).toLocaleString("zh-CN") : "")}</td>
          <td class="num">${esc(rr.total)}</td>
          <td><span class="grade ${gradeClass(rr.grade)}">${esc(rr.grade || "")}</span><div class="muted small">${esc(rr.audit_result || "")}</div></td>
          <td class="num">${esc(st.general)}</td>
          <td class="num">${esc(st.tips)}</td>
          <td class="num">${rd.n === 1 ? "—" : esc((rd.changes || []).length)}</td>
        </tr>`;
      })
      .join("")}</tbody>
  </table>`
    : "";

  const diff = latestRound && latestRound.diff ? latestRound.diff : null;
  const diffDetail = diff
    ? `<div class="diff-summary">较上一轮：<b class="ok">已修复 ${diff.fixed.length} 项</b>　<b class="warn">仍存在 ${diff.remainingCount} 项</b>　<b class="bad">新增 ${diff.added.length} 项</b></div>
  ${
    diff.fixed.length
      ? `<div class="diff-list"><div class="diff-title ok">已修复</div>${diff.fixed
          .map(
            (it) =>
              `<div class="diff-item"><span class="loc">${esc(it.loc || "")}</span>${esc(it.id || "")} ${esc(it.severity || "")}${it.ruleId ? " " + esc(it.ruleId) : ""}：${esc(it.current || "")}</div>`
          )
          .join("")}</div>`
      : ""
  }
  ${
    diff.added.length
      ? `<div class="diff-list"><div class="diff-title bad">本轮新增</div>${diff.added
          .map(
            (it) =>
              `<div class="diff-item"><span class="loc">${esc(it.loc || "")}</span>${esc(it.id || "")} ${esc(it.severity || "")}${it.ruleId ? " " + esc(it.ruleId) : ""}：${esc(it.current || "")}</div>`
          )
          .join("")}</div>`
      : ""
  }`
    : "";

  const changeSection = changes.length
    ? `<h2>本次修改记录（第 ${esc(latestRound.n)} 轮前，共 ${changes.length} 处）</h2>
  <table>
    <thead><tr><th style="width:10%">单元格</th><th style="width:45%">修改前</th><th style="width:45%">修改后</th></tr></thead>
    <tbody>${changes
      .map(
        (c) =>
          `<tr><td>${esc(c.addr)}</td><td class="before">${esc(c.before || "（空）")}</td><td class="after">${esc(c.after || "（空）")}</td></tr>`
      )
      .join("")}</tbody>
  </table>`
    : "";

  const dimRows = (result) => {
    const out = [];
    for (const s of result.scores || []) {
      const ds = s.deductions || [];
      if (!ds.length) {
        out.push(`<tr><td>${esc(s.dimension_id)} ${esc(s.dimension)}</td><td class="num">${esc(s.score)} / ${esc(s.max)}</td><td colspan="4" class="muted">无扣分</td></tr>`);
        continue;
      }
      ds.forEach((d, idx) => {
        const dim = (rubric.dimensions || []).find((x) => x.id === s.dimension_id);
        const rule = findRule(dim, d.rule_id);
        out.push(`<tr>
          ${idx === 0 ? `<td rowspan="${ds.length}">${esc(s.dimension_id)} ${esc(s.dimension)}</td>` : ""}
          <td class="num">${idx === 0 ? esc(s.score) + " / " + esc(s.max) : ""}</td>
          <td>${esc(d.rule_id || "")}${rule && rule.desc ? `<div class="muted small">${esc(rule.desc)}</div>` : ""}</td>
          <td class="num neg">${esc(d.points)}</td>
          <td>${esc(d.reason || "")}</td>
          <td>${esc(d.loc || "")}${d.quote ? `<div class="quote">“${esc(d.quote)}”</div>` : ""}</td>
        </tr>`);
      });
    }
    return out.join("");
  };

  const issueCards = issues.length
    ? issues
        .map((it, idx) => {
          const isTip = it.severity === "提示";
          const meta = [
            it.dimensionId ? `<span class="chip dim">${esc(it.dimensionId)} ${esc(it.dimensionName || "")}</span>` : "",
            it.ruleId ? `<span class="chip rule">${esc(it.ruleId)}</span>` : "",
            it.points ? `<span class="chip pts">${esc(it.points)} 分</span>` : "",
            it.type ? `<span class="chip type">${esc(it.type)}</span>` : ""
          ]
            .filter(Boolean)
            .join("");
          return `<article class="issue ${isTip ? "tip" : "general"}">
            <div class="issue-head">
              <span class="issue-id">${esc(it.id || "G-" + String(idx + 1).padStart(2, "0"))}</span>
              <span class="sev ${isTip ? "sev-tip" : "sev-general"}">${esc(it.severity)}</span>
              ${meta}
              <span class="loc">${esc(it.loc || "未定位")}</span>
            </div>
            <div class="field"><div class="k">原文</div><div class="v quote">${it.quote ? `“${esc(it.quote)}”` : "未找到（该单元格为空或未写）"}</div></div>
            <div class="field"><div class="k">问题点</div><div class="v">${esc(it.current || "—")}</div></div>
            ${it.requirement ? `<div class="field"><div class="k">标准要求</div><div class="v">${esc(it.requirement)}</div></div>` : ""}
            <div class="field suggestion"><div class="k">修改建议</div><div class="v">${esc(it.suggestion || "（模型未给出可直接写入的建议，请对照标准要求人工补充）")}</div></div>
          </article>`;
        })
        .join("")
    : `<div class="empty">未发现问题。</div>`;

  return `<!doctype html>
<html lang="zh-CN">
<head>
<meta charset="utf-8" />
<title>${esc(session.fileName || "审核报告")} · 审核报告</title>
<style>
  * { box-sizing: border-box; }
  html, body { margin: 0; padding: 0; background: #f2f4f7; color: #1c2430; font-family: "Segoe UI", "Microsoft YaHei", "PingFang SC", sans-serif; font-size: 13px; line-height: 1.6; }
  .page { max-width: 1080px; margin: 0 auto; padding: 28px 30px 40px; background: #fff; min-height: 100vh; }
  .top { display: flex; justify-content: space-between; align-items: flex-start; gap: 16px; border-bottom: 2px solid #1f2937; padding-bottom: 14px; }
  .title { font-size: 22px; font-weight: 700; letter-spacing: 0.01em; }
  .sub { color: #6b7482; font-size: 12px; margin-top: 4px; }
  .meta { text-align: right; color: #6b7482; font-size: 12px; line-height: 1.8; }
  .overview { display: flex; gap: 20px; align-items: stretch; margin: 18px 0 8px; }
  .score-box { flex: none; width: 168px; border: 1px solid #e4e7ec; border-radius: 12px; padding: 14px 16px; text-align: center; background: #fbfcfe; }
  .score-num { font-size: 42px; font-weight: 700; line-height: 1.05; }
  .score-max { font-size: 12px; color: #6b7482; }
  .grade { display: inline-block; margin-top: 8px; padding: 3px 12px; border-radius: 20px; font-size: 12px; font-weight: 700; }
  .g-a { background: #e7f5ec; color: #1d7a46; } .g-b { background: #eaf0ff; color: #2f5bd7; }
  .g-c { background: #fdf3e3; color: #9a5b00; } .g-d { background: #fdeceb; color: #b42318; } .g-e { background: #fdeceb; color: #b42318; }
  .ov-main { flex: 1; min-width: 0; }
  .audit-result { font-size: 16px; font-weight: 700; margin-bottom: 4px; }
  .summary { font-size: 13.5px; color: #333c49; margin-bottom: 10px; }
  .stats { display: flex; flex-wrap: wrap; gap: 8px; }
  .stat { border: 1px solid #e4e7ec; border-radius: 8px; padding: 5px 10px; font-size: 12px; color: #4b5563; background: #fff; }
  .stat b { color: #1c2430; font-size: 14px; margin-right: 3px; }
  .stat.g b { color: #b42318; } .stat.t b { color: #9a5b00; }
  .dims { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10px 22px; margin: 14px 0 20px; }
  .dim-top { display: flex; justify-content: space-between; font-size: 12.5px; margin-bottom: 4px; gap: 8px; }
  .dim-name { font-weight: 600; } .dim-score { font-variant-numeric: tabular-nums; color: #4b5563; flex: none; }
  .track { height: 6px; background: #edf0f5; border-radius: 4px; overflow: hidden; }
  .bar { height: 100%; background: #3a6df0; } .bar.low { background: #d97706; } .bar.zero { background: #c2412d; }
  h2 { font-size: 15px; margin: 24px 0 10px; padding-left: 9px; border-left: 4px solid #2f5bd7; }
  table { width: 100%; border-collapse: collapse; font-size: 12px; }
  th, td { border: 1px solid #e4e7ec; padding: 6px 8px; text-align: left; vertical-align: top; }
  th { background: #f7f8fa; font-weight: 600; color: #4b5563; }
  td.num { text-align: right; font-variant-numeric: tabular-nums; white-space: nowrap; }
  td.neg { color: #b42318; font-weight: 600; }
  .muted { color: #6b7482; } .small { font-size: 11px; } .quote { color: #6b7482; margin-top: 2px; }
  .issue { border: 1px solid #e4e7ec; border-left: 4px solid #b42318; border-radius: 8px; padding: 10px 13px; margin-bottom: 10px; break-inside: avoid; background: #fff; }
  .issue.tip { border-left-color: #d97706; }
  .issue-head { display: flex; flex-wrap: wrap; align-items: center; gap: 6px; margin-bottom: 7px; }
  .issue-id { font-weight: 700; font-size: 12.5px; }
  .sev { font-size: 11px; font-weight: 700; padding: 1px 8px; border-radius: 10px; }
  .sev-general { background: #fdeceb; color: #b42318; } .sev-tip { background: #fdf3e3; color: #9a5b00; }
  .chip { font-size: 11px; padding: 1px 7px; border-radius: 10px; background: #f1f3f7; color: #4b5563; }
  .chip.pts { background: #fdeceb; color: #b42318; font-weight: 600; }
  .loc { margin-left: auto; font-size: 11.5px; color: #6b7482; font-family: Consolas, monospace; }
  .field { display: flex; gap: 8px; margin-top: 4px; }
  .field .k { flex: none; width: 54px; color: #6b7482; font-size: 12px; }
  .field .v { flex: 1; min-width: 0; white-space: pre-wrap; overflow-wrap: anywhere; }
  .field.suggestion .v { background: #f0f7ff; border-radius: 6px; padding: 5px 8px; color: #143a7a; }
  .empty { color: #6b7482; padding: 14px; border: 1px dashed #d5dae2; border-radius: 8px; text-align: center; }
  .diff-summary { margin: 8px 0 10px; font-size: 12.5px; color: #333c49; }
  .diff-summary .ok, .diff-title.ok { color: #1d7a46; } .diff-summary .warn, .diff-title.warn { color: #9a5b00; } .diff-summary .bad, .diff-title.bad { color: #b42318; }
  .diff-list { margin: 6px 0 12px; }
  .diff-title { font-size: 12px; font-weight: 700; margin-bottom: 4px; }
  .diff-item { font-size: 12px; padding: 4px 0; border-bottom: 1px dashed #eef1f6; }
  .diff-item .loc { margin-right: 6px; }
  td.before { background: #fff7f6; white-space: pre-wrap; } td.after { background: #f2fbf5; white-space: pre-wrap; }
  .foot { margin-top: 26px; padding-top: 10px; border-top: 1px solid #e4e7ec; color: #8a93a0; font-size: 11.5px; }
  @media print {
    html, body { background: #fff; }
    .page { max-width: none; padding: 8mm 10mm; }
    .issue, tr, .score-box { break-inside: avoid; }
    h2 { break-after: avoid; }
  }
</style>
</head>
<body>
<div class="page">
  <div class="top">
    <div>
      <div class="title">工作方法说明书审核报告</div>
      <div class="sub">${esc(session.fileName || "")}　|　工作表：${esc(session.sheet || "")}　|　规则版本：${esc(session.rubricVersion || (rubric && rubric.version) || "")}</div>
    </div>
    <div class="meta">
      <div>审核时间：${esc(time)}</div>
      <div>模型：${esc(session.model || "-")}</div>
    </div>
  </div>

  <div class="overview">
    <div class="score-box">
      <div class="score-num">${esc(r.total)}</div>
      <div class="score-max">/ 100 分</div>
      <div class="grade ${gradeClass(r.grade)}">${esc(r.grade || "")}</div>
    </div>
    <div class="ov-main">
      <div class="audit-result">审核结果：${esc(r.audit_result || "-")}</div>
      <div class="summary">${esc(r.summary || "")}</div>
      <div class="stats">
        <div class="stat"><b>${stats.total}</b>问题总数</div>
        <div class="stat g"><b>${stats.general}</b>一般问题</div>
        <div class="stat t"><b>${stats.tips}</b>提示</div>
        <div class="stat"><b>${stats.cells}</b>涉及单元格</div>
        <div class="stat"><b>${stats.rows}</b>涉及行</div>
      </div>
    </div>
  </div>

  <div class="dims">${dims}</div>

  ${roundTable}
  ${diffDetail}
  ${changeSection}

  <h2>问题与修改建议清单（${issues.length} 项）</h2>
  ${issueCards}

  <h2>评分与扣分明细</h2>
  <table>
    <thead><tr><th style="width:17%">维度</th><th style="width:8%">得分</th><th style="width:19%">规则</th><th style="width:7%">扣分</th><th style="width:27%">扣分原因</th><th style="width:22%">位置 / 原文</th></tr></thead>
    <tbody>${dimRows(r)}</tbody>
  </table>

  <div class="foot">本报告由 AI 辅助生成，仅作为说明书质量审核建议，最终由属地 / HSS 人工复核决定。评分规则版本 ${esc(session.rubricVersion || (rubric && rubric.version) || "")}。</div>
</div>
</body>
</html>`;
}

function buildXlsx(session, rubric) {
  const r = session.result || {};
  const issues = Array.isArray(session.issues) && session.issues.length ? session.issues : buildIssues(r, rubric);
  const stats = buildStats(r, issues, rubric);
  const wb = XLSX.utils.book_new();
  const rounds = Array.isArray(session.rounds) ? session.rounds : [];
  const latestRound = rounds.length ? rounds[rounds.length - 1] : null;
  const changes = latestRound && Array.isArray(latestRound.changes) ? latestRound.changes : [];
  const reviewedAt = latestRound && latestRound.reviewedAt ? latestRound.reviewedAt : session.createdAt;

  const ovRows = [
    ["项目", "内容"],
    ["文件", session.fileName || ""],
    ["工作表", session.sheet || ""],
    ["审核时间", reviewedAt ? new Date(reviewedAt).toLocaleString("zh-CN") : ""],
    ["模型", session.model || ""],
    ["规则版本", session.rubricVersion || (rubric && rubric.version) || ""],
    ["审核轮次", rounds.length || 1],
    ["修改处数", changes.length],
    ["总分", r.total],
    ["质量等级", r.grade || ""],
    ["审核结果", r.audit_result || ""],
    ["结论摘要", r.summary || ""],
    ["问题总数", stats.total],
    ["一般问题", stats.general],
    ["提示", stats.tips],
    ["涉及单元格", stats.cells]
  ];
  const wsOv = XLSX.utils.aoa_to_sheet(ovRows);
  wsOv["!cols"] = [{ wch: 14 }, { wch: 80 }];
  XLSX.utils.book_append_sheet(wb, wsOv, "审核概览");

  const issueRows = [
    ["序号", "优先级", "类型", "维度", "规则编号", "规则说明", "扣分", "位置", "原文", "问题点", "标准要求", "修改建议"]
  ];
  issues.forEach((it, idx) => {
    issueRows.push([
      it.id || idx + 1,
      it.severity || "",
      it.type || "",
      [it.dimensionId, it.dimensionName].filter(Boolean).join(" "),
      it.ruleId || "",
      it.ruleDesc || "",
      it.points || 0,
      it.loc || "",
      it.quote || "",
      it.current || "",
      it.requirement || "",
      it.suggestion || ""
    ]);
  });
  const wsIssues = XLSX.utils.aoa_to_sheet(issueRows);
  wsIssues["!cols"] = [{ wch: 8 }, { wch: 10 }, { wch: 12 }, { wch: 20 }, { wch: 12 }, { wch: 26 }, { wch: 7 }, { wch: 16 }, { wch: 26 }, { wch: 32 }, { wch: 30 }, { wch: 44 }];
  XLSX.utils.book_append_sheet(wb, wsIssues, "问题清单");

  const dimRows = [["维度编号", "维度", "得分", "满分", "扣分合计", "问题数", "通过情况"]];
  for (const s of r.scores || []) {
    const cnt = (s.deductions || []).length;
    const total = (s.deductions || []).reduce((n, d) => n + (Number(d.points) || 0), 0);
    dimRows.push([
      s.dimension_id,
      s.dimension,
      s.score,
      s.max,
      total,
      (stats.byDim[s.dimension_id] && stats.byDim[s.dimension_id].count) || cnt,
      Number(s.score) >= Number(s.max) ? "无扣分" : "有扣分"
    ]);
  }
  const wsDim = XLSX.utils.aoa_to_sheet(dimRows);
  wsDim["!cols"] = [{ wch: 10 }, { wch: 28 }, { wch: 8 }, { wch: 8 }, { wch: 10 }, { wch: 8 }, { wch: 10 }];
  XLSX.utils.book_append_sheet(wb, wsDim, "维度得分");

  const dedRows = [["维度", "规则编号", "扣分", "原因", "位置", "原文"]];
  for (const s of r.scores || []) {
    for (const d of s.deductions || []) {
      dedRows.push([
        `${s.dimension_id} ${s.dimension}`,
        d.rule_id || "",
        Number(d.points) || 0,
        d.reason || "",
        d.loc || "",
        d.quote || ""
      ]);
    }
  }
  if (dedRows.length === 1) dedRows.push(["", "", "", "无扣分", "", ""]);
  const wsDed = XLSX.utils.aoa_to_sheet(dedRows);
  wsDed["!cols"] = [{ wch: 24 }, { wch: 12 }, { wch: 7 }, { wch: 44 }, { wch: 16 }, { wch: 26 }];
  XLSX.utils.book_append_sheet(wb, wsDed, "扣分明细");

  if (rounds.length >= 2) {
    const rows = [["轮次", "审核时间", "总分", "质量等级", "审核结果", "一般问题", "提示", "相对上一轮修改处数", "已修复", "仍存在", "新增", "结论摘要"]];
    rounds.forEach((rd) => {
      const rr = rd.result || {};
      const st = rd.stats || buildStats(rr, rd.issues || [], rubric);
      const df = rd.diff || {};
      rows.push([
        `第 ${rd.n || ""} 轮`,
        rd.reviewedAt ? new Date(rd.reviewedAt).toLocaleString("zh-CN") : "",
        rr.total,
        rr.grade || "",
        rr.audit_result || "",
        st.general,
        st.tips,
        rd.n === 1 ? "—" : (rd.changes || []).length,
        df.fixed ? df.fixed.length : "",
        df.remainingCount != null ? df.remainingCount : "",
        df.added ? df.added.length : "",
        rr.summary || ""
      ]);
    });
    if (latestRound && latestRound.diff) {
      rows.push([]);
      rows.push(["本轮对比明细", "状态", "编号", "位置", "问题点", "修改建议"]);
      for (const it of latestRound.diff.fixed || []) rows.push(["", "已修复", it.id || "", it.loc || "", it.current || "", it.suggestion || ""]);
      for (const it of latestRound.diff.added || []) rows.push(["", "新增", it.id || "", it.loc || "", it.current || "", it.suggestion || ""]);
    }
    const wsRounds = XLSX.utils.aoa_to_sheet(rows);
    wsRounds["!cols"] = [{ wch: 10 }, { wch: 20 }, { wch: 8 }, { wch: 10 }, { wch: 22 }, { wch: 9 }, { wch: 7 }, { wch: 16 }, { wch: 8 }, { wch: 8 }, { wch: 8 }, { wch: 50 }];
    XLSX.utils.book_append_sheet(wb, wsRounds, "复审对比");
  }

  if (changes.length) {
    const chRows = [["单元格", "修改前", "修改后"]];
    for (const c of changes) chRows.push([c.addr || "", c.before || "", c.after || ""]);
    const wsCh = XLSX.utils.aoa_to_sheet(chRows);
    wsCh["!cols"] = [{ wch: 10 }, { wch: 60 }, { wch: 60 }];
    XLSX.utils.book_append_sheet(wb, wsCh, "修改记录");
  }

  return XLSX.write(wb, { type: "buffer", bookType: "xlsx" });
}

module.exports = { buildIssues, buildStats, buildHtmlReport, buildXlsx, parseLoc, diffIssues };
