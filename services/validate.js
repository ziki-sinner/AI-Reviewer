"use strict";
const workbook = require("./workbook.js");

const TYPES = new Set(["缺失", "不合规", "矛盾", "不可执行", "空洞", "高风险漏识", "证据不足", "错误", "其他"]);

function expectedAudit(total) {
  if (total >= 90) return "建议通过（优秀）";
  if (total >= 81) return "建议通过";
  if (total >= 70) return "少部分修改后可通过";
  if (total >= 60) return "存在较多问题（建议修改后复核）";
  return "强烈不建议通过（需人工复核）";
}

function normalize(s) {
  return String(s == null ? "" : s)
    .normalize("NFKC")
    .replace(/\s+/g, "")
    .replace(/[\u200b-\u200d\ufeff]/g, "");
}

function tryParseObjectsFrom(raw) {
  // 找出所有顶层平衡的 {...} 片段，从后往前尝试解析
  const objs = [];
  let depth = 0;
  let inStr = false;
  let esc = false;
  let start = -1;
  for (let i = 0; i < raw.length; i++) {
    const ch = raw[i];
    if (inStr) {
      if (esc) esc = false;
      else if (ch === "\\") esc = true;
      else if (ch === '"') inStr = false;
      continue;
    }
    if (ch === '"') {
      inStr = true;
    } else if (ch === "{") {
      if (depth === 0) start = i;
      depth++;
    } else if (ch === "}") {
      if (depth > 0) {
        depth--;
        if (depth === 0 && start >= 0) {
          objs.push(raw.slice(start, i + 1));
          start = -1;
        }
      }
    }
  }
  return objs;
}

function parseModelOutput(raw) {
  if (!raw || !String(raw).trim()) return { error: "模型未返回任何内容" };
  const text = String(raw);
  const candidates = [];
  const fenceRe = /```(?:json)?\s*([\s\S]*?)```/gi;
  let m;
  while ((m = fenceRe.exec(text))) candidates.push(m[1].trim());
  candidates.push(...tryParseObjectsFrom(text).reverse());
  for (const c of candidates) {
    if (!c) continue;
    try {
      const parsed = JSON.parse(c);
      if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) return { result: parsed, rawJson: c };
    } catch {}
  }
  return { error: "未能在模型输出中找到可解析的 JSON 代码块" };
}

function parseLoc(loc) {
  if (typeof loc !== "string") return null;
  const i = loc.lastIndexOf("!");
  if (i <= 0) return null;
  const sheet = loc.slice(0, i).trim();
  const addr = loc.slice(i + 1).trim().toUpperCase();
  if (!/^[A-Z]{1,3}[1-9]\d{0,4}$/.test(addr)) return null;
  return { sheet, addr };
}

function gradeFor(total, gradeLines) {
  const lines = (gradeLines || []).slice().sort((a, b) => b.min - a.min);
  for (const g of lines) if (total >= g.min) return g.grade;
  return lines.length ? lines[lines.length - 1].grade : "";
}

function buildRuleIndex(rubric) {
  const map = new Map();
  for (const dim of (rubric && rubric.dimensions) || []) {
    for (const rule of dim.rules || []) map.set(rule.id, { dim, rule });
  }
  return map;
}

function checkQuote(quote, addr, sheet, label, err) {
  const cellText = workbook.getCellText(sheet, addr);
  if (quote == null) {
    err(`${label} 缺少 quote 字段（无原文时写空字符串 ""）`);
    return false;
  }
  if (typeof quote !== "string") {
    err(`${label} 的 quote 必须是字符串`);
    return false;
  }
  if (quote.trim() === "") return true;
  const q = normalize(quote);
  if (!q) return true;
  if (!normalize(cellText).includes(q)) {
    err(`${label} 的 quote 在 ${addr} 单元格原文中找不到（原文：“${String(cellText).replace(/\s+/g, " ").slice(0, 40)}”，引用：“${quote.slice(0, 40)}”）`);
    return false;
  }
  return true;
}

/**
 * 校验模型输出的精简问题清单（summary + findings）。
 * 通过后由 deriveResult 在本地计算六项得分、总分、等级、审核结论与 GAP。
 */
function validateFindings(output, ctx) {
  const { targetSheet, rubric } = ctx;
  const errors = [];
  const err = (m) => errors.push(m);
  if (!output || typeof output !== "object" || Array.isArray(output)) {
    return { ok: false, errors: ["输出不是 JSON 对象"], result: null };
  }
  if (typeof output.summary !== "string" || !output.summary.trim()) err("缺少 summary 结论");
  if (output.cannot_score != null && typeof output.cannot_score !== "boolean") err("cannot_score 只能是 true 或省略");
  const findings = Array.isArray(output.findings) ? output.findings : null;
  if (!findings) {
    err("findings 必须是数组（没有问题时输出空数组 []）");
    return { ok: false, errors, result: null };
  }
  const ruleIndex = buildRuleIndex(rubric);
  findings.forEach((f, fi) => {
    const label = `findings[${fi}]`;
    if (!f || typeof f !== "object" || Array.isArray(f)) {
      err(`${label} 不是对象`);
      return;
    }
    const points = f.points;
    const pointsOk = typeof points === "number" && Number.isFinite(points) && points <= 0;
    if (!pointsOk) err(`${label} 的 points 必须是 ≤ 0 的数字（扣分为负数，提示为 0）`);
    const ruleId = typeof f.rule_id === "string" ? f.rule_id.trim() : "";
    const entry = ruleId ? ruleIndex.get(ruleId) : null;
    if (pointsOk && points < 0 && !ruleId) err(`${label} 是扣分项，缺少 rule_id`);
    if (ruleId && !entry) err(`${label} 的 rule_id “${ruleId}” 不存在于 rubric`);
    if (typeof f.type !== "string" || !TYPES.has(f.type)) {
      err(`${label} 的 type 应为 缺失/不合规/矛盾/不可执行/空洞/高风险漏识/证据不足/错误/其他，实际为“${f.type}”`);
    }
    if (typeof f.why !== "string" || !f.why.trim()) err(`${label} 缺少 why（问题点）`);
    if (typeof f.fix !== "string" || !f.fix.trim()) err(`${label} 缺少 fix（修改建议）`);
    const loc = parseLoc(f.loc);
    if (!loc) {
      err(`${label} 的 loc “${f.loc}” 格式应为 工作表名!单元格`);
      return;
    }
    if (loc.sheet !== targetSheet.name) err(`${label} 的 loc 工作表应为“${targetSheet.name}”，实际为“${loc.sheet}”`);
    else checkQuote(f.quote, loc.addr, targetSheet, label, err);
  });
  if (errors.length) return { ok: false, errors, result: null };
  return { ok: true, errors: [], result: deriveResult(output, ctx) };
}

/**
 * 根据模型 findings 在本地派生完整结果结构（与历史结果、报告、界面兼容）。
 * 六项得分、总分、等级、审核结论、GAP 编号均由本地计算。
 */
function deriveResult(output, ctx) {
  const { targetSheet, rubric, fileName } = ctx;
  const dims = (rubric && rubric.dimensions) || [];
  const ruleIndex = buildRuleIndex(rubric);
  const findings = Array.isArray(output && output.findings) ? output.findings : [];
  const deductionsByDim = new Map(dims.map((d) => [d.id, []]));
  const gaps = [];

  findings.forEach((f, i) => {
    const points = typeof f.points === "number" && Number.isFinite(f.points) ? f.points : 0;
    const ruleId = typeof f.rule_id === "string" ? f.rule_id.trim() : "";
    const entry = ruleId ? ruleIndex.get(ruleId) : null;
    const loc = typeof f.loc === "string" ? f.loc.trim() : "";
    const quote = typeof f.quote === "string" ? f.quote : "";
    const why = typeof f.why === "string" ? f.why.trim() : "";
    const fix = typeof f.fix === "string" ? f.fix.trim() : "";

    if (points < 0 && entry) {
      deductionsByDim.get(entry.dim.id).push({
        rule_id: ruleId,
        points,
        reason: why,
        loc,
        quote
      });
    }
    gaps.push({
      id: "G-" + String(i + 1).padStart(2, "0"),
      severity: points < 0 ? "一般问题" : "提示",
      type: TYPES.has(f.type) ? f.type : "其他",
      requirement: entry ? entry.rule.desc || entry.rule.id : "",
      current: why,
      loc,
      quote,
      suggestion: fix
    });
  });

  let total = 0;
  const scores = dims.map((dim) => {
    const max = Number(dim.max);
    const deductions = deductionsByDim.get(dim.id) || [];
    let pts = 0;
    for (const d of deductions) pts += Number(d.points) || 0;
    const score = Math.max(0, Math.min(max, Math.round((max + pts) * 100) / 100));
    total += score;
    return {
      dimension_id: dim.id,
      dimension: dim.name,
      max,
      score,
      deductions
    };
  });
  total = Math.round(total * 100) / 100;
  const cannot = output && output.cannot_score === true;
  return {
    schema_version: "1.0",
    file: fileName || "",
    sheet: targetSheet ? targetSheet.name : "",
    summary: String((output && output.summary) || "").trim(),
    total,
    grade: gradeFor(total, rubric.grade_lines),
    audit_result: cannot ? "无法完整评分" : expectedAudit(total),
    scores,
    gaps
  };
}

/**
 * 重试后仍不合规时的兜底修复：丢弃/降级无效项、清空无法核对的 quote、补占位文本，再本地派生结果。
 * 返回 { result, remainingErrors }
 */
function repairFindings(output, ctx) {
  const { targetSheet, rubric } = ctx;
  const errors = [];
  const r = output && typeof output === "object" && !Array.isArray(output) ? output : {};
  let summary = typeof r.summary === "string" ? r.summary.trim() : "";
  if (!summary) {
    summary = "（模型未给出结论）";
    errors.push("summary 缺失，已使用占位结论");
  }
  if (!Array.isArray(r.findings)) errors.push("findings 不是数组，已按空数组处理");
  const ruleIndex = buildRuleIndex(rubric);
  const rawList = Array.isArray(r.findings) ? r.findings : [];
  const fixed = [];

  rawList.forEach((f, fi) => {
    const label = `findings[${fi}]`;
    if (!f || typeof f !== "object" || Array.isArray(f)) {
      errors.push(`${label} 不是对象，已丢弃`);
      return;
    }
    let points = typeof f.points === "number" ? f.points : NaN;
    if (!Number.isFinite(points) || points > 0) {
      errors.push(`${label} 的 points 无效（${f.points}），已按提示项 0 分处理`);
      points = 0;
    }
    let ruleId = typeof f.rule_id === "string" ? f.rule_id.trim() : "";
    let entry = ruleId ? ruleIndex.get(ruleId) : null;
    if (ruleId && !entry) {
      errors.push(`${label} 的 rule_id “${ruleId}” 不存在于 rubric，已忽略`);
      ruleId = "";
    }
    if (points < 0 && !entry) {
      errors.push(`${label} 扣分没有有效 rule_id，已降级为提示项（0 分）`);
      points = 0;
    }
    let type = f.type;
    if (typeof type !== "string" || !TYPES.has(type)) {
      errors.push(`${label} 的 type 无效（${f.type}），已改为“其他”`);
      type = "其他";
    }
    let loc = typeof f.loc === "string" ? f.loc.trim() : "";
    let quote = typeof f.quote === "string" ? f.quote : "";
    const parsedLoc = parseLoc(loc);
    if (!parsedLoc || parsedLoc.sheet !== targetSheet.name) {
      const newLoc = `${targetSheet.name}!A1`;
      errors.push(`${label} 的定位“${loc}”无效，已修正为 ${newLoc} 并清空 quote`);
      loc = newLoc;
      quote = "";
    } else {
      const cellText = workbook.getCellText(targetSheet, parsedLoc.addr);
      if (quote && !normalize(cellText).includes(normalize(quote))) {
        errors.push(`${label} 引用原文无法核对，已清空 quote`);
        quote = "";
      }
    }
    let why = typeof f.why === "string" ? f.why.trim() : "";
    if (!why) {
      why = "（模型未给出问题描述）";
      errors.push(`${label} 缺少 why，已补占位说明`);
    }
    let fix = typeof f.fix === "string" ? f.fix.trim() : "";
    if (!fix) {
      fix = "请对照标准要求人工补充修改内容。";
      errors.push(`${label} 缺少 fix，已补占位建议`);
    }
    fixed.push({ rule_id: ruleId, points, type, loc, quote, why, fix });
  });

  const repaired = { summary, findings: fixed };
  if (r.cannot_score === true) repaired.cannot_score = true;
  return { result: deriveResult(repaired, ctx), remainingErrors: errors };
}

module.exports = {
  parseModelOutput,
  validateFindings,
  repairFindings,
  deriveResult,
  gradeFor,
  expectedAudit,
  parseLoc,
  normalize
};
