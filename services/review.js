"use strict";
const workbook = require("./workbook.js");
const prompt = require("./prompt.js");
const llm = require("./llm.js");
const validate = require("./validate.js");
const cost = require("./cost.js");

function extractAnalysis(raw) {
  let head = String(raw || "");
  const fenceIdx = head.search(/```/);
  if (fenceIdx >= 0) head = head.slice(0, fenceIdx);
  const j = head.search(/\{\s*"schema_version"|^\{/m);
  if (j >= 0) head = head.slice(0, j);
  return head.trim().slice(0, 1200);
}

/**
 * 工作方法说明书审核管道：读表 → 组装基准 → 调模型 → 校验 → 失败重试/修复
 * 返回 { fileName, filePath, sheet, rubricVersion, analysis, result, raw, validationErrors }
 */
async function runReviewPipeline({ filePath, assets, settings, sheetName, overrides, signal, onStatus, onDelta, onReasoning, onAttempt }) {
  const status = (t) => {
    if (onStatus) onStatus(t);
  };
  const timeoutMs = Math.max(30, Number(settings && settings.reviewTimeoutSec) || 600) * 1000;
  let reasoningText = "";
  if (!/\.(xlsx|xls)$/i.test(filePath)) throw new Error("只支持 .xlsx / .xls 工作簿");
  status("正在读取工作簿…");
  const targetWb = workbook.readWorkbookFile(filePath);
  let picked;
  if (sheetName) {
    const chosen = targetWb.sheets.find((s) => s.name === sheetName);
    if (!chosen) throw new Error(`工作簿中不存在工作表「${sheetName}」`);
    const cnt = workbook.countActivityRows(chosen);
    picked = { sheet: chosen, headerRow: cnt.headerRow, rows: cnt.rows };
  } else {
    picked = workbook.detectTargetSheet(targetWb);
  }
  // 应用用户在应用内修改后的文本（仅内存覆盖，不写回原文件）
  const targetSheet = workbook.applyOverrides(picked.sheet, overrides);
  status(`已读取 ${targetWb.fileName}：审核工作表「${targetSheet.name}」，识别到 ${picked.rows} 个活动步骤`);

  const ctx = { targetSheet, rubric: assets.rubric, fileName: targetWb.fileName };
  const baseMessages = prompt.buildReviewMessages({ assets, targetWb, targetSheet, settings });
  let messagesNow = baseMessages;
  let rawText = "";
  let parsed = null;
  let validationErrors = [];
  let usage = null; // 累计本次审核所有请求（含自动重试）的 token 用量

  for (let attempt = 0; attempt < 2; attempt++) {
    status(attempt === 0 ? "正在调用模型审核…" : "正在重试（第 2 次）…");
    if (onAttempt) onAttempt(attempt + 1);
    const res = await llm.streamChat({
      baseURL: settings.baseURL,
      apiKey: settings.apiKey,
      model: settings.model,
      temperature: settings.temperature,
      maxTokens: settings.maxTokens,
      thinking: settings.thinking === true,
      enableThinking: settings.thinking === true,
      messages: messagesNow,
      timeoutMs,
      signal,
      onDelta: onDelta ? (t) => onDelta(t) : undefined,
      onReasoning: onReasoning
        ? (t) => {
            reasoningText += t;
            onReasoning(t);
          }
        : (t) => {
            reasoningText += t;
          }
    });
    rawText = res.content;
    usage = cost.addUsage(usage, cost.normalizeUsage(res.usage));
    const p = validate.parseModelOutput(res.content);
    let retryErrors;
    if (!p.error) {
      parsed = p.result;
      const checked = validate.validateFindings(parsed, ctx);
      if (checked.ok) {
        parsed = checked.result;
        validationErrors = [];
        break;
      }
      retryErrors = checked.errors;
    } else {
      parsed = null;
      retryErrors = [p.error];
    }
    if (attempt === 0) {
      status(`输出校验未通过（${retryErrors.length} 项），自动重试一次…`);
      messagesNow = prompt.buildRetryMessages(baseMessages, res.content, retryErrors);
      continue;
    }
    if (!parsed) throw new Error("模型两次输出都无法解析为 JSON：" + retryErrors.join("；"));
    status("重试后仍未完全通过校验，正在按校验结果自动整理问题清单与引用…");
    const rep = validate.repairFindings(parsed, ctx);
    parsed = rep.result;
    validationErrors = rep.remainingErrors.length ? rep.remainingErrors : retryErrors;
  }

  return {
    fileName: targetWb.fileName,
    filePath,
    sheet: targetSheet.name,
    rubricVersion: assets.rubric.version,
    analysis: extractAnalysis(rawText),
    result: parsed,
    raw: rawText,
    reasoning: reasoningText,
    validationErrors,
    usage
  };
}

module.exports = { runReviewPipeline, extractAnalysis };
