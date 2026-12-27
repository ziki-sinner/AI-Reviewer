"use strict";
const fs = require("node:fs");
const path = require("node:path");
const workbook = require("./workbook.js");

function loadAssets(projectRoot, overrideRoot) {
  const assetsDir = path.join(projectRoot, "assets");
  // 在线更新过的文件优先（overrideRoot 与 assets 目录结构一致）
  const pick = (rel) => {
    if (overrideRoot) {
      const p = path.join(overrideRoot, rel);
      try {
        if (fs.existsSync(p)) return p;
      } catch {}
    }
    return path.join(assetsDir, rel);
  };
  const rubricPath = pick(path.join("rubric", "rubric.json"));
  const rubric = JSON.parse(fs.readFileSync(rubricPath, "utf8"));
  const systemMd = fs.readFileSync(pick(path.join("prompt", "system.md")), "utf8");
  const formatMd = fs.readFileSync(pick(path.join("prompt", "output-format.md")), "utf8");
  const agentSystemMd = fs.readFileSync(pick(path.join("prompt", "agent-system.md")), "utf8");
  const rulesMd = fs.readFileSync(pick(path.join("rules", "safe-rules.md")), "utf8");
  const refFile = pick(path.join("template", "工作方法说明书模板.xlsx"));
  const refWb = workbook.readWorkbookFile(refFile);
  const ref = workbook.buildReferenceText(refWb);
  return { __root: projectRoot, rubric, systemMd, formatMd, agentSystemMd, rulesMd, ref };
}

function compactRubric(rubric) {
  return {
    version: rubric.version,
    total: rubric.total,
    grade_lines: rubric.grade_lines,
    audit_results: rubric.audit_results,
    dimensions: (rubric.dimensions || []).map((d) => ({
      id: d.id,
      name: d.name,
      max: d.max,
      rules: (d.rules || []).map((r) => ({ id: r.id, deduct: r.deduct }))
    }))
  };
}

function buildSystemMessage(assets) {
  const rubricText = JSON.stringify(compactRubric(assets.rubric), null, 2);
  return (
    assets.systemMd +
    "\n\n" +
    assets.formatMd +
    `\n\n# 评分规则摘要（rubric ${assets.rubric.version}，仅用于确认维度与规则编号）\n\`\`\`json\n` +
    rubricText +
    "\n```\n\n# 审核规则全文（safe-rules.md，必须遵守；与上文冲突时以本节与 system.md 为准）\n\n" +
    assets.rulesMd
  );
}

function buildReviewMessages({ assets, targetWb, targetSheet, settings }) {
  let systemContent = buildSystemMessage(assets);
  if (settings) {
    const extra = [];
    if (String(settings.agentExtraPrompt || "").trim()) extra.push(String(settings.agentExtraPrompt).trim());
    if (Array.isArray(settings.rules)) {
      for (const r of settings.rules) {
        const t = String((r && r.text) || "").trim();
        if (t) extra.push(t);
      }
    }
    if (extra.length) {
      systemContent +=
        "\n\n# 用户附加要求（在不违背以上硬性规则与输出格式的前提下优先遵守）\n" + extra.map((x, i) => `${i + 1}. ${x}`).join("\n");
    }
  }
  const user = [
    "# 参考基准",
    "",
    "## 一、空白模板（判定结构完整性）",
    assets.ref.templateText,
    "",
    "## 二、承包商施工作业风险措施库（判定风险识别与措施符合性）",
    assets.ref.libraryText,
    "",
    "# 待审文档（只审这一部分）",
    `文件名：${targetWb.fileName}`,
    `正文工作表：${targetSheet.name}`,
    "",
    workbook.sheetToText(targetSheet)
  ].join("\n");
  return [
    { role: "system", content: systemContent },
    { role: "user", content: user }
  ];
}

function buildRetryMessages(messages, rawOutput, errors) {
  const errList = errors.map((e, i) => `${i + 1}. ${e}`).join("\n");
  return [
    ...messages,
    { role: "assistant", content: rawOutput },
    {
      role: "user",
      content:
        "上一次输出未通过后端校验，问题如下：\n" +
        errList +
        "\n请逐条修正后，重新按 output-format.md 只输出「分析：…」+ 一个 json 代码块（只含 summary 和 findings，不要输出 scores/total/grade/audit_result/gaps），不要额外解释。"
    }
  ];
}

function buildChatMessages({ session, question }) {
  const system =
    "你是「工作方法说明书」审核助手。依据已完成的评审结果（JSON）和待审文档原文（单元格坐标格式）回答用户的追问。" +
    "回答时给出依据的规则编号和单元格坐标；文档里没有写的内容不要编造，直接说明“文档中未找到”。回答用中文，简洁。" +
    "\n\n你还有一个工具 run_powershell：当用户要求在本机执行 PowerShell、写脚本、处理本机文件或查询本机信息时，调用它执行脚本；" +
    "每次执行前系统会弹给用户确认，用户拒绝时不要再重试同一脚本，改为说明情况。脚本用纯 ASCII 与中文均可，不要用交互式命令（如 Read-Host、pause、会弹窗的程序）。" +
    "禁止执行删除文件、格式化、改注册表、关机等破坏性命令。与审核无关的普通问题直接回答，不要为了用工具而用工具。";
  const context =
    "已完成的评审结果：\n```json\n" +
    JSON.stringify(session.result, null, 2) +
    "\n```\n\n待审文档正文原文（单元格坐标格式）：\n" +
    (session.targetText || "");
  const history = (session.chat || []).map((m) => ({ role: m.role, content: m.content }));
  return [
    { role: "system", content: system },
    { role: "user", content: context },
    { role: "assistant", content: "已收到评审结果和文档原文，请提出你的问题。" },
    ...history,
    { role: "user", content: question }
  ];
}

module.exports = {
  loadAssets,
  buildSystemMessage,
  buildReviewMessages,
  buildRetryMessages,
  buildChatMessages
};
