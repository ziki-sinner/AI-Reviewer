"use strict";
const fs = require("node:fs");
const path = require("node:path");
const workbook = require("./workbook.js");
const llm = require("./llm.js");

const WORK_CODES = ["0", "1", "2", "3", "4", "5", "6", "7", "8"];
const WORK_LABELS = {
  "0": "用电申请",
  "1": "上锁挂牌",
  "2": "高空作业",
  "3": "动火作业",
  "4": "起重作业",
  "5": "封闭空间作业",
  "6": "脚手架作业",
  "7": "一般工作作业",
  "8": "管线&设备接入氨系统许可证"
};
const PERMIT_RULES = [
  [/用电/, "0"],
  [/上锁挂牌/, "1"],
  [/高空/, "2"],
  [/动火/, "3"],
  [/起重/, "4"],
  [/有限空间|封闭空间/, "5"],
  [/脚手架/, "6"],
  [/一般工作|一般作业/, "7"],
  [/氨系统|管线.*设备/, "8"]
];

function pad2(n) {
  return String(n).padStart(2, "0");
}
function todayStr() {
  const d = new Date();
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}
function nowStr() {
  const d = new Date();
  return `${todayStr()} ${pad2(d.getHours())}:${pad2(d.getMinutes())}`;
}
function parseCnDate(raw) {
  const m = /(\d{4})\s*[年\-\/.]\s*(\d{1,2})\s*[月\-\/.]\s*(\d{1,2})/.exec(String(raw || ""));
  if (!m) return "";
  const y = Number(m[1]);
  const mo = Number(m[2]);
  const d = Number(m[3]);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return "";
  return `${y}-${pad2(mo)}-${pad2(d)}`;
}
function isWeekend(dateStr) {
  const d = new Date(dateStr + "T00:00:00");
  const w = d.getDay();
  return w === 0 || w === 6;
}
function cleanPersonName(s) {
  return String(s || "")
    .replace(/[（(][^）)]*[）)]/g, "")
    .replace(/\s+/g, " ")
    .trim();
}
function isCheckedMark(s) {
  return /^[☑✓√■☒]/.test(String(s || "").trim());
}
function stripMark(s) {
  return String(s || "")
    .replace(/^[□☐☑✓√■☒]\s*/, "")
    .trim();
}
function parsePersonnel(text) {
  const out = [];
  for (const raw of String(text || "").split(/\r?\n/)) {
    const line = raw.trim();
    if (!line) continue;
    const m = /^([^：:]{1,20})[：:]\s*(.+)$/.exec(line);
    if (m) out.push({ role: m[1].trim(), name: m[2].trim(), raw: line });
    else out.push({ role: "", name: line, raw: line });
  }
  return out;
}

// ---------- Excel 解析（只读原文，不编造） ----------
function parseWorkbook(filePath) {
  if (!filePath || !fs.existsSync(filePath)) throw new Error("文件不存在：" + String(filePath || ""));
  if (!/\.(xlsx|xls)$/i.test(filePath)) throw new Error("请选择《工作方法说明书》Excel 文件（.xlsx / .xls）");
  const wb = workbook.readWorkbookFile(filePath);
  const det = workbook.detectTargetSheet(wb);
  const sheet = det.sheet;
  const headerRow = det.headerRow;
  const cell = (addr) => workbook.getCellText(sheet, addr);

  const meta = { contractorInfo: "", dateRaw: "", date: "", location: "", description: "" };
  for (const c of sheet.cells) {
    const m = /^([A-Z]+)(\d+)$/.exec(c.addr);
    if (!m) continue;
    const row = Number(m[2]);
    if (row >= headerRow) continue;
    const text = String(c.text || "").trim();
    if (!text) continue;
    if (/^承包商详细信息和任务描述/.test(text)) {
      const rest = text.replace(/^承包商详细信息和任务描述\s*[：:]?\s*/, "").replace(/^[\r\n]+/, "").trim();
      if (rest) meta.contractorInfo = rest.slice(0, 300);
    } else if (/^日期\s*[：:]/.test(text)) {
      meta.dateRaw = text.replace(/^日期\s*[：:]\s*/, "").trim();
    } else if (/^地点\s*[：:]/.test(text)) {
      meta.location = text.replace(/^地点\s*[：:]\s*/, "").trim().slice(0, 200);
    } else if (/^工作描述\s*[：:]/.test(text)) {
      meta.description = text.replace(/^工作描述\s*[：:]\s*/, "").trim().slice(0, 500);
    }
  }
  meta.date = parseCnDate(meta.dateRaw);

  const rows = [];
  let checklistStart = 0;
  const warnings = [];
  const maxRow = headerRow + 400;
  for (let r = headerRow + 1; r <= maxRow; r++) {
    const a = cell("A" + r);
    const b = cell("B" + r);
    const c = cell("C" + r);
    const d = cell("D" + r);
    const e = cell("E" + r);
    const f = cell("F" + r);
    if (!a && !b && !c && !d && !e && !f) continue;
    if (a && (/时刻遵守/.test(a) || /是否涉及高风险作业/.test(a))) {
      checklistStart = r;
      break;
    }
    if (a && /^注\s*[：:]/.test(a)) break;
    if (!a) {
      if (/^[□☐☑✓√■☒]/.test(b.trim())) {
        checklistStart = r;
        break;
      }
      continue; // 第 2 行小标题等
    }
    if (/^[□☐☑✓√■☒]/.test(a.trim())) {
      checklistStart = r;
      break;
    }
    rows.push({
      activity: a,
      tools: b,
      check: c,
      risk: d,
      measure: e,
      personnel: f,
      personnelList: parsePersonnel(f)
    });
  }

  const checklist = { activities: [], permits: [], sips: [], signers: [] };
  if (checklistStart) {
    const seenSign = new Set();
    const pushSign = (role, name) => {
      const key = role + "|" + name;
      if (!name || seenSign.has(key)) return;
      seenSign.add(key);
      checklist.signers.push({ role, name });
    };
    let blankStreak = 0;
    for (let r = checklistStart; r <= checklistStart + 90; r++) {
      const a = String(cell("A" + r) || "").trim();
      const c = String(cell("C" + r) || "").trim();
      const d = String(cell("D" + r) || "").trim();
      const e = String(cell("E" + r) || "").trim();
      if (!a && !c && !d && !e) {
        blankStreak++;
        if (blankStreak >= 6) break;
        continue;
      }
      blankStreak = 0;
      if (/^注\s*[：:]/.test(a)) break;
      if (/^[□☐☑✓√■☒]/.test(a)) checklist.activities.push({ name: stripMark(a), checked: isCheckedMark(a) });
      if (/^[□☐☑✓√■☒]/.test(c)) checklist.permits.push({ name: stripMark(c), checked: isCheckedMark(c) });
      if (d) {
        for (const line of d.split(/\r?\n/)) {
          const t = line.trim();
          if (isCheckedMark(t) && !/不涉及/.test(t)) checklist.sips.push(stripMark(t));
        }
      }
      if (e) {
        const m = /^(.+?签字)\s*[：:]\s*(.+)$/.exec(e);
        if (m) pushSign(m[1], cleanPersonName(m[2]));
      }
      if (a) {
        const m = /^(持续监管签字)\s*[：:]\s*(.+)$/.exec(a);
        if (m) pushSign(m[1], cleanPersonName(m[2]));
      }
    }
  }

  const suggestedWorks = [];
  for (const p of checklist.permits) {
    if (!p.checked) continue;
    for (const [re, code] of PERMIT_RULES) {
      if (re.test(p.name) && suggestedWorks.indexOf(code) < 0) {
        suggestedWorks.push(code);
        break;
      }
    }
  }
  suggestedWorks.sort((a, b) => Number(a) - Number(b));

  if (!rows.length) warnings.push("未在 Excel 中识别到活动行（A 列「活动次序」），请确认是否选对了工作方法说明书");
  if (rows.some((x) => !x.measure)) {
    const nums = [];
    rows.forEach((x, i) => {
      if (!x.measure) nums.push(i + 1);
    });
    warnings.push(`第 ${nums.join("、")} 行 E 列「寻找安全方式」为空（控制措施不会自动编造，请补齐后提交）`);
  }
  if (!meta.date) warnings.push("未从 Excel 顶部识别到「日期」，作业时间需在面板或页面手动填写");
  else if (meta.date < todayStr()) warnings.push(`Excel 中的日期 ${meta.date} 早于今天（${todayStr()}），作业时间需重新选择`);

  return {
    fileName: path.basename(filePath),
    sheetName: sheet.name,
    headerRow,
    rowCount: rows.length,
    meta,
    rows,
    checklist,
    suggestedWorks,
    warnings
  };
}

// ---------- 基础草稿（无 AI 时也能用） ----------
function basicPlan(parsed, aiError) {
  const meta = parsed.meta || {};
  const today = todayStr();
  const date = meta.date && meta.date >= today ? meta.date : "";
  const notes = [];
  let startTime = null;
  let endTime = null;
  let operatingTimeType = date && isWeekend(date) ? "1" : "0";
  if (date) {
    startTime = `${date} 08:00`;
    endTime = `${date} 17:00`;
    notes.push(`作业时间按 ${date} 08:00–17:00 预填（Excel 未提供具体时段），请确认`);
  } else {
    notes.push("Excel 中的日期缺失或已过期，请在页面手动选择作业开始/结束时间");
  }
  const names = [];
  for (const row of parsed.rows || []) {
    for (const p of row.personnelList || []) {
      const nm = cleanPersonName(p.name);
      if (nm && !/示例|待确认/.test(nm) && names.indexOf(nm) < 0) names.push(nm);
    }
  }
  const noteText = (meta.contractorInfo || "").split(/\r?\n/)[0].trim();
  const plan = {
    description: meta.description || "",
    startTime,
    endTime,
    operatingTimeType,
    operationType: startTime && new Date(startTime.replace(" ", "T")).getTime() > Date.now() ? "计划作业" : "临时作业",
    highRisk: [],
    workUserType: "",
    contractorName: noteText && noteText.length <= 40 ? noteText : "",
    departmentPath: [],
    projectSupervisorName: "",
    checkUserNames: [],
    superviserNames: [],
    contractorSuperviserNames: [],
    builders: [],
    otherPersonnel: [],
    works: parsed.suggestedWorks || [],
    wms: (parsed.rows || []).map((r) => ({
      activitySequence: r.activity,
      device: r.tools,
      onSiteInspection: r.check,
      riskAssessment: r.risk,
      controlMeasure: r.measure
    })),
    notes,
    signers: parsed.checklist ? parsed.checklist.signers : [],
    source: {
      fileName: parsed.fileName,
      sheetName: parsed.sheetName,
      rowCount: parsed.rowCount,
      location: meta.location || "",
      dateRaw: meta.dateRaw || "",
      date: meta.date || "",
      contractorInfo: meta.contractorInfo || ""
    }
  };
  if (aiError) {
    plan.notes.unshift(`AI 分析未生效：${aiError}`);
    plan.aiError = aiError;
  }
  if (names.length) plan._personNamesFromExcel = names;
  return plan;
}

// ---------- 本地规则匹配（不调用 AI，纯规则） ----------
const HR_KEYWORDS = [
  { re: /有限空间|封闭空间|受限空间|清淤|污水池|调节池/, keys: ["有限空间", "封闭空间"], fallback: "有限空间作业" },
  { re: /动火|焊接|切割|打磨|明火|气割/, keys: ["动火"], fallback: "动火作业" },
  { re: /高空|高处|登高|二米以上|2米以上|屋顶/, keys: ["高空", "高处"], fallback: "高空作业" },
  { re: /脚手架/, keys: ["脚手架"], fallback: "脚手架作业" },
  { re: /起重|吊装|吊车|行车/, keys: ["起重", "吊装"], fallback: "起重作业" },
  { re: /管线|氨系统|泵系统|设备接入/, keys: ["管线", "氨", "设备接入", "泵"], fallback: "" }
];
const SUPERVISOR_ROLE_RE = /持续监护|持续监管|监护人/;
const NON_BUILDER_ROLE_RE = /持续监护|持续监管|监护人|项目主管|区域主管|负责人|HSS|主管|安全员|经理/;
const BUILDER_ROLE_RE = /电工|焊工|普工|起重|架子|司机|操作|作业|持证|安装|维修|技术员|工人/;

function matchRiskOptions(ctx, keys) {
  const types = ctx && Array.isArray(ctx.highRiskTypes) ? ctx.highRiskTypes : [];
  const hits = [];
  for (const t of types) {
    for (const child of t.children || []) {
      const cn = String(child || "");
      if (keys.some((k) => cn.indexOf(k) >= 0)) {
        if (!hits.some((x) => x.nameOne === t.name && x.nameTwo === cn)) hits.push({ nameOne: t.name, nameTwo: cn });
      }
    }
  }
  return hits;
}

function matchContractorName(parsed, ctx) {
  const list = ctx && Array.isArray(ctx.contractors) ? ctx.contractors : [];
  const meta = parsed.meta || {};
  const text = normalizeName([meta.contractorInfo, meta.description, meta.location, ...(parsed.rows || []).map((r) => [r.activity, r.personnel].join(" "))].join(" "));
  let best = "";
  let bestLen = 0;
  for (const name of list) {
    const core = normalizeName(String(name || "").replace(/[（(][^）)]*[）)]/g, ""));
    if (core.length < 2 || core.length > 40) continue;
    if (text.indexOf(core) >= 0 && core.length > bestLen) {
      best = String(name);
      bestLen = core.length;
    }
  }
  if (best) return best;
  // 回退：用 Excel 承包商信息第一行（去掉括号备注）作为待匹配名，页面再模糊匹配
  const first = String(meta.contractorInfo || "")
    .split(/\r?\n/)[0]
    .replace(/[（(][^）)]*[）)]/g, "")
    .trim();
  if (first && first.length >= 2 && first.length <= 30) return first;
  return "";
}

function matchDepartmentPath(parsed, ctx) {
  const list = ctx && Array.isArray(ctx.departments) ? ctx.departments : [];
  const meta = parsed.meta || {};
  const text = normalizeName(
    [meta.location, meta.description, meta.contractorInfo, ...(parsed.rows || []).map((r) => [r.activity, r.tools, r.personnel].join(" "))].join(" ")
  );
  let best = null;
  let bestScore = 0;
  for (const path of list) {
    if (!Array.isArray(path) || !path.length) continue;
    let score = 0;
    let deepHit = 0;
    for (let i = 0; i < path.length; i++) {
      const seg = normalizeName(String(path[i] || ""));
      if (seg.length < 2) continue;
      if (text.indexOf(seg) >= 0) {
        score += i === 0 ? 1 : 2;
        if (i > 0) deepHit++;
      }
    }
    if (score > bestScore && (deepHit > 0 || score >= 1)) {
      bestScore = score;
      best = path;
    }
  }
  return best && bestScore >= 2 ? best.slice(0, 4) : [];
}

function localPlan(parsed, ctx) {
  const base = basicPlan(parsed, "");
  const plan = {
    ...base,
    highRisk: [],
    workUserType: "",
    contractorName: "",
    departmentPath: [],
    projectSupervisorName: "",
    checkUserNames: [],
    superviserNames: [],
    contractorSuperviserNames: [],
    builders: [],
    otherPersonnel: []
  };
  const notes = [];
  const meta = parsed.meta || {};
  const cl = parsed.checklist || {};
  const rowsText = (parsed.rows || []).map((r) => [r.activity, r.tools, r.check, r.risk, r.measure, r.personnel].join(" ")).join(" ");
  const fullText = [meta.contractorInfo, meta.description, meta.location, rowsText].join(" ");

  // 1) 高风险作业类别：从已勾选的作业类别/许可证关键词匹配页面选项
  const checkedActs = (cl.activities || []).filter((x) => x.checked).map((x) => x.name);
  const checkedPermits = (cl.permits || []).filter((x) => x.checked).map((x) => x.name);
  const hrText = checkedActs.concat(checkedPermits).join(" ");
  const hr = [];
  for (const rule of HR_KEYWORDS) {
    if (!rule.re.test(hrText)) continue;
    const hit = matchRiskOptions(ctx, rule.keys);
    if (hit.length) {
      for (const h of hit) {
        if (!hr.some((x) => x.nameOne === h.nameOne && x.nameTwo === h.nameTwo)) hr.push(h);
      }
    } else if (rule.fallback) {
      if (!hr.some((x) => x.nameTwo === rule.fallback)) hr.push({ nameOne: "", nameTwo: rule.fallback });
    }
  }
  plan.highRisk = hr;
  if (!hr.length) notes.push("未能从 Excel 勾选项识别高风险作业类别，请在页面手动选择");

  // 2) 作业人员类别
  const cInfo = meta.contractorInfo || "";
  if (/承包商|外包|施工单位|施工方|供应商|协力/.test(cInfo + " " + fullText)) {
    plan.workUserType = "1";
  } else if (/ABI|百威|工厂员工|内部员工|员工/.test(cInfo)) {
    plan.workUserType = "0";
  }
  if (plan.workUserType) {
    notes.push(`作业人员类别按本地规则预填为「${plan.workUserType === "0" ? "ABI" : "承包商"}」，请确认`);
  } else {
    notes.push("作业人员类别未能判断，请在页面选择 ABI / 承包商 / ABI+承包商");
  }

  // 3) 承包商公司
  const contractor = matchContractorName(parsed, ctx);
  if (contractor) {
    plan.contractorName = contractor;
  } else {
    notes.push("承包商公司未自动匹配，请在页面选择");
  }

  // 4) 作业区域
  const deptPath = matchDepartmentPath(parsed, ctx);
  if (deptPath.length) {
    plan.departmentPath = deptPath;
  } else {
    notes.push("作业区域未自动匹配，请在页面手动选择");
  }

  // 5) 签字人 / 人员
  const signers = cl.signers || [];
  const signerBy = (re) => {
    const s = signers.find((x) => re.test(x.role || ""));
    return s ? cleanPersonName(s.name) : "";
  };
  const pm = signerBy(/项目主管/);
  if (pm) {
    plan.projectSupervisorName = pm;
  } else {
    notes.push("项目主管未在签字栏找到，请在页面搜索选择");
  }

  const supNames = [];
  const addSup = (raw) => {
    const nm = cleanPersonName(raw);
    if (nm && !/示例/.test(nm) && supNames.indexOf(nm) < 0) supNames.push(nm);
  };
  signers.forEach((x) => {
    if (SUPERVISOR_ROLE_RE.test(x.role || "")) addSup(x.name);
  });
  (parsed.rows || []).forEach((r) => {
    (r.personnelList || []).forEach((p) => {
      if (SUPERVISOR_ROLE_RE.test(p.role || "")) addSup(p.name);
    });
  });
  if (plan.workUserType === "0") plan.superviserNames = supNames.slice();
  else plan.contractorSuperviserNames = supNames.slice();
  if (!supNames.length) notes.push("持续监管人员未从 Excel 识别，请在页面手动选择");

  const bld = [];
  const oth = [];
  (parsed.rows || []).forEach((r) => {
    (r.personnelList || []).forEach((p) => {
      const role = p.role || "";
      const nm = cleanPersonName(p.name);
      if (!nm || /示例|待确认/.test(nm)) return;
      if (NON_BUILDER_ROLE_RE.test(role)) return;
      if (!role || BUILDER_ROLE_RE.test(role) || /持证/.test(p.raw || "")) {
        if (bld.indexOf(nm) < 0) bld.push(nm);
      } else if (oth.indexOf(nm) < 0) {
        oth.push(nm);
      }
    });
  });
  plan.builders = bld;
  plan.otherPersonnel = oth;
  if (!bld.length) notes.push("参与高风险作业人员未从 Excel 人员列识别，请在页面手动选择");

  plan.notes = Array.from(new Set([...notes, ...(base.notes || [])]));
  plan.local = true;
  return plan;
}

// ---------- AI 建议 ----------
function normalizeName(s) {
  return String(s || "")
    .trim()
    .toLowerCase()
    .replace(/[\s\u3000]+/g, "")
    .replace(/[（(）)【】\[\]「」]/g, "")
    .replace(/[—–－‐\-_/／]/g, "");
}

function buildPrompt(parsed, ctx, today, now) {
  const types = Array.isArray(ctx.highRiskTypes) ? ctx.highRiskTypes : [];
  const typeLines = types.slice(0, 30).map((t) => {
    const kids = (t.children || []).slice(0, 60).join("、");
    return `- ${t.name} > ${kids}`;
  });
  const contractors = Array.isArray(ctx.contractors) ? ctx.contractors.slice(0, 100).join("、") : "";
  const departments = Array.isArray(ctx.departments) ? ctx.departments.slice(0, 400).map((p) => (Array.isArray(p) ? p.join("/") : String(p))).join("；") : "";
  const rowLines = (parsed.rows || []).map((r, i) => {
    return [
      `${i + 1}. 活动次序：${r.activity || "（空）"}`,
      `   工具/设备：${r.tools || "（空）"}`,
      `   检查现场：${r.check || "（空）"}`,
      `   评估风险：${r.risk || "（空）"}`,
      `   寻找安全方式：${r.measure || "（空）"}`,
      `   对应作业人员：${(r.personnel || "").replace(/\r?\n/g, "；") || "（空）"}`
    ].join("\n");
  });
  const cl = parsed.checklist || {};
  const act = (cl.activities || []).map((x) => `${x.checked ? "☑" : "□"} ${x.name}`).join("、");
  const per = (cl.permits || []).map((x) => `${x.checked ? "☑" : "□"} ${x.name}`).join("、");
  const sips = (cl.sips || []).join("；");
  const signers = (cl.signers || []).map((x) => `${x.role}：${x.name}`).join("；");
  const meta = parsed.meta || {};

  const system =
    "你是百威（温州）啤酒有限公司的 DST EHS 高风险作业申报助手。请根据《工作方法说明书》Excel 的内容，结合 DST 表单提供的可选值，输出“高风险作业新增表单”各字段的填写建议。\n" +
    "硬性要求：\n" +
    "1. 只能输出一个 JSON 对象，不要输出任何解释文字或 Markdown 代码块。\n" +
    "2. 涉及的高风险作业、承包商公司、作业区域、人员姓名必须从提供的可选值/Excel 原文中选取，严禁编造；没有依据就留空或空数组，并在 notes 说明。\n" +
    "3. 不要输出任何“寻找安全方式/控制措施”内容（由系统直接使用 Excel E 列原文）。\n" +
    "4. 不确定的事项写进 notes，不要猜。";

  const user = [
    `今天：${today}，当前时间：${now}（Asia/Shanghai）`,
    "",
    "【Excel 内容（工作方法说明书）】",
    `文件名：${parsed.fileName}｜工作表：${parsed.sheetName}｜活动行数：${parsed.rowCount}`,
    `工作描述：${meta.description || "（空）"}`,
    `日期（原文）：${meta.dateRaw || "（空）"}｜解析为：${meta.date || "（空）"}`,
    `地点：${meta.location || "（空）"}`,
    `承包商信息：${(meta.contractorInfo || "（空）").replace(/\r?\n+/g, " ")}`,
    "活动行：",
    ...rowLines,
    "",
    "【Excel 第 4 部分：高风险作业确认】",
    `作业类别勾选：${act || "（无）"}`,
    `需要的工作许可证勾选：${per || "（无）"}`,
    `作业涉及 SIP：${sips || "（无）"}`,
    `签字人：${signers || "（无）"}`,
    "",
    "【DST 表单可选值】",
    "涉及的高风险作业（一级 > 二级）：",
    ...(typeLines.length ? typeLines : ["（页面未加载到选项，全部留空并在 notes 说明）"]),
    `承包商公司可选：${contractors || "（无）"}`,
    `作业区域可选（部门/区域/产线/岗位）：${departments || "（无）"}`,
    "",
    "【输出 JSON 结构】",
    JSON.stringify(
      {
        description: "作业描述，≤500字，基于 Excel 工作描述",
        startTime: "YYYY-MM-DD HH:mm 或 null",
        endTime: "YYYY-MM-DD HH:mm 或 null",
        operatingTimeType: "0 工作日 / 1 法定节假日",
        operationType: "计划作业 或 临时作业",
        highRisk: [{ nameOne: "一级名称", nameTwo: "二级名称" }],
        workUserType: "0 ABI / 1 承包商 / 2 ABI+承包商",
        contractorName: "必须从承包商公司可选值中选，否则空字符串",
        departmentPath: ["部门", "区域", "产线", "岗位"],
        projectSupervisorName: "Excel 签字人里的项目主管姓名，否则空字符串",
        checkUserNames: ["高风险作业检查人员（来自 Excel 签字人/人员）"],
        superviserNames: ["ABI 持续监管人员姓名（来自 Excel 人员列/签字）"],
        contractorSuperviserNames: ["承包商持续监管人员姓名（来自 Excel 人员列/签字）"],
        builders: ["参与高风险作业人员姓名（去掉“（持证）”等后缀）"],
        otherPersonnel: ["其他作业人员姓名（Excel 中有但非 DST 在册人员）"],
        works: ["需要的工作许可证代码，从 0-8 中选：" + WORK_CODES.map((c) => `${c}=${WORK_LABELS[c]}`).join("，")],
        notes: ["需要人工确认或补齐的事项"]
      },
      null,
      0
    ),
    "",
    "填写口径：",
    "- 作业时间：优先用 Excel 日期；没有具体时段时按 08:00–17:00 预填，并在 notes 写明“请确认作业时间”。Excel 日期早于今天时 startTime/endTime 返回 null 并写明原因。",
    "- 作业类别：startTime 晚于当前时间填“计划作业”，否则填“临时作业”。",
    "- operatingTimeType 仅根据日期判断（周六/周日填 1），无法判断时填 0 并在 notes 说明。",
    "- 涉及的高风险作业要对应 Excel 已勾选的作业类别与许可证；名称必须与上面“一级 > 二级”选项完全一致。",
    "- 人员：持续监管人员通常来自“持续监护人/监护人/持续监管签字”；项目主管/区域主管等签字人不要填入 builders。",
    "- works 要与 Excel 已勾选的许可证一致，可参考但不要漏掉“用电申请/上锁挂牌”等已勾选项。"
  ].join("\n");
  return { system, user };
}

function extractJson(text) {
  let s = String(text || "").trim();
  s = s.replace(/^```(?:json)?\s*/i, "").replace(/```\s*$/i, "").trim();
  const first = s.indexOf("{");
  const last = s.lastIndexOf("}");
  if (first < 0 || last <= first) throw new Error("模型未返回 JSON");
  const raw = s.slice(first, last + 1);
  try {
    return JSON.parse(raw);
  } catch {
    const relaxed = raw.replace(/,\s*([}\]])/g, "$1");
    return JSON.parse(relaxed);
  }
}

function strArray(v) {
  if (!Array.isArray(v)) return [];
  const out = [];
  for (const x of v) {
    const s = String(x == null ? "" : x).trim();
    if (s && out.indexOf(s) < 0) out.push(s);
  }
  return out;
}

function normalizeTime(v) {
  const s = String(v || "").trim();
  const m = /^(\d{4}-\d{2}-\d{2})[ T](\d{1,2}):(\d{2})/.exec(s);
  if (!m) return "";
  const hh = Number(m[2]);
  const mm = Number(m[3]);
  if (hh > 23 || mm > 59) return "";
  const out = `${m[1]} ${pad2(hh)}:${pad2(mm)}`;
  return isNaN(new Date(out.replace(" ", "T")).getTime()) ? "" : out;
}

function normalizePlan(ai, parsed) {
  const base = basicPlan(parsed, "");
  const plan = { ...base };
  const notes = [];
  const meta = parsed.meta || {};
  const today = todayStr();
  const now = nowStr();

  if (ai && typeof ai.description === "string" && ai.description.trim()) {
    plan.description = ai.description.trim().slice(0, 500);
  }

  let start = normalizeTime(ai && ai.startTime);
  let end = normalizeTime(ai && ai.endTime);
  if (!start && meta.date && meta.date >= today) {
    start = `${meta.date} 08:00`;
    end = `${meta.date} 17:00`;
    notes.push(`作业时间按 ${meta.date} 08:00–17:00 预填，请确认`);
  }
  if (start && start.slice(0, 10) < today) {
    notes.push(`AI 给出的开始时间 ${start} 早于今天，已置空，请重新选择作业时间`);
    start = "";
    end = "";
  }
  if (start && !end) {
    end = start.slice(0, 10) + " 17:00";
    if (new Date(end.replace(" ", "T")).getTime() <= new Date(start.replace(" ", "T")).getTime()) end = "";
  }
  if (start && end && new Date(end.replace(" ", "T")).getTime() <= new Date(start.replace(" ", "T")).getTime()) {
    notes.push("结束时间不晚于开始时间，已置空，请重新选择");
    end = "";
  }
  if (!start) {
    if (!notes.some((x) => /作业时间|日期/.test(x))) notes.push("未得到有效作业日期，请在页面手动选择作业开始/结束时间");
    plan.startTime = null;
    plan.endTime = null;
    plan.operatingTimeType = ["0", "1"].indexOf(String(ai && ai.operatingTimeType)) >= 0 ? String(ai.operatingTimeType) : "0";
    plan.operationType = ai && /计划作业|临时作业/.test(String(ai.operationType)) ? String(ai.operationType) : "临时作业";
  } else {
    plan.startTime = start;
    plan.endTime = end || null;
    const autoOp = new Date(start.replace(" ", "T")).getTime() > Date.now() ? "计划作业" : "临时作业";
    plan.operationType = autoOp;
    const ott = String((ai && ai.operatingTimeType) || "");
    plan.operatingTimeType = ott === "0" || ott === "1" ? ott : isWeekend(start.slice(0, 10)) ? "1" : "0";
    if (!end || autoOp === "计划作业") notes.push(`时间 ${start}${end ? " ~ " + end : ""}，时间类型按“${plan.operatingTimeType === "1" ? "法定节假日" : "工作日"}”预填，请确认`);
  }

  const risk = [];
  for (const hr of Array.isArray(ai && ai.highRisk) ? ai.highRisk : []) {
    if (!hr || typeof hr !== "object") continue;
    const one = String(hr.nameOne || hr.one || "").trim();
    const two = String(hr.nameTwo || hr.two || "").trim();
    if (!one && !two) continue;
    if (risk.some((x) => x.nameOne === one && x.nameTwo === two)) continue;
    risk.push({ nameOne: one, nameTwo: two });
  }
  plan.highRisk = risk;

  let wut = String((ai && ai.workUserType) || "").trim();
  if (/abi\s*\+\s*承包商/i.test(wut) || wut === "2") wut = "2";
  else if (/承包商|contractor/i.test(wut) || wut === "1") wut = "1";
  else if (/abi/i.test(wut) || wut === "0") wut = "0";
  else wut = "";
  plan.workUserType = wut;
  plan.contractorName = String((ai && ai.contractorName) || "").trim();
  plan.departmentPath = strArray(ai && ai.departmentPath).slice(0, 4);
  plan.projectSupervisorName = String((ai && ai.projectSupervisorName) || "").trim();
  plan.checkUserNames = strArray(ai && ai.checkUserNames);
  plan.superviserNames = strArray(ai && (ai.superviserNames || ai.supervisorNames));
  plan.contractorSuperviserNames = strArray(ai && (ai.contractorSuperviserNames || ai.contractorSupervisorNames));
  plan.builders = strArray(ai && ai.builders).map(cleanPersonName).filter(Boolean);
  plan.otherPersonnel = strArray(ai && (ai.otherPersonnel || ai.otherConstructionPersonnel)).map(cleanPersonName).filter(Boolean);

  const works = strArray(ai && ai.works)
    .map((w) => {
      const s = String(w).trim();
      if (/^[0-8]$/.test(s)) return s;
      for (const c of WORK_CODES) if (WORK_LABELS[c] === s) return c;
      return "";
    })
    .filter(Boolean);
  plan.works = works.length ? Array.from(new Set(works)).sort((a, b) => Number(a) - Number(b)) : parsed.suggestedWorks || [];

  const aiNotes = strArray(ai && ai.notes);
  plan.notes = Array.from(new Set([...aiNotes, ...notes]));
  if (!plan.highRisk.length) plan.notes.push("未能自动匹配“涉及的高风险作业”，请在页面手动选择");
  if (!plan.departmentPath.length) plan.notes.push("未能自动匹配“作业区域”，请在页面手动选择");
  if (!plan.description) plan.notes.push("作业描述为空，请填写后再提交");
  if (!plan.workUserType) plan.notes.push("作业人员类别未确定，请在页面选择 ABI / 承包商 / ABI+承包商");
  return plan;
}

async function buildProposal({ parsed, ctx, settings }) {
  if (!parsed || !Array.isArray(parsed.rows)) throw new Error("缺少已解析的 Excel 内容");
  const today = (ctx && ctx.today) || todayStr();
  const now = (ctx && ctx.now) || nowStr();
  if (!settings || !settings.apiKey) {
    return { plan: basicPlan(parsed, "未配置 API Key，请先在审核工作台「设置」中填写模型与 API Key"), aiError: "未配置 API Key" };
  }
  const { system, user } = buildPrompt(parsed, ctx || {}, today, now);
  let content = "";
  try {
    const res = await llm.streamChat({
      baseURL: settings.baseURL,
      apiKey: settings.apiKey,
      model: settings.model,
      temperature: 0.1,
      maxTokens: settings.maxTokens || 4000,
      messages: [
        { role: "system", content: system },
        { role: "user", content: user }
      ],
      enableThinking: false,
      onDelta: () => {},
      timeoutMs: 180000
    });
    content = res && res.content ? res.content : "";
  } catch (e) {
    const msg = (e && e.message) || String(e);
    return { plan: basicPlan(parsed, msg), aiError: msg };
  }
  let ai;
  try {
    ai = extractJson(content);
  } catch (e) {
    const msg = "AI 返回内容无法解析为 JSON";
    const fallback = basicPlan(parsed, msg);
    fallback.rawAiText = String(content || "").slice(0, 2000);
    return { plan: fallback, aiError: msg };
  }
  const plan = normalizePlan(ai, parsed);
  plan.source = { ...(plan.source || {}) };
  return { plan, aiError: "" };
}

// ---------- 草稿（本地保存在应用数据目录 dst-drafts.json） ----------
function draftsPath(dataDir) {
  return path.join(dataDir, "dst-drafts.json");
}
function loadAll(dataDir) {
  try {
    const all = JSON.parse(fs.readFileSync(draftsPath(dataDir), "utf8"));
    return all && typeof all === "object" ? all : {};
  } catch {
    return {};
  }
}
function writeAll(dataDir, all) {
  fs.mkdirSync(dataDir, { recursive: true });
  const file = draftsPath(dataDir);
  const tmp = file + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify(all, null, 2), "utf8");
  fs.renameSync(tmp, file);
}
function getDraft(dataDir) {
  const d = loadAll(dataDir).addRisk;
  return d && d.plan ? d : null;
}
function saveDraft(dataDir, plan) {
  if (!plan || typeof plan !== "object") return null;
  const all = loadAll(dataDir);
  all.addRisk = { plan, updatedAt: new Date().toISOString() };
  writeAll(dataDir, all);
  return all.addRisk;
}
function clearDraft(dataDir) {
  const all = loadAll(dataDir);
  if (all.addRisk) {
    delete all.addRisk;
    writeAll(dataDir, all);
  }
  return true;
}

// ---------- 表单模板（本地保存在 dst-templates.json） ----------
function templatesPath(dataDir) {
  return path.join(dataDir, "dst-templates.json");
}
function listTemplates(dataDir) {
  try {
    const all = JSON.parse(fs.readFileSync(templatesPath(dataDir), "utf8"));
    const list = Array.isArray(all) ? all : Array.isArray(all && all.templates) ? all.templates : [];
    return list.filter((t) => t && t.id && t.plan && typeof t.plan === "object");
  } catch {
    return [];
  }
}
function writeTemplates(dataDir, list) {
  fs.mkdirSync(dataDir, { recursive: true });
  const file = templatesPath(dataDir);
  const tmp = file + ".tmp";
  fs.writeFileSync(tmp, JSON.stringify({ templates: list }, null, 2), "utf8");
  fs.renameSync(tmp, file);
}
function saveTemplate(dataDir, tpl) {
  if (!tpl || typeof tpl !== "object" || !tpl.plan || typeof tpl.plan !== "object") throw new Error("模板内容为空");
  const list = listTemplates(dataDir);
  const now = new Date().toISOString();
  const name = String(tpl.name || "").trim().slice(0, 80) || "未命名模板";
  const plan = { ...tpl.plan };
  delete plan.local;
  delete plan.rawAiText;
  let item = tpl.id ? list.find((t) => t.id === tpl.id) : null;
  if (item) {
    item.name = name;
    item.plan = plan;
    item.updatedAt = now;
  } else {
    item = {
      id: "tpl-" + Date.now().toString(36) + "-" + Math.random().toString(36).slice(2, 6),
      name,
      createdAt: now,
      updatedAt: now,
      plan
    };
    list.unshift(item);
  }
  writeTemplates(dataDir, list);
  return { item, list };
}
function deleteTemplate(dataDir, id) {
  const list = listTemplates(dataDir).filter((t) => t.id !== id);
  writeTemplates(dataDir, list);
  return list;
}

module.exports = {
  parseWorkbook,
  buildProposal,
  localPlan,
  basicPlan,
  getDraft,
  saveDraft,
  clearDraft,
  listTemplates,
  saveTemplate,
  deleteTemplate,
  WORK_CODES,
  WORK_LABELS
};
