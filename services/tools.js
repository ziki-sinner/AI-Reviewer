"use strict";
const fs = require("node:fs");
const path = require("node:path");
const os = require("node:os");
const XLSX = require("xlsx");
const workbook = require("./workbook.js");
const review = require("./review.js");

const TOOL_LABELS = {
  update_plan: "更新计划",
  list_dir: "列出目录",
  read_excel: "读取工作簿",
  read_file: "读取文件",
  write_file: "写入文件",
  write_excel: "生成 Excel",
  search_library: "查风险措施库",
  run_powershell: "执行 PowerShell",
  review_work_method: "审核工作方法说明书"
};

function toolLabel(name) {
  return TOOL_LABELS[name] || name;
}

const TOOL_DEFS = [
  {
    type: "function",
    function: {
      name: "update_plan",
      description: "创建或更新当前任务的执行计划。多步骤任务第一步必须调用它列出计划，之后每完成一步都调用更新状态。",
      parameters: {
        type: "object",
        properties: {
          steps: {
            type: "array",
            items: {
              type: "object",
              properties: {
                title: { type: "string", description: "步骤描述（中文，动词开头）" },
                status: { type: "string", enum: ["pending", "in_progress", "done"], description: "步骤状态" }
              },
              required: ["title", "status"]
            }
          }
        },
        required: ["steps"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "list_dir",
      description: "列出某个目录下的文件和文件夹（名称、类型、大小）。不传 path 则列用户主目录。",
      parameters: {
        type: "object",
        properties: { path: { type: "string", description: "目录绝对路径，可省略" } }
      }
    }
  },
  {
    type: "function",
    function: {
      name: "read_excel",
      description: "读取 Excel 工作簿内容，按「单元格坐标: 文本」输出，含合并区信息。不传 sheet 时自动识别正文工作表（含“活动次序”表头的那页）。",
      parameters: {
        type: "object",
        properties: {
          file_path: { type: "string", description: "xlsx 文件路径" },
          sheet: { type: "string", description: "工作表名（可选，支持部分匹配）" }
        },
        required: ["file_path"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "read_file",
      description: "读取一个文本文件的内容（只读 UTF-8 文本，默认最多 8000 字符）。",
      parameters: {
        type: "object",
        properties: {
          path: { type: "string", description: "文件路径" },
          max_chars: { type: "number", description: "最多返回字符数，默认 8000" }
        },
        required: ["path"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "write_file",
      description: "把文本内容写入文件（自动创建目录，已存在则覆盖）。用于生成报告、脚本、Markdown 等。",
      parameters: {
        type: "object",
        properties: {
          path: { type: "string", description: "目标文件路径" },
          content: { type: "string", description: "文件内容" }
        },
        required: ["path", "content"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "write_excel",
      description: "生成一个 xlsx 工作簿。可传多个 sheet，每个 sheet 的 rows 是二维数组（第一行通常是表头）。",
      parameters: {
        type: "object",
        properties: {
          file_path: { type: "string", description: "目标 xlsx 路径" },
          sheet_name: { type: "string", description: "单表时的表名，默认 Sheet1" },
          rows: { type: "array", description: "单表时的行数据（二维数组）", items: { type: "array" } },
          sheets: {
            type: "array",
            description: "多表时的定义",
            items: {
              type: "object",
              properties: {
                name: { type: "string" },
                rows: { type: "array", items: { type: "array" } }
              },
              required: ["name", "rows"]
            }
          }
        },
        required: ["file_path"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "search_library",
      description: "在《承包商施工作业风险措施库》中按关键词检索条目，返回匹配条目的任务、工具、检查要点、风险、标准措施原文。",
      parameters: {
        type: "object",
        properties: { keyword: { type: "string", description: "关键词，如 动火、高空、上锁、临时用电、氩弧焊" } },
        required: ["keyword"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "run_powershell",
      description: "在本机执行一段 Windows PowerShell 脚本，返回输出与退出码。用户会看到脚本并确认是否执行。适合查本机信息、处理本机文件；不要用交互式命令，不要做破坏性操作。",
      parameters: {
        type: "object",
        properties: {
          reason: { type: "string", description: "为什么需要执行这段脚本，一句话" },
          script: { type: "string", description: "完整 PowerShell 脚本内容，不要带 markdown 代码围栏" }
        },
        required: ["reason", "script"]
      }
    }
  },
  {
    type: "function",
    function: {
      name: "review_work_method",
      description: "按固定基准（空白模板 + 风险措施库 + 评分规则）审核一份《工作方法说明书》xlsx，返回总分、等级、各维度得分、扣分明细、GAP 清单与修改建议（每条带单元格定位和原文引用）。",
      parameters: {
        type: "object",
        properties: { file_path: { type: "string", description: "待审 xlsx 的完整路径" } },
        required: ["file_path"]
      }
    }
  }
];

function resolvePath(p, ctx) {
  const raw = String(p || "").trim().replace(/^["']|["']$/g, "");
  if (!raw) throw new Error("缺少路径参数");
  if (path.isAbsolute(raw)) return raw;
  const base = (ctx && ctx.workDir) || os.homedir();
  return path.join(base, raw);
}

function defaultDir(ctx) {
  return (ctx && ctx.workDir) || os.homedir();
}

function formatSize(n) {
  if (n < 1024) return n + " B";
  if (n < 1024 * 1024) return (n / 1024).toFixed(1) + " KB";
  return (n / 1024 / 1024).toFixed(1) + " MB";
}

let libraryEntriesCache = null;
function loadLibraryEntries(assets) {
  if (libraryEntriesCache) return libraryEntriesCache;
  const refFile = path.join(assets.__root, "assets", "template", "工作方法说明书模板.xlsx");
  const wb = workbook.readWorkbookFile(refFile);
  const sheet = wb.sheets.find((s) => /风险措施库/.test(s.name));
  if (!sheet) throw new Error("参考基准中没有风险措施库工作表");
  const map = new Map();
  for (const c of sheet.cells) map.set(c.addr, c.text);
  const entries = [];
  let cur = null;
  for (let r = 4; r <= 200; r++) {
    const no = map.get(`A${r}`);
    const rowHas = ["B", "C", "D", "E", "F", "G"].some((col) => map.get(`${col}${r}`));
    if (!rowHas) continue;
    if (no && /^\d+$/.test(no.trim())) {
      cur = {
        no: no.trim(),
        cat: map.get(`B${r}`) || "",
        task: map.get(`C${r}`) || "",
        tool: map.get(`D${r}`) || "",
        check: map.get(`E${r}`) || "",
        risk: map.get(`F${r}`) || "",
        measure: map.get(`G${r}`) || ""
      };
      entries.push(cur);
    } else if (cur) {
      cur.tool = cur.tool || map.get(`D${r}`) || "";
      cur.check = cur.check || map.get(`E${r}`) || "";
      cur.risk = cur.risk || map.get(`F${r}`) || "";
      cur.measure = cur.measure || map.get(`G${r}`) || "";
    }
  }
  libraryEntriesCache = entries;
  return entries;
}

function formatEntry(e) {
  return [
    `[序号 ${e.no}] 分类：${e.cat}｜任务：${e.task || "(未写)"}`,
    `  工具设备：${e.tool || "-"}`,
    `  检查要点：${e.check || "-"}`,
    `  风险：${e.risk || "-"}`,
    `  标准措施：${(e.measure || "-").replace(/\s*\n\s*/g, " / ")}`
  ].join("\n");
}

async function executeTool({ name, args, ctx }) {
  const { dataDir, assets, settings } = ctx;
  switch (name) {
    case "list_dir": {
      const dir = args.path ? resolvePath(args.path, ctx) : defaultDir(ctx);
      const items = fs.readdirSync(dir, { withFileTypes: true });
      const total = items.length;
      const lines = items.slice(0, 200).map((d) => {
        if (d.isDirectory()) return `[目录] ${d.name}/`;
        try {
          const st = fs.statSync(path.join(dir, d.name));
          return `[文件] ${d.name}  ${formatSize(st.size)}`;
        } catch {
          return `[文件] ${d.name}`;
        }
      });
      const text = `目录：${dir}\n共 ${total} 项${total > 200 ? "（仅显示前 200 项）" : ""}\n` + lines.join("\n");
      return { ok: true, summary: `${dir}（${total} 项）`, detail: text, modelText: text };
    }
    case "read_excel": {
      const file = resolvePath(args.file_path, ctx);
      const wb = workbook.readWorkbookFile(file);
      let sheet;
      if (args.sheet) {
        const kw = String(args.sheet).trim();
        sheet = wb.sheets.find((s) => s.name === kw) || wb.sheets.find((s) => s.name.includes(kw));
        if (!sheet) throw new Error(`未找到工作表「${kw}」，现有：${wb.sheets.map((s) => s.name).join("、")}`);
      } else {
        try {
          sheet = workbook.detectTargetSheet(wb).sheet;
        } catch {
          sheet = wb.sheets.find((s) => s.cells.length) || wb.sheets[0];
        }
      }
      let text = workbook.sheetToText(sheet);
      if (text.length > 12000) text = text.slice(0, 12000) + `\n…（已截断，完整内容 ${text.length} 字符）`;
      const head = `文件：${wb.fileName}｜工作表：${wb.sheets.map((s) => s.name).join("、")}\n`;
      return { ok: true, summary: `「${sheet.name}」${sheet.cells.length} 个非空单元格`, detail: text, modelText: head + text };
    }
    case "read_file": {
      const file = resolvePath(args.path, ctx);
      const max = Math.max(500, Math.min(30000, Number(args.max_chars) || 8000));
      let text = fs.readFileSync(file, "utf8");
      if (text.length > max) text = text.slice(0, max) + `\n…（已截断，完整 ${text.length} 字符）`;
      return { ok: true, summary: `读取 ${path.basename(file)}`, detail: text, modelText: `文件：${file}\n` + text };
    }
    case "write_file": {
      const file = resolvePath(args.path, ctx);
      fs.mkdirSync(path.dirname(file), { recursive: true });
      const content = String(args.content == null ? "" : args.content);
      fs.writeFileSync(file, content, "utf8");
      const artifact = { path: file, title: path.basename(file), kind: "file" };
      return {
        ok: true,
        summary: `已写入 ${file}（${content.length} 字符）`,
        detail: `文件：${file}\n长度：${content.length} 字符`,
        modelText: `已写入 ${file}（${content.length} 字符）`,
        artifact
      };
    }
    case "write_excel": {
      const file = resolvePath(args.file_path, ctx);
      let sheets = args.sheets;
      if (!Array.isArray(sheets) || !sheets.length) {
        if (!Array.isArray(args.rows)) throw new Error("缺少 rows 或 sheets 参数");
        sheets = [{ name: args.sheet_name || "Sheet1", rows: args.rows }];
      }
      const wb = XLSX.utils.book_new();
      for (const s of sheets) {
        const ws = XLSX.utils.aoa_to_sheet(Array.isArray(s.rows) ? s.rows : []);
        XLSX.utils.book_append_sheet(wb, ws, String(s.name || "Sheet1").slice(0, 31));
      }
      fs.mkdirSync(path.dirname(file), { recursive: true });
      XLSX.writeFile(wb, file);
      const artifact = { path: file, title: path.basename(file), kind: "excel" };
      const desc = sheets.map((s) => `${s.name}(${(s.rows || []).length} 行)`).join("、");
      return {
        ok: true,
        summary: `已生成 ${file}（${desc}）`,
        detail: `文件：${file}\n工作表：${desc}`,
        modelText: `已生成 ${file}，工作表：${desc}`,
        artifact
      };
    }
    case "search_library": {
      const kw = String(args.keyword || "").trim();
      if (!kw) throw new Error("缺少 keyword 参数");
      const entries = loadLibraryEntries(assets);
      const tokens = kw.split(/[\s,，、]+/).filter(Boolean);
      const hits = entries.filter((e) => {
        const blob = `${e.cat} ${e.task} ${e.tool} ${e.check} ${e.risk} ${e.measure}`;
        return blob.includes(kw) || tokens.some((t) => blob.includes(t));
      });
      if (!hits.length) {
        const tasks = entries.map((e) => `${e.no}:${e.task}`).filter(Boolean).slice(0, 40).join("；");
        const text = `未找到包含「${kw}」的措施库条目。措施库已有任务：${tasks}`;
        return { ok: true, summary: `未命中「${kw}」`, detail: text, modelText: text };
      }
      const top = hits.slice(0, 6);
      const text = `关键词「${kw}」命中 ${hits.length} 条，显示前 ${top.length} 条：\n\n` + top.map(formatEntry).join("\n\n");
      return { ok: true, summary: `命中 ${hits.length} 条（显示 ${top.length} 条）`, detail: text, modelText: text };
    }
    case "review_work_method": {
      const file = resolvePath(args.file_path, ctx);
      const rs = await review.runReviewPipeline({ filePath: file, assets, settings });
      const r = rs.result;
      const brief = {
        fileName: rs.fileName,
        sheet: rs.sheet,
        total: r.total,
        grade: r.grade,
        auditResult: r.audit_result,
        summary: r.summary,
        dimensions: (r.scores || []).map((s) => `${s.dimension_id} ${s.dimension}: ${s.score}/${s.max}`),
        gaps: (r.gaps || []).map((g) => ({ id: g.id, severity: g.severity, type: g.type, loc: g.loc, requirement: g.requirement, current: g.current, suggestion: g.suggestion }))
      };
      const modelText = "审核完成，结果如下（完整结构见系统已展示的结果卡片）：\n" + JSON.stringify(brief, null, 2);
      return {
        ok: true,
        summary: `总分 ${r.total} / 100（${r.grade}）｜${r.audit_result || ""}，GAP ${(r.gaps || []).length} 项`,
        detail: rs.analysis || r.summary || "",
        modelText,
        reviewResult: {
          fileName: rs.fileName,
          filePath: rs.filePath,
          sheet: rs.sheet,
          rubricVersion: rs.rubricVersion,
          analysis: rs.analysis,
          raw: rs.raw,
          result: rs.result,
          validationErrors: rs.validationErrors
        }
      };
    }
    default:
      throw new Error(`未知工具：${name}`);
  }
}

function normalizePlan(args) {
  const steps = Array.isArray(args && args.steps) ? args.steps : [];
  return steps
    .map((s) => {
      if (typeof s === "string") return { title: s, status: "pending" };
      const title = String((s && s.title) || "").trim();
      const st = ["pending", "in_progress", "done"].includes(s && s.status) ? s.status : "pending";
      return { title, status: st };
    })
    .filter((s) => s.title)
    .slice(0, 12);
}

module.exports = { TOOL_DEFS, executeTool, toolLabel, normalizePlan };
