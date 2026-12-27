"use strict";
/* 标准查询核心：解析审计手册 Markdown、检索、摘录与渲染（纯函数，无 DOM 依赖） */
(() => {
  const CATEGORIES = [
    { key: "all", name: "全部内容", group: "" },
    { key: "basics", name: "总则与读取", group: "核心规则" },
    { key: "scoring", name: "评分标准", group: "核心规则" },
    { key: "deduct", name: "重点扣分", group: "核心规则" },
    { key: "workflow", name: "流程与工具", group: "核心规则" },
    { key: "output", name: "输出与示例", group: "核心规则" },
    { key: "measures", name: "措施库", group: "参考手册" },
    { key: "sop", name: "SOP 专项", group: "参考手册" },
    { key: "checklist", name: "核对要点", group: "参考手册" },
    { key: "sop_el", name: "用电安全", group: "SOP 规程" },
    { key: "sop_wp", name: "工作许可证", group: "SOP 规程" },
    { key: "sop_cs", name: "有限空间", group: "SOP 规程" },
    { key: "sop_wh", name: "高处作业", group: "SOP 规程" },
    { key: "sop_hw", name: "动火作业", group: "SOP 规程" },
    { key: "sop_lt", name: "SAM & LOTOTO", group: "SOP 规程" },
    { key: "sop_ch", name: "化学品", group: "SOP 规程" },
    { key: "sop_ra", name: "风险评估", group: "SOP 规程" },
    { key: "sop_tm1", name: "物料搬运与人机工程", group: "培训材料" },
    { key: "sop_tm2", name: "事故事件报告", group: "培训材料" },
    { key: "glossary", name: "术语与缩写", group: "速查" },
    { key: "qa_el", name: "用电安全", group: "EHS 题库知识" },
    { key: "qa_hw", name: "动火与消防", group: "EHS 题库知识" },
    { key: "qa_cs", name: "有限空间", group: "EHS 题库知识" },
    { key: "qa_wh", name: "高处作业", group: "EHS 题库知识" },
    { key: "qa_lt", name: "机械与起重吊装", group: "EHS 题库知识" },
    { key: "qa_ch", name: "化学品管理", group: "EHS 题库知识" },
    { key: "qa_tr", name: "交通与车辆", group: "EHS 题库知识" },
    { key: "qa_hl", name: "职业健康与防护", group: "EHS 题库知识" },
    { key: "qa_en", name: "环保与卫生", group: "EHS 题库知识" },
    { key: "qa_em", name: "应急与事故管理", group: "EHS 题库知识" },
    { key: "qa_ct", name: "承包商与作业许可", group: "EHS 题库知识" },
    { key: "qa_gn", name: "通用安全与行为", group: "EHS 题库知识" }
  ];
  const GROUPS = [
    { title: "核心规则", keys: ["basics", "scoring", "deduct", "workflow", "output"] },
    { title: "参考手册", keys: ["measures", "sop", "checklist"] },
    { title: "SOP 规程", keys: ["sop_el", "sop_wp", "sop_cs", "sop_wh", "sop_hw", "sop_lt", "sop_ch", "sop_ra"] },
    { title: "培训材料", keys: ["sop_tm1", "sop_tm2"] },
    {
      title: "EHS 题库知识",
      keys: ["qa_el", "qa_hw", "qa_cs", "qa_wh", "qa_lt", "qa_ch", "qa_tr", "qa_hl", "qa_en", "qa_em", "qa_ct", "qa_gn"]
    },
    { title: "速查", keys: ["glossary"] }
  ];
  const HOT_QUERIES = ["动火", "高处作业", "有限空间", "临时用电", "上锁挂牌", "缩写", "PPE", "工伤", "人机工程", "重点扣分"];

  const SYNONYMS = {
    "登高": ["高处", "高空"],
    "高空": ["高处", "登高"],
    "高处": ["登高", "高空"],
    "受限空间": ["有限空间", "密闭空间"],
    "密闭空间": ["有限空间"],
    "动火": ["动火作业", "动火作业票"],
    "动火证": ["动火作业", "工作许可证"],
    "电焊": ["动火", "焊接"],
    "焊接": ["动火", "焊工"],
    "气割": ["动火", "切割"],
    "切割": ["动火", "气割"],
    "打磨": ["动火", "防火"],
    "明火": ["动火", "禁火"],
    "临电": ["临时用电"],
    "临时电": ["临时用电"],
    "用电": ["临时用电", "电气"],
    "配电": ["配电箱", "临时用电"],
    "电箱": ["配电箱", "临时用电"],
    "漏保": ["漏电保护"],
    "漏电": ["漏电保护"],
    "loto": ["上锁挂牌", "能量隔离", "能量源"],
    "上锁": ["上锁挂牌", "LOTO", "能量隔离"],
    "挂牌": ["上锁挂牌", "LOTO", "能量隔离"],
    "能量隔离": ["上锁挂牌", "LOTO", "能量源"],
    "氨": ["涉氨", "液氨", "制冷站"],
    "液氨": ["涉氨", "氨", "制冷站"],
    "制冷": ["制冷站", "涉氨", "氨"],
    "冷库": ["制冷站", "涉氨"],
    "起重": ["吊装", "吊车", "起吊", "行车"],
    "吊装": ["起重", "吊车", "起吊"],
    "吊车": ["起重", "吊装", "起吊"],
    "行车": ["起重", "吊装", "起吊"],
    "劳保": ["PPE", "防护用品", "个体防护"],
    "ppe": ["劳保", "防护用品", "个体防护"],
    "防护用品": ["PPE", "劳保", "个体防护"],
    "气瓶": ["乙炔", "氧气", "丙烷"],
    "乙炔": ["气瓶", "动火"],
    "氧气": ["气瓶", "动火"],
    "化学品": ["酸洗", "防化", "MSDS"],
    "酸洗": ["化学品", "防化"],
    "防化": ["化学品", "酸洗", "防化服"],
    "变更": ["变更管理", "重新评估"],
    "缩写": ["术语", "简称", "英文全称"],
    "术语": ["缩写", "定义和缩写"],
    "工伤": ["LTI", "MTI", "MDI", "FAI", "TRI", "TRIFR"],
    "人机工程": ["物料搬运", "MHA", "EWRA"],
    "机器防护": ["SAM", "LOTO", "安全进入机器"],
    "批准": ["审批", "许可"],
    "许可证": ["工作许可证", "作业许可"],
    "审批": ["许可证", "工作许可证"],
    "气体检测": ["检测", "气体"],
    "检测": ["气体检测", "检测记录"]
  };

  function escHtml(s) {
    return String(s == null ? "" : s)
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;");
  }
  function escRegExp(s) {
    return String(s).replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  }

  function trimBody(text) {
    const arr = String(text || "").split("\n");
    const isEdge = (l) => /^\s*$/.test(l) || /^\s*---+\s*$/.test(l);
    while (arr.length && isEdge(arr[0])) arr.shift();
    while (arr.length && isEdge(arr[arr.length - 1])) arr.pop();
    return arr.join("\n").trim();
  }

  function splitCode(text) {
    let m;
    if ((m = text.match(/^(\d+\.\d+)\s+(.+)$/))) return { code: m[1], title: m[2] };
    if ((m = text.match(/^(C-LIB-\d+[A-Z]?|C-SOP-\d+|C\.\d+)\s+(.+)$/))) return { code: m[1], title: m[2] };
    if ((m = text.match(/^(SOP-(?:EL|WP|CS|WH|HW|LT|CH|RA|TM1|TM2)-\d+|KB-GL-\d+|KB-QA-[A-Z]{2}-\d+)\s+(.+)$/))) return { code: m[1], title: m[2] };
    if ((m = text.match(/^(D\d+)\s+(.+)$/))) return { code: m[1], title: m[2] };
    if ((m = text.match(/^附录\s*([A-F])[：:]\s*(.+)$/))) return { code: "附录 " + m[1], title: m[2] };
    if ((m = text.match(/^([一二三四五六七八九十]+)、\s*(.+)$/))) return { code: m[1], title: m[2] };
    if ((m = text.match(/^(示例\s*\d+)[：:]\s*(.+)$/))) return { code: m[1], title: m[2] };
    return { code: "", title: text };
  }

  function categoryOf(text, part) {
    if (/^SOP-EL-/.test(text)) return "sop_el";
    if (/^SOP-WP-/.test(text)) return "sop_wp";
    if (/^SOP-CS-/.test(text)) return "sop_cs";
    if (/^SOP-WH-/.test(text)) return "sop_wh";
    if (/^SOP-HW-/.test(text)) return "sop_hw";
    if (/^SOP-LT-/.test(text)) return "sop_lt";
    if (/^SOP-CH-/.test(text)) return "sop_ch";
    if (/^SOP-RA-/.test(text)) return "sop_ra";
    if (/^SOP-TM1-/.test(text)) return "sop_tm1";
    if (/^SOP-TM2-/.test(text)) return "sop_tm2";
    if (/^KB-GL-/.test(text)) return "glossary";
    const qa = text.match(/^KB-QA-([A-Z]{2})-/);
    if (qa) {
      const map = {
        EL: "qa_el", HW: "qa_hw", CS: "qa_cs", WH: "qa_wh", LT: "qa_lt", CH: "qa_ch",
        TR: "qa_tr", HL: "qa_hl", EN: "qa_en", EM: "qa_em", CT: "qa_ct", GN: "qa_gn"
      };
      return map[qa[1]] || "qa_gn";
    }
    if (/^4\.2(\s|$)/.test(text) || /^C\.10(\s|$)/.test(text)) return "deduct";
    if (/^C-LIB-/.test(text) || /^C\.0(\s|$)/.test(text) || /^附录\s*A[：:]/.test(text)) return "measures";
    if (/^C-SOP-/.test(text) || /^附录\s*C[：:]/.test(text)) return "sop";
    if (/^D\d+(\s|$)/.test(text) || /^附录\s*D[：:]/.test(text)) return "checklist";
    if (/^[12]\.\d+(\s|$)/.test(text)) return "basics";
    if (/^3\.\d+(\s|$)/.test(text) || /^4\.[1345](\s|$)/.test(text)) return "scoring";
    if (/^[五六]、/.test(text)) return "workflow";
    if (/^[七八]、/.test(text) || /^附录\s*[EF][：:]/.test(text) || /^示例\s*\d+/.test(text)) return "output";
    return String(part || "").indexOf("参考手册") >= 0 ? "measures" : "basics";
  }

  function mdInline(s) {
    let out = escHtml(s);
    out = out.replace(/`([^`]+)`/g, (_, c) => "<code>" + c + "</code>");
    out = out.replace(/\*\*([^*]+)\*\*/g, "<strong>$1</strong>");
    return out;
  }

  function renderTable(rowsRaw) {
    const rows = rowsRaw.map((l) =>
      l.trim().replace(/^\|/, "").replace(/\|$/, "").split("|").map((c) => c.trim())
    );
    if (!rows.length) return "";
    const head = rows[0];
    const body = rows.slice(2);
    let html = '<div class="std-table-wrap"><table class="std-table"><thead><tr>';
    head.forEach((c) => { html += "<th>" + mdInline(c) + "</th>"; });
    html += "</tr></thead><tbody>";
    body.forEach((r) => {
      html += "<tr>";
      for (let i = 0; i < head.length; i++) html += "<td>" + mdInline(r[i] || "") + "</td>";
      html += "</tr>";
    });
    return html + "</tbody></table></div>";
  }

  function renderListNodes(nodes) {
    let html = "";
    let i = 0;
    while (i < nodes.length) {
      const ordered = nodes[i].ordered;
      let j = i;
      while (j < nodes.length && nodes[j].ordered === ordered) j++;
      const tag = ordered ? "ol" : "ul";
      html += "<" + tag + ' class="std-list">';
      for (let k = i; k < j; k++) {
        const n = nodes[k];
        html += "<li>" + mdInline(n.text) + (n.children.length ? renderListNodes(n.children) : "") + "</li>";
      }
      html += "</" + tag + ">";
      i = j;
    }
    return html;
  }

  function renderListBlock(listLines) {
    const roots = [];
    const stack = [];
    for (const l of listLines) {
      const lm = l.match(/^(\s*)([-*+]|\d+\.)\s+(.*)$/);
      if (!lm) continue;
      const indent = lm[1].replace(/\t/g, "  ").length;
      const item = { indent, ordered: /^\d+\.$/.test(lm[2]), text: lm[3], children: [] };
      while (stack.length && indent <= stack[stack.length - 1].indent) stack.pop();
      if (stack.length) stack[stack.length - 1].children.push(item);
      else roots.push(item);
      stack.push(item);
    }
    return renderListNodes(roots);
  }

  function markdownToHtml(raw) {
    const lines = String(raw || "").replace(/\r\n?/g, "\n").split("\n");
    const out = [];
    let i = 0;
    const isBlockStart = (l) =>
      /^\s*$/.test(l) ||
      /^\s*```/.test(l) ||
      /^\s*\|/.test(l) ||
      /^\s*>\s?/.test(l) ||
      /^\s*---+\s*$/.test(l) ||
      /^\s*\*\*[^*]+\*\*\s*$/.test(l) ||
      /^\s*([-*+]|\d+\.)\s+/.test(l);
    while (i < lines.length) {
      const line = lines[i];
      if (/^\s*$/.test(line)) { i++; continue; }
      if (/^\s*```/.test(line)) {
        const buf = [];
        i++;
        while (i < lines.length && !/^\s*```/.test(lines[i])) { buf.push(lines[i]); i++; }
        if (i < lines.length) i++;
        out.push('<pre class="std-pre"><code>' + escHtml(buf.join("\n")) + "</code></pre>");
        continue;
      }
      if (/^\s*\|/.test(line) && i + 1 < lines.length && /^\s*\|?\s*:?-{2,}/.test(lines[i + 1])) {
        const tableLines = [];
        while (i < lines.length && /^\s*\|/.test(lines[i])) { tableLines.push(lines[i]); i++; }
        out.push(renderTable(tableLines));
        continue;
      }
      if (/^\s*>\s?/.test(line)) {
        const q = [];
        while (i < lines.length && /^\s*>\s?/.test(lines[i])) { q.push(lines[i].replace(/^\s*>\s?/, "")); i++; }
        out.push('<blockquote class="std-quote">' + q.map(mdInline).join("<br>") + "</blockquote>");
        continue;
      }
      if (/^\s*---+\s*$/.test(line)) { out.push('<hr class="std-hr">'); i++; continue; }
      const subM = line.match(/^\s*\*\*([^*]+)\*\*\s*$/);
      if (subM) {
        out.push('<div class="std-subhead">' + mdInline(subM[1]) + "</div>");
        i++;
        continue;
      }
      if (/^\s*([-*+]|\d+\.)\s+/.test(line)) {
        const block = [];
        while (i < lines.length && /^\s*([-*+]|\d+\.)\s+/.test(lines[i])) { block.push(lines[i]); i++; }
        out.push(renderListBlock(block));
        continue;
      }
      const para = [];
      while (i < lines.length && !isBlockStart(lines[i])) { para.push(lines[i].trim()); i++; }
      if (!para.length) { i++; continue; }
      out.push("<p>" + para.map(mdInline).join("<br>") + "</p>");
    }
    return out.join("\n");
  }

  function plainText(raw) {
    return String(raw || "")
      .replace(/^\s*```.*$/gm, "")
      .replace(/^\s*\|?\s*:?-{2,}[\s|:-]*$/gm, "")
      .replace(/\|/g, " ")
      .replace(/^#{1,6}\s*/gm, "")
      .replace(/^\s*>\s?/gm, "")
      .replace(/\*\*([^*]+)\*\*/g, "$1")
      .replace(/`/g, "")
      .replace(/^\s*([-*+]|\d+\.)\s+/gm, "")
      .replace(/\s+/g, " ")
      .trim();
  }

  function parseManual(raw) {
    const text = String(raw || "").replace(/^\uFEFF/, "").replace(/\r\n?/g, "\n");
    const lines = text.split("\n");
    let manualTitle = "";
    let version = "";
    for (const line of lines) {
      if (!manualTitle) {
        const tm = line.match(/^#\s+(.+?)\s*$/);
        if (tm) manualTitle = tm[1];
      }
      const vm = line.match(/^版本[：:]\s*(.+?)\s*$/);
      if (vm) version = vm[1];
      if (manualTitle && version) break;
    }

    const headings = [];
    let inFence = false;
    for (let i = 0; i < lines.length; i++) {
      if (/^\s*```/.test(lines[i])) { inFence = !inFence; continue; }
      if (inFence) continue;
      const m = lines[i].match(/^(#{1,4})\s+(.+?)\s*$/);
      if (m) headings.push({ idx: i, level: m[1].length, text: m[2] });
    }

    const entries = [];
    let part = "";
    let currentH2 = "";
    for (let hi = 0; hi < headings.length; hi++) {
      const hd = headings[hi];
      const bodyEnd = hi + 1 < headings.length ? headings[hi + 1].idx : lines.length;
      const body = trimBody(lines.slice(hd.idx + 1, bodyEnd).join("\n"));
      if (/^第一部分/.test(hd.text)) { part = "第一部分 · 核心规则"; currentH2 = ""; continue; }
      if (/^第二部分/.test(hd.text)) { part = "第二部分 · 审核参考手册"; currentH2 = ""; continue; }
      if (/^第三部分/.test(hd.text)) { part = "第三部分 · SOP 规程与培训材料"; currentH2 = ""; continue; }
      if (/^第四部分/.test(hd.text)) { part = "第四部分 · 术语与缩写"; currentH2 = ""; continue; }
      if (/^第五部分/.test(hd.text)) { part = "第五部分 · EHS 题库知识"; currentH2 = ""; continue; }
      if (hd.level === 1) continue;
      if (hd.level === 2) currentH2 = hd.text;
      if (!body) continue;
      const { code, title } = splitCode(hd.text);
      const cat = categoryOf(hd.text, part);
      const crumb = [part, hd.level === 2 ? "" : currentH2].filter(Boolean).join(" · ");
      const id = "std-" + entries.length;
      entries.push({
        id,
        order: entries.length,
        code,
        title,
        fullTitle: hd.text,
        raw: body,
        plain: plainText(body),
        html: markdownToHtml(body),
        cat,
        part,
        crumb,
        copy: (code ? code + " " : "") + title + "\n\n" + body
      });
    }

    return {
      title: manualTitle || "工作方法说明书审核规则",
      version: version || "",
      entries,
      categories: CATEGORIES,
      groups: GROUPS,
      hot: HOT_QUERIES
    };
  }

  function tokenize(query) {
    return String(query || "")
      .trim()
      .toLowerCase()
      .split(/[\s,，。；;、]+/)
      .map((x) => x.trim())
      .filter(Boolean);
  }

  function expandToken(tok) {
    const key = String(tok || "").toLowerCase();
    const extra = SYNONYMS[key] || [];
    const out = [tok];
    extra.forEach((x) => {
      if (!out.some((y) => y.toLowerCase() === x.toLowerCase())) out.push(x);
    });
    return out;
  }

  function countOcc(hay, needle) {
    if (!needle) return 0;
    let n = 0;
    let pos = 0;
    while (true) {
      const i = hay.indexOf(needle, pos);
      if (i < 0) break;
      n++;
      pos = i + needle.length;
    }
    return n;
  }

  function search(entries, query, cat) {
    const q = String(query || "").trim();
    const tokens = tokenize(q);
    const catFilter = cat && cat !== "all" ? cat : "";
    const out = [];
    for (const e of entries) {
      if (catFilter && e.cat !== catFilter) continue;
      if (!tokens.length) { out.push({ entry: e, score: 0 }); continue; }
      const hayTitle = ((e.code || "") + " " + e.title + " " + e.fullTitle).toLowerCase();
      const hayBody = e.plain.toLowerCase();
      let score = 0;
      let matchedAll = true;
      for (const tok of tokens) {
        const variants = expandToken(tok);
        let best = -1;
        for (const v of variants) {
          const vl = v.toLowerCase();
          if (!vl) continue;
          let s = 0;
          let hit = false;
          if (hayTitle.indexOf(vl) >= 0) { s += 16; hit = true; }
          if ((e.code || "").toLowerCase().indexOf(vl) >= 0) { s += 8; hit = true; }
          const cnt = countOcc(hayBody, vl);
          if (cnt > 0) { s += Math.min(cnt, 6) * 2; hit = true; }
          if (hit && s > best) best = s;
        }
        if (best < 0) { matchedAll = false; break; }
        score += best;
      }
      if (!matchedAll) continue;
      const whole = q.toLowerCase();
      if (whole.length >= 2) {
        if (hayTitle.indexOf(whole) >= 0) score += 18;
        if (e.title.toLowerCase().indexOf(whole) === 0) score += 12;
        const wc = countOcc(hayBody, whole);
        if (wc > 0) score += Math.min(wc, 3) * 3;
      }
      out.push({ entry: e, score });
    }
    if (tokens.length) out.sort((a, b) => b.score - a.score || a.entry.order - b.entry.order);
    return out;
  }

  function suggestQueries(text) {
    const raw = String(text || "");
    const low = raw.toLowerCase();
    const cands = [];
    const add = (x) => {
      const t = String(x || "").trim();
      if (t.length < 2) return;
      if (!cands.some((c) => c.toLowerCase() === t.toLowerCase())) cands.push(t);
    };
    const eng = raw.match(/[A-Za-z][A-Za-z0-9&/._-]{1,}/g) || [];
    eng.forEach((w) => {
      const k = w.toLowerCase();
      if (SYNONYMS[k]) add(k);
      else if (w.length >= 2 && w.length <= 12) add(w);
    });
    const words = [];
    HOT_QUERIES.forEach((x) => words.push(x));
    CATEGORIES.forEach((c) => {
      if (c.key !== "all") words.push(c.name);
    });
    Object.keys(SYNONYMS).forEach((k) => {
      words.push(k);
      (SYNONYMS[k] || []).forEach((v) => words.push(v));
    });
    [
      "有限空间", "动火作业", "高处作业", "临时用电", "上锁挂牌", "能量隔离", "气体检测",
      "工作许可证", "作业许可", "风险评估", "物料搬运", "人机工程", "事故事件", "变更管理",
      "安全进入机器", "吊装作业", "起重作业", "涉氨", "制冷站", "防护用品", "个体防护",
      "动火监护人", "隔离", "通风", "监护"
    ].forEach((x) => words.push(x));
    const uniq = Array.from(new Set(words.filter((w) => w && w.length >= 2)));
    uniq.sort((a, b) => b.length - a.length);
    for (const w of uniq) {
      if (low.indexOf(w.toLowerCase()) >= 0) add(w);
    }
    return cands;
  }

  function highlightTerms(query) {
    const tokens = tokenize(query);
    const set = [];
    const add = (t) => {
      if (!t) return;
      const low = t.toLowerCase();
      if (!set.some((x) => x.toLowerCase() === low)) set.push(t);
    };
    tokens.forEach((t) => expandToken(t).forEach(add));
    let out = set.filter((x) => x.length >= 2);
    if (!out.length) out = set.filter((x) => !/^\d+$/.test(x));
    if (!out.length) out = set;
    return out.sort((a, b) => b.length - a.length);
  }

  function highlight(html, terms) {
    if (!terms || !terms.length) return html;
    const escd = terms.map((t) => escHtml(t)).filter(Boolean).sort((a, b) => b.length - a.length);
    if (!escd.length) return html;
    const re = new RegExp("(" + escd.map(escRegExp).join("|") + ")", "gi");
    return String(html)
      .split(/(<[^>]*>)/g)
      .map((part) => (/^</.test(part) ? part : part.replace(re, '<mark class="std-mark">$1</mark>')))
      .join("");
  }

  function hitSnippets(entry, terms, max) {
    const limit = max || 2;
    const text = entry.plain || "";
    const lower = text.toLowerCase();
    const starts = [];
    for (const t of terms || []) {
      const tl = String(t || "").toLowerCase();
      if (!tl) continue;
      let pos = 0;
      while (true) {
        const i = lower.indexOf(tl, pos);
        if (i < 0) break;
        if (!starts.some((s) => i >= s.from && i < s.to)) {
          starts.push({ from: i, to: i + tl.length });
        }
        pos = i + tl.length;
      }
    }
    starts.sort((a, b) => a.from - b.from);
    const picked = [];
    for (const s of starts) {
      if (picked.length >= limit) break;
      if (picked.some((p) => Math.abs(p - s.from) < 44)) continue;
      picked.push(s.from);
    }
    if (!picked.length && starts.length) picked.push(starts[0].from);
    return picked.map((idx) => {
      const start = Math.max(0, idx - 34);
      const end = Math.min(text.length, idx + 62);
      const snippet = (start > 0 ? "…" : "") + text.slice(start, end) + (end < text.length ? "…" : "");
      return highlight(escHtml(snippet), terms);
    });
  }

  window.StdCore = {
    parseManual,
    search,
    tokenize,
    suggestQueries,
    highlightTerms,
    highlight,
    hitSnippets,
    markdownToHtml,
    plainText,
    esc: escHtml
  };
})();
