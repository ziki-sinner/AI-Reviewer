"use strict";

function endpointOf(baseURL) {
  const b = String(baseURL || "").trim().replace(/\/+$/, "");
  if (!b) throw new Error("未配置 API baseURL");
  if (/\/chat\/completions$/.test(b)) return b;
  return b + "/chat/completions";
}

function fmtTimeout(ms) {
  const sec = Math.round(ms / 1000);
  if (sec >= 60 && sec % 60 === 0) return `${sec / 60} 分钟`;
  if (sec >= 60) return `${Math.floor(sec / 60)} 分 ${sec % 60} 秒`;
  return `${sec} 秒`;
}

/**
 * 流式调用 OpenAI 兼容接口，返回 { content, reasoning, finishReason, usage }
 */
async function streamChat({ baseURL, apiKey, model, temperature, maxTokens, messages, tools, enableThinking, onDelta, onReasoning, signal, timeoutMs = 600000 }) {
  if (!apiKey) throw new Error("未配置 API Key");
  const url = endpointOf(baseURL);
  const controller = new AbortController();
  const timer = setTimeout(() => controller.abort(new Error(`请求超时（已等待 ${fmtTimeout(timeoutMs)}，可在设置里调大审核超时）`)), timeoutMs);
  const onAbort = () => controller.abort(new Error("已取消"));
  if (signal) {
    if (signal.aborted) onAbort();
    else signal.addEventListener("abort", onAbort, { once: true });
  }
  let resp;
  try {
    resp = await fetch(url, {
      method: "POST",
      headers: {
        "Content-Type": "application/json",
        Authorization: `Bearer ${apiKey}`
      },
      body: JSON.stringify({
        model,
        messages,
        temperature: typeof temperature === "number" ? temperature : 0.1,
        max_tokens: maxTokens || 6000,
        stream: true,
        stream_options: { include_usage: true },
        ...(enableThinking ? { enable_thinking: true } : {}),
        ...(tools && tools.length ? { tools } : {})
      }),
      signal: controller.signal
    });
  } catch (e) {
    clearTimeout(timer);
    const msg = e && e.message ? e.message : String(e);
    if (/^请求超时|^已取消/.test(msg)) throw e;
    const cause = e && e.cause ? e.cause.code || e.cause.message || "" : "";
    throw new Error("连接模型接口失败：" + msg + (cause ? `（${cause}）` : "") + `，地址：${url}`);
  }
  if (!resp.ok) {
    clearTimeout(timer);
    let body = "";
    try {
      body = (await resp.text()).slice(0, 500);
    } catch {}
    throw new Error(`模型接口返回 ${resp.status}：${body || resp.statusText}`);
  }

  const reader = resp.body.getReader();
  const decoder = new TextDecoder("utf-8");
  let buffer = "";
  let content = "";
  let reasoning = "";
  let finishReason = "";
  let usage = null;
  const toolCalls = [];

  // 兼容两类思考返回：独立字段 reasoning_content / reasoning；以及混在 content 里的 <think>...</think>
  let thinkMode = false;
  let tagBuf = "";
  const emitContent = (s) => {
    if (!s) return;
    content += s;
    if (onDelta) onDelta(s);
  };
  const emitReasoning = (s) => {
    if (!s) return;
    reasoning += s;
    if (onReasoning) onReasoning(s);
  };
  const feedContent = (txt) => {
    tagBuf += txt;
    while (tagBuf) {
      if (!thinkMode) {
        const open = tagBuf.indexOf("<think>");
        if (open >= 0) {
          if (open > 0) emitContent(tagBuf.slice(0, open));
          tagBuf = tagBuf.slice(open + 7);
          thinkMode = true;
          continue;
        }
        let cut = tagBuf.length;
        for (let k = Math.min(6, tagBuf.length); k >= 1; k--) {
          if ("<think>".startsWith(tagBuf.slice(-k))) {
            cut = tagBuf.length - k;
            break;
          }
        }
        if (cut > 0) emitContent(tagBuf.slice(0, cut));
        tagBuf = tagBuf.slice(cut);
        break;
      } else {
        const close = tagBuf.indexOf("</think>");
        if (close >= 0) {
          if (close > 0) emitReasoning(tagBuf.slice(0, close));
          tagBuf = tagBuf.slice(close + 8);
          thinkMode = false;
          continue;
        }
        let cut = tagBuf.length;
        for (let k = Math.min(8, tagBuf.length); k >= 1; k--) {
          if ("</think>".startsWith(tagBuf.slice(-k))) {
            cut = tagBuf.length - k;
            break;
          }
        }
        if (cut > 0) emitReasoning(tagBuf.slice(0, cut));
        tagBuf = tagBuf.slice(cut);
        break;
      }
    }
  };

  try {
    while (true) {
      const { value, done } = await reader.read();
      if (done) break;
      buffer += decoder.decode(value, { stream: true });
      let idx;
      while ((idx = buffer.indexOf("\n")) >= 0) {
        const line = buffer.slice(0, idx).trim();
        buffer = buffer.slice(idx + 1);
        if (!line || !line.startsWith("data:")) continue;
        const data = line.slice(5).trim();
        if (data === "[DONE]") continue;
        let obj;
        try {
          obj = JSON.parse(data);
        } catch {
          continue;
        }
        if (obj.usage) usage = obj.usage;
        const choice = obj.choices && obj.choices[0];
        if (!choice) continue;
        if (choice.finish_reason) finishReason = choice.finish_reason;
        const delta = choice.delta || {};
        if (typeof delta.reasoning_content === "string" && delta.reasoning_content) {
          emitReasoning(delta.reasoning_content);
        }
        if (typeof delta.reasoning === "string" && delta.reasoning) {
          emitReasoning(delta.reasoning);
        }
        if (typeof delta.content === "string" && delta.content) {
          feedContent(delta.content);
        }
        if (Array.isArray(delta.tool_calls)) {
          for (const tc of delta.tool_calls) {
            const idx = typeof tc.index === "number" ? tc.index : toolCalls.length;
            if (!toolCalls[idx]) toolCalls[idx] = { id: "", name: "", arguments: "" };
            const item = toolCalls[idx];
            if (tc.id) item.id = tc.id;
            if (tc.function) {
              if (tc.function.name) item.name += tc.function.name;
              if (tc.function.arguments) item.arguments += tc.function.arguments;
            }
          }
        }
      }
    }
  } finally {
    clearTimeout(timer);
    if (signal) signal.removeEventListener("abort", onAbort);
  }
  if (tagBuf) {
    if (thinkMode) emitReasoning(tagBuf);
    else emitContent(tagBuf);
    tagBuf = "";
  }
  const cleaned = toolCalls.filter(Boolean).map((t) => ({
    id: t.id || "call_" + Math.random().toString(36).slice(2, 10),
    name: t.name,
    arguments: t.arguments
  }));
  return { content, reasoning, finishReason, usage, toolCalls: cleaned };
}

module.exports = { streamChat, endpointOf };
