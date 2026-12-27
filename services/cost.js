"use strict";

// DeepSeek 公开价格（元 / 百万 tokens），仅用于界面估算展示，实际以账单为准：
// 输入缓存命中 0.2、输入缓存未命中 2、输出 3
const DEEPSEEK_PRICES = { hit: 0.2, miss: 2, out: 3 };

function normalizeUsage(raw) {
  if (!raw || typeof raw !== "object") return null;
  const prompt = Number(raw.prompt_tokens != null ? raw.prompt_tokens : raw.input_tokens != null ? raw.input_tokens : 0) || 0;
  const completion =
    Number(raw.completion_tokens != null ? raw.completion_tokens : raw.output_tokens != null ? raw.output_tokens : 0) || 0;
  const total = Number(raw.total_tokens != null ? raw.total_tokens : prompt + completion) || 0;
  const details = raw.prompt_tokens_details || raw.input_tokens_details || {};
  const hit = Number(raw.prompt_cache_hit_tokens != null ? raw.prompt_cache_hit_tokens : details.cached_tokens || 0) || 0;
  const miss =
    raw.prompt_cache_miss_tokens != null ? Number(raw.prompt_cache_miss_tokens) || 0 : Math.max(0, prompt - hit);
  if (!prompt && !completion && !total) return null;
  return {
    prompt_tokens: prompt,
    completion_tokens: completion,
    total_tokens: total,
    prompt_cache_hit_tokens: hit,
    prompt_cache_miss_tokens: miss,
    requests: 1
  };
}

function addUsage(a, b) {
  if (!a) return b ? Object.assign({}, b) : null;
  if (!b) return a;
  return {
    prompt_tokens: (a.prompt_tokens || 0) + (b.prompt_tokens || 0),
    completion_tokens: (a.completion_tokens || 0) + (b.completion_tokens || 0),
    total_tokens: (a.total_tokens || 0) + (b.total_tokens || 0),
    prompt_cache_hit_tokens: (a.prompt_cache_hit_tokens || 0) + (b.prompt_cache_hit_tokens || 0),
    prompt_cache_miss_tokens: (a.prompt_cache_miss_tokens || 0) + (b.prompt_cache_miss_tokens || 0),
    requests: (a.requests || 0) + (b.requests || 0)
  };
}

function priceOf(model) {
  if (/deepseek/i.test(String(model || ""))) return DEEPSEEK_PRICES;
  return null;
}

// 返回带估算费用的用量对象；未知模型只给 token 数，不估算金额
function summarizeUsage(model, usage) {
  if (!usage || (!usage.prompt_tokens && !usage.completion_tokens)) return null;
  const p = priceOf(model);
  const out = Object.assign({}, usage);
  if (p) {
    out.costRMB =
      ((usage.prompt_cache_hit_tokens || 0) * p.hit +
        (usage.prompt_cache_miss_tokens || 0) * p.miss +
        (usage.completion_tokens || 0) * p.out) /
      1000000;
  } else {
    out.costRMB = null;
  }
  return out;
}

module.exports = { normalizeUsage, addUsage, summarizeUsage };
