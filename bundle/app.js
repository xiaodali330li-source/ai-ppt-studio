// AI PPT Studio — a presentation workspace that lives inside Anna.
//
// A pure UI bundle (`static-spa`, no Executa). It talks to Anna only through
// the Host API: `llm.complete` drafts and revises the deck, `image.generate`
// illustrates a slide, `upload.inline` hands back a shareable .pptx link, and
// `storage` keeps the draft. The .pptx itself is rendered in the browser by a
// vendored copy of PptxGenJS, so exports are real, editable PowerPoint files
// and never need a server round-trip.

const SDK_URL = "/static/anna-apps/_sdk/latest/index.js";
let AnnaAppRuntime = null;

// ── constants ───────────────────────────────────────────────────────────────

const DRAFT_KEY = "deck/current";
// Bumped on every push. Bundle assets are served `immutable`, so a stale copy in
// a long-lived window is easy to mistake for a broken build — the stamp makes
// "which code is actually running" observable.
const BUILD = "r19";
const PPTX_MIME =
  "application/vnd.openxmlformats-officedocument.presentationml.presentation";

// Six design systems, not six colour pickers. A magazine spread and a launch
// deck differ in more than hue, so each entry carries the palette *and* the two
// decisions the renderer cannot guess: the hairline colour (`rule`, which has
// to read on both light and dark grounds) and whether display type is set in a
// serif. Both the canvas and the .pptx painter read these same fields, which is
// what keeps the preview honest about the exported file.
const TEMPLATES = {
  paper: {
    label: "编辑·米白",
    note: "暖白纸、衬线大字、朱红点缀",
    serif: true,
    bg: "FAF8F4",
    bg2: "EFE9DF",
    title: "121212",
    text: "4A443C",
    accent: "B23A2E",
    rule: "CFC6B6",
    swatch: "#FAF8F4",
  },
  midnight: {
    label: "墨夜·金",
    note: "近黑底、金色点缀、衬线大字",
    serif: true,
    bg: "0E0E10",
    bg2: "1B1B1F",
    title: "F5F1E8",
    text: "B6B0A6",
    accent: "D9A557",
    rule: "4A4A54",
    swatch: "#0E0E10",
  },
  forest: {
    label: "图册·墨绿",
    note: "墨绿底、薄荷点缀、无衬线",
    serif: false,
    bg: "0D1A16",
    bg2: "16302A",
    title: "EAF6EF",
    text: "A9C9BC",
    accent: "4FD1A5",
    rule: "2E5449",
    swatch: "#0D1A16",
  },
  sunset: {
    label: "暮紫·陶土",
    note: "深紫底、陶土点缀、衬线大字",
    serif: true,
    bg: "1A1020",
    bg2: "331A38",
    title: "FBF0F4",
    text: "D9BCCB",
    accent: "F08A6B",
    rule: "4A2C52",
    swatch: "#1A1020",
  },
  clay: {
    label: "陶土·米砂",
    note: "米砂底、砖红点缀、衬线大字",
    serif: true,
    bg: "F4EDE4",
    bg2: "E6DACB",
    title: "241C16",
    text: "55483C",
    accent: "A6533A",
    rule: "D6C7B2",
    swatch: "#F4EDE4",
  },
  mono: {
    label: "单色·黑白",
    note: "纯白底、纯黑强调、无衬线",
    serif: false,
    bg: "FFFFFF",
    bg2: "F1F1F1",
    title: "111111",
    text: "4D4D4D",
    accent: "111111",
    rule: "C8C8C8",
    swatch: "#FFFFFF",
  },
};

const LAYOUTS = [
  ["title", "封面"],
  ["section", "章节"],
  ["bullets", "要点"],
  ["two-column", "两栏"],
  ["quote", "引用"],
  ["image-right", "图文"],
  ["image-full", "大图"],
];

// Five art directions for the built-in illustrations, and five background
// textures. Both are picked automatically from the template, but the user can
// override either one deck-wide — that is the whole point of shipping a library
// rather than a single house style.
const ART_STYLES = [
  ["auto", "自动"],
  ["tech", "科技"],
  ["business", "商务"],
  ["minimal", "简约"],
  ["casual", "休闲"],
  ["design", "设计"],
];

const TEMPLATE_ART = {
  paper: "design",
  midnight: "tech",
  forest: "casual",
  sunset: "design",
  clay: "business",
  mono: "minimal",
};

const BG_STYLES = [
  ["auto", "自动"],
  ["none", "纯色"],
  ["grid", "网格"],
  ["dots", "点阵"],
  ["hatch", "斜纹"],
  ["wash", "色晕"],
  ["grain", "纸纹"],
  ["arc", "弧线"],
];

const TEMPLATE_BG = {
  paper: "grain",
  midnight: "dots",
  forest: "wash",
  sunset: "arc",
  clay: "grain",
  mono: "grid",
};

const FONT = "Microsoft YaHei"; // CJK-safe in PowerPoint, fine for Latin too
// The serif display face. A .pptx text run takes exactly one font name and the
// file is opened on machines we cannot inspect, so this is the face that is
// most likely to exist (Georgia ships with macOS, Windows and Office on Mac);
// CJK glyphs fall through to whatever serif the reader's OS owns. The canvas
// uses a full stack instead — see `--font-display` in style.css.
const DISPLAY_FONT = "Georgia";

const DECK_SCHEMA = `{
  "title": "整篇演示的标题（字符串）",
  "slides": [
    {
      "layout": "title | section | bullets | two-column | quote | image-right | image-full",
      "title": "本页标题",
      "subtitle": "副标题，只有 title / section 版式才需要，其它版式填空字符串",
      "bullets": ["要点一", "要点二", "要点三"],
      "quote": "被引用的一句话，只有 quote 版式使用，否则空字符串",
      "notes": "演讲者备注：1 句话",
      "imagePrompt": "可选，想指定真实照片时才填英文提示词；不确定就留空字符串"
    }
  ]
}`;

const GEN_SYSTEM = `你是 AI PPT Studio 的杂志编辑，负责把一个主题编成一份可以直接开讲的演示文稿。

输出要求（务必严格遵守）：
1. 只输出一个 JSON 对象，不要 markdown 代码围栏，不要任何解释性文字。
2. JSON 结构必须完全符合下面这个 schema：
${DECK_SCHEMA}
3. slides 共 6-8 页：第一页用 "title" 版式（封面）；用 1-2 个 "section" 版式切分部分；正文页一律用 "bullets"；最多 1 页 "two-column"；用 1 页 "quote" 放一句点睛的话。
4. 这是按杂志排版的稿子，节奏比信息量重要：每页 bullets 3-4 条，每条不超过 16 个汉字（或 12 个英文单词），要短到一眼能扫完，写结论而不是口号。
5. notes 每页只写 1 句话，不要写成段落。
6. 配图由系统自动安排，你不用管：正文页的插图会由内置素材库自动补上，所以 imagePrompt 一律留空字符串 "" 即可。
7. 写得越短越好，但不要漏页：页数和每条要点都按上面的数量给足。
8. 语言跟随主题语言：主题是中文就用中文写内容。`;

const REVISE_SYSTEM = `你是 AI PPT Studio 的改稿助手。你会收到一份完整的演示文稿 JSON 和一条用户指令。
你不需要返回整篇，只需要返回"改动"——一份补丁 JSON。没有改动的页面一个字都不要重发。

输出要求：
1. 只输出一个 JSON 对象，不要 markdown 代码围栏，不要任何解释。
2. 补丁结构如下，字段都可选，没有改动就不要让这个字段出现：
{
  "theme": "paper",
  "title": "新的演示标题",
  "changes": [
    { "op": "replace", "index": 2, "slide": { …该页的完整对象… } },
    { "op": "insert",  "at": 3,    "slide": { …新页的完整对象… } },
    { "op": "delete",  "index": 5 }
  ]
}
3. index / at 都是 0-based 的幻灯片下标。replace 的 slide 必须是该页的完整对象（layout / title / subtitle / bullets / quote / notes / imagePrompt 全部给出），不要只给改动的字段。insert 的 at 表示新页插到该下标之前，追加到末尾就填当前页数。delete 删除该下标的那一页。
4. 只改用户真正要求的部分，其余字段与页面原样保留（包括措辞）。
5. 版式只能取输入里出现过的取值，不要发明新版式。
6. 语言与原文保持一致。
7. theme 只能取这六个值之一："paper"（编辑·米白，暖白纸）、"midnight"（墨夜·金）、"forest"（图册·墨绿）、"sunset"（暮紫·陶土）、"clay"（陶土·米砂）、"mono"（单色·黑白）。用户说"浅色调 / 亮一点 / 清爽"一律用 "paper"；不涉及配色就不要给 theme。
8. 作用范围由你从指令里读出来，没有别的开关：只说到某一页或「这一页」就只动那一页；讲到整体风格、配色、语气、篇幅就逐页 replace。
9. 每页都要带上 imagePrompt：原本有配图的页原样保留，除非用户明确要求换图或加图。
10. 如果这条指令在当前文档上不产生任何改动，changes 返回 []。`;

const QUICK = [
  ["更简洁", "整体更简洁：每个要点不超过 12 个字，删掉冗余页。"],
  ["更正式", "把整篇的措辞改得更正式、更像面向管理层汇报。"],
  ["加一页", "在最后追加一页总结（版式 bullets，4 条要点）。"],
  ["压成 3 条", "把当前这一页的要点压缩成 3 条，每条更精炼。"],
  ["补备注", "为每一页补上更完整的演讲者备注（3-4 句）。"],
];

// ── tiny helpers ────────────────────────────────────────────────────────────

const $ = (id) => document.getElementById(id);

function el(tag, cls, props) {
  const n = document.createElement(tag);
  if (cls) n.className = cls;
  if (props) Object.assign(n, props);
  return n;
}

function str(v) {
  return typeof v === "string" ? v.trim() : v == null ? "" : String(v).trim();
}

function uid() {
  return Math.random().toString(36).slice(2, 9) + Date.now().toString(36).slice(-3);
}

function theme() {
  return TEMPLATES[state.deck?.theme] || TEMPLATES.midnight;
}

// ── state ───────────────────────────────────────────────────────────────────

const state = {
  anna: null,
  connected: false,
  deck: null, // { title, topic, theme, slides: [] }
  selected: 0,
  chat: [],
  busy: false,
  totals: { calls: 0, tokens: 0 },
  // Last measurements, kept here because `renderAll()` re-renders the status
  // bar with no arguments — passing nothing used to blank the timing line, so
  // the numbers were never visible after an edit completed.
  lastModel: "",
  lastMs: null,
  lastTtft: 0,
  lastUsage: null,
  lastShare: null,
  saveTimer: null,
};

const currentSlide = () => state.deck?.slides?.[state.selected] || null;

function emptyDeck() {
  return { title: "未命名演示", topic: "", theme: "midnight", art: "auto", bg: "auto", slides: [] };
}

// ── bootstrap ───────────────────────────────────────────────────────────────

async function init() {
  // Guarded: a cached index.html without the footer slot must not break boot.
  const buildEl = $("build");
  if (buildEl) buildEl.textContent = `build ${BUILD}`;
  buildThemeSwatches();
  buildThemeSelect();
  buildLayoutSelect();
  buildArtSelect();
  buildBgSelect();
  buildQuickChips();
  wireInputs();
  observeStage();
  setBusy(false); // declare the resting state once, before anything can run

  const anna = await connect();
  let restored = false;
  if (anna) {
    try {
      restored = await loadDraft(anna);
    } catch (e) {
      console.warn("draft load failed", e);
    }
  }
  if (!restored) state.deck = emptyDeck();

  $("deck-title").value = state.deck.title || "";
  $("topic").value = state.deck.topic || "";

  if (anna) {
    anna.on?.("entry_payload", (p) => onEntryPayload(p));
    if (anna.entryPayload) onEntryPayload(anna.entryPayload, true);
  }

  renderAll();
  updateConnectionStatus();
  pushChat(
    "note",
    anna
      ? "你好，我是 AI PPT Studio 的改稿助手。先在上面输入主题生成初稿，然后可以直接改字，或用一句话让我重写某一页/整篇。"
      : "当前不在 Anna 页面里（独立预览）。界面与 .pptx 导出都可以用，点右上角「示例」载入一份样例。",
  );
}

async function connect() {
  try {
    // Dynamic import so a missing/unreachable SDK degrades to the standalone
    // preview instead of killing the whole module (a static import would blank
    // the page). Same-origin, so it is allowed by `script-src 'self'`.
    if (!AnnaAppRuntime) {
      const mod = await import(SDK_URL);
      AnnaAppRuntime = mod.AnnaAppRuntime || mod.default;
    }
    const anna = await AnnaAppRuntime.connect();
    state.anna = anna;
    state.connected = true;
    applyHostTheme(anna.theme);
    anna.onThemeChange?.(({ theme: t }) => applyHostTheme(t));
    return anna;
  } catch (e) {
    console.warn("AnnaAppRuntime.connect() unavailable:", e?.message || e);
    state.connected = false;
    return null;
  }
}

function applyHostTheme(t) {
  document.documentElement.dataset.theme = t === "light" ? "light" : "dark";
}

// ── persistence ─────────────────────────────────────────────────────────────

async function loadDraft(anna) {
  const res = await anna.storage.get({ key: DRAFT_KEY });
  const v = res && res.exists ? res.value : null;
  if (v && Array.isArray(v.slides) && v.slides.length) {
    adoptDeck(v);
    return true;
  }
  const rs = anna.runtimeState || {};
  const v2 = rs[DRAFT_KEY];
  if (v2 && Array.isArray(v2.slides) && v2.slides.length) {
    adoptDeck(v2);
    return true;
  }
  return false;
}

function adoptDeck(v) {
  state.deck = {
    title: str(v.title) || "未命名演示",
    topic: str(v.topic),
    theme: TEMPLATES[v.theme] ? v.theme : "midnight",
    art: ART_STYLES.some(([k]) => k === v.art) ? v.art : "auto",
    bg: BG_STYLES.some(([k]) => k === v.bg) ? v.bg : "auto",
    slides: v.slides.map((s) => ({
      id: str(s.id) || uid(),
      layout: LAYOUTS.some((l) => l[0] === s.layout) ? s.layout : "bullets",
      title: str(s.title),
      subtitle: str(s.subtitle),
      bullets: Array.isArray(s.bullets) ? s.bullets.map(str).filter(Boolean) : [],
      quote: str(s.quote),
      notes: str(s.notes),
      imagePrompt: str(s.imagePrompt),
      imageUrl: str(s.imageUrl),
      artSeed: Number(s.artSeed) || 0,
    })),
  };
  state.selected = 0;
}

function scheduleSave() {
  if (!state.anna || !state.deck) return;
  clearTimeout(state.saveTimer);
  state.saveTimer = setTimeout(saveNow, 700);
}

async function saveNow() {
  if (!state.anna || !state.deck) return;
  try {
    const { anna } = state;
    await anna.storage.set({
      key: DRAFT_KEY,
      value: state.deck,
      metadata: { app: "deck-studio", slides: state.deck.slides.length },
      tags: ["deck", "draft"],
    });
  } catch (e) {
    console.warn("draft save failed", e);
  }
}

// Entry payload: another agent (or the deck) opened AI PPT Studio with a topic.
function onEntryPayload(payload, initial = false) {
  if (!payload || typeof payload !== "object") return;
  const topic = str(payload.topic || payload.title || payload.prompt);
  if (topic) $("topic").value = topic;
  if (payload.instructions) $("chat-input").value = str(payload.instructions);
  if (!topic) {
    if (!initial) pushChat("note", "收到一次空的运行指令，没有可用的主题。");
    return;
  }
  const hasContent = state.deck && state.deck.slides.length > 0;
  if (!hasContent || payload.regenerate === true) {
    generateDeck(topic);
  } else {
    pushChat(
      "note",
      `收到新主题「${topic}」。当前草稿会保留；点「✨ 生成初稿」可据此重新生成。`,
    );
  }
}

// ── LLM ─────────────────────────────────────────────────────────────────────

// Left to itself the host answers `llm.complete` with "the cheapest model the
// catalogue still marks active", and its catalogue drifts behind the upstream
// providers: it kept advertising a retired OpenRouter model as active, so the
// default route 404s on every single call. We therefore name the model on every
// request and never let the drifting default pick for us.
//
// Which one to name is a latency question, not a price one. The catalogue's own
// `speed_tier` / `thinking` fields settle it: `qwen3.8-flash` is cheaper
// (CU 0.95) but carries no speed tier and ships `thinking.defaultEnabled: true`
// — a reasoning model that, on Qwen, spends that reasoning *inside* maxTokens.
// The visible output then starts late, which reads as "stuck". `qwen3.6-flash`
// is rated `fast`, can disable thinking, and costs 1.99 CU: the cheapest fast
// tier in the catalogue.
const MODEL_PREFERRED = { hints: [{ name: "qwen3.6-flash" }] }; // Qwen intl, CU 1.99, speed_tier=fast
// The sibling, same provider. It is the cheaper one, so it is also the most
// likely to be retired first — worth one retry before we give up on the call.
const MODEL_FALLBACK = { hints: [{ name: "qwen3.8-flash" }] }; // Qwen intl, CU 0.95

function isStaleModelError(e) {
  const msg = String(e?.message || e?.data?.message || e || "");
  return /APP_PROVIDER_ERROR|ModelNotFound|no longer available|no eligible model/i.test(msg);
}

// ── llm ─────────────────────────────────────────────────────────────────────
// `llm.complete` is non-streaming by contract: the whole answer lands in a
// single chunk once the provider has finished, so drafting a deck means a
// minute of a frozen "处理中…". `llm.stream` takes the identical request, pushes
// token frames over the window's rpc channel, and lets the UI show the answer
// growing. We accumulate the frames ourselves — the terminal frame drops
// `content.text` once the output passes ~48 KB.
async function callLLM({ system, user, maxTokens = 2048, temperature = 0.65, onProgress }) {
  const anna = state.anna;
  if (!anna) throw new Error("未连接到 Anna 宿主，无法调用模型（请从 Anna 里打开本应用）");
  const args = {
    messages: [{ role: "user", content: user }],
    systemPrompt: system,
    maxTokens,
    temperature,
    // Both models *can* disable reasoning; whether the host already does so is
    // not something to bet the user's patience on. Every reasoning token is a
    // token they wait for with nothing on screen.
    thinking: false,
  };
  const streamable = typeof anna.llm.stream === "function";
  const t0 = performance.now();
  let text = "";
  let firstTokenAt = 0;

  const once = async (prefs) => {
    if (!streamable) {
      const r = await anna.llm.complete({ ...args, modelPreferences: prefs });
      text = r?.content?.text || "";
      return r;
    }
    const stream = await anna.llm.stream({ ...args, modelPreferences: prefs });
    let done = null;
    let n = 0;
    for await (const frame of stream) {
      if (frame?.event === "model_token") {
        if (!firstTokenAt) firstTokenAt = performance.now();
        text += frame.text || "";
        // Repainting on every token costs more than the tokens do.
        // The raw text goes along with the count so a caller can start showing
        // finished work long before the model stops talking.
        if (onProgress && ++n % 12 === 0) onProgress(text.length, text);
      } else if (frame?.event === "complete") {
        done = frame;
      }
    }
    if (onProgress) onProgress(text.length, text);
    if (done && !text) text = done?.content?.text || "";
    return done;
  };

  let res;
  try {
    res = await once(MODEL_PREFERRED);
  } catch (e) {
    if (!isStaleModelError(e)) throw e;
    const pinned = MODEL_FALLBACK.hints[0].name;
    pushChat("note", `首选模型不可用，已改用 ${pinned} 重试…`);
    text = "";
    try {
      res = await once(MODEL_FALLBACK);
    } catch (e2) {
      throw new Error(`${e2.message} ｜ 已尝试备用模型 ${pinned}，仍然失败`);
    }
  }

  if (res?.stopReason === "maxTokens") {
    // Truncated at the cap: half-written JSON, and a generic "失败" would hide it.
    pushChat("note", `模型输出撞到了 ${maxTokens} token 上限，结果可能不完整。`);
  }
  if (res?._meta?.thinking?.enabled === true) {
    // Reasoning was not actually disabled upstream. Say so once: it explains a
    // long silence far better than "有点慢" does.
    pushChat("note", "这次调用模型仍在后台推理（thinking 没被关掉），首字会明显偏慢。");
  }
  const usage = res?.usage || {};
  state.totals.calls += 1;
  state.totals.tokens += usage.totalTokens || 0;
  renderStatus(
    res?.model,
    Math.round(performance.now() - t0),
    usage,
    firstTokenAt ? Math.round(firstTokenAt - t0) : 0,
  );
  return { text, res };
}

function extractJson(text) {
  let t = String(text || "").trim();
  t = t.replace(/^```(?:json)?/i, "").replace(/```\s*$/, "").trim();
  const a = t.indexOf("{");
  const b = t.lastIndexOf("}");
  if (a < 0 || b <= a) throw new Error("模型没有返回可解析的 JSON");
  return JSON.parse(t.slice(a, b + 1));
}

function slideShape(s) {
  return {
    layout: s.layout,
    title: s.title,
    subtitle: s.subtitle,
    bullets: s.bullets,
    quote: s.quote,
    notes: s.notes,
    imagePrompt: s.imagePrompt,
  };
}

function normalizeSlide(s) {
  const layout = LAYOUTS.some((l) => l[0] === s?.layout) ? s.layout : "bullets";
  return {
    id: uid(),
    layout,
    title: str(s?.title),
    subtitle: str(s?.subtitle),
    bullets: Array.isArray(s?.bullets) ? s.bullets.map(str).filter(Boolean) : [],
    quote: str(s?.quote),
    notes: str(s?.notes),
    imagePrompt: str(s?.imagePrompt),
    imageUrl: "",
    // Which built-in illustration this page gets. Bumping it walks the library,
    // so 「⟳ 换素材」 needs no state beyond a counter.
    artSeed: Number(s?.artSeed) || 0,
  };
}

// Pulls out of a half-received JSON stream every slide object whose closing
// brace has actually arrived. String literals and escapes are tracked so a
// brace inside a bullet cannot close an object early, and each candidate still
// has to survive `JSON.parse` and carry a known layout — a page that is only
// written halfway can never reach the canvas.
function harvestDraft(text) {
  const out = { title: "", slides: [] };
  const t = String(text || "");
  const m = /"title"\s*:\s*"((?:[^"\\]|\\.)*)"/.exec(t);
  if (m) {
    try {
      out.title = JSON.parse(`"${m[1]}"`);
    } catch {
      /* the title is still being written — no harm done */
    }
  }
  const anchor = t.indexOf('"slides"');
  if (anchor < 0) return out;
  let depth = 0;
  let start = -1;
  let inStr = false;
  let esc = false;
  for (let i = anchor; i < t.length; i++) {
    const c = t[i];
    if (inStr) {
      if (esc) esc = false;
      else if (c === "\\") esc = true;
      else if (c === '"') inStr = false;
      continue;
    }
    if (c === '"') inStr = true;
    else if (c === "{") {
      if (depth === 0) start = i;
      depth += 1;
    } else if (c === "}") {
      depth -= 1;
      if (depth === 0 && start >= 0) {
        try {
          const obj = JSON.parse(t.slice(start, i + 1));
          if (obj && LAYOUTS.some(([v]) => v === obj.layout)) out.slides.push(obj);
        } catch {
          /* malformed fragment — ignored, the next frame will carry it whole */
        }
        start = -1;
      }
    }
  }
  return out;
}

// The draft as it stands right now, styled the way the finished one will be.
function draftFrom(partial, topic) {
  const prev = state.deck;
  const deck = {
    title: str(partial.title) || str(prev?.title) || topic,
    topic,
    theme: TEMPLATES[prev?.theme] ? prev.theme : "midnight",
    art: ART_STYLES.some(([k]) => k === prev?.art) ? prev.art : "auto",
    bg: BG_STYLES.some(([k]) => k === prev?.bg) ? prev.bg : "auto",
    slides: partial.slides.map(normalizeSlide),
  };
  illustrateLocally(deck);
  return deck;
}

async function generateDeck(topic) {
  topic = str(topic);
  if (!topic) {
    setStatus("先在输入框里写一个主题。");
    $("topic").focus();
    return;
  }
  if (state.busy) return;
  setBusy(true, "正在生成初稿…");
  let rendered = 0;
  try {
    const { text } = await callLLM({
      system: GEN_SYSTEM,
      user: `主题：${topic}\n请生成这份演示文稿的初稿。`,
      maxTokens: 2048,
      temperature: 0.6,
      // Stream a usable deck instead of a spinner. The model writes the pages in
      // order, so each page is on screen the moment its brace closes — the wait
      // is the same, but it is spent looking at a deck rather than at nothing.
      onProgress: (n, raw) => {
        const partial = harvestDraft(raw);
        if (partial.slides.length <= rendered) {
          setBusyText(`正在生成初稿… 已收到 ${n} 字`);
          return;
        }
        rendered = partial.slides.length;
        state.deck = draftFrom(partial, topic);
        state.selected = Math.min(state.selected, state.deck.slides.length - 1);
        renderAll();
        // Enough is on screen to be worth looking at, so stop covering it. The
        // action buttons stay disabled: `state.busy` is still true and the last
        // frame overwrites the deck anyway. Progress moves to the status bar.
        $("busy").hidden = true;
        setStatus(`正在生成初稿… 已成形 ${rendered} 页`);
      },
    });
    const raw = extractJson(text);
    if (!Array.isArray(raw.slides) || !raw.slides.length) {
      throw new Error("模型返回了空的幻灯片列表");
    }
    // The last frame is authoritative: whatever the progressive renders guessed
    // along the way is replaced by the fully-formed document.
    state.deck = draftFrom(raw, topic);
    state.selected = 0;
    $("deck-title").value = state.deck.title;
    state.lastShare = null;
    pushChat(
      "assistant",
      `初稿完成，共 ${state.deck.slides.length} 页，套用「${theme().label}」；每一页的插图已经用内置素材库配好了，不用再等出图。左侧选页、中间直接改字；哪一页想换成真实照片，选中它点「🎨 生成配图」。`,
    );
    renderAll();
    saveNow();
    setStatus("初稿已生成。");
    if (state.anna) await state.anna.window.set_title({ title: state.deck.title });
  } catch (e) {
    pushError("生成初稿失败", e);
  } finally {
    setBusy(false);
  }
}

async function revise(instruction) {
  instruction = str(instruction);
  if (!instruction) return;
  if (state.busy) return;
  const deck = state.deck;
  if (!deck || !deck.slides.length) {
    setStatus("先生成一份初稿，或点「＋ 新增一页」再让我改。");
    return;
  }
  // Full document in, patch out. The model still sees every page — that is what
  // lets it judge scope from the sentence — but it only rewrites the pages it
  // touches. Asking for the whole deck back meant a four-word instruction bought
  // ten pages of output tokens, and output tokens are the latency.
  const sent = { theme: deck.theme, title: deck.title, slides: deck.slides.map(slideShape) };
  const user = [
    "当前演示文稿 JSON（0-based 幻灯片索引）：",
    JSON.stringify(sent),
    "",
    `用户此刻正在看第 ${state.selected + 1} 页（索引 ${state.selected}）。`,
    "作用范围由你根据指令判断：只说到某一页或「这一页」的，就只改那一页；讲整体风格、配色、语气、篇幅的，就整篇处理。指令没提到的内容必须原样保留。",
    `用户指令：${instruction}`,
    "",
    "返回改动补丁 JSON（只包含改动，不要重发整篇）。",
  ].join("\n");

  pushChat("user", instruction);
  setBusy(true, "正在改稿…");
  try {
    const { text } = await callLLM({
      system: REVISE_SYSTEM,
      user,
      maxTokens: 2048,
      temperature: 0.5,
      onProgress: (n) => setBusyText(`正在改稿… 已收到 ${n} 字`),
    });
    const parts = applyPatch(deck, extractJson(text));
    state.selected = Math.min(state.selected, deck.slides.length - 1);
    $("deck-title").value = deck.title;
    state.lastShare = null;
    // Report what actually changed. A blanket "已更新" after a no-op round-trip
    // reads as a lie and hides the fact that the instruction was ignored.
    pushChat(
      "assistant",
      parts.length
        ? `已更新：${parts.join("；")}。`
        : "模型判断这条指令不需要改动文档（返回了空补丁）—— 换个更具体的说法再试，例如「把第 2 页压成 3 条要点」。",
    );
    renderAll();
    saveNow();
    setStatus("改稿完成。");
  } catch (e) {
    pushError("改稿失败", e);
  } finally {
    setBusy(false);
  }
}

// Apply the model's patch. Every index refers to the document it was shown, so
// deletions run first (descending) and inserts are clamped — otherwise a patch
// that both deletes and inserts would land on shifted positions.
function applyPatch(deck, patch) {
  const parts = [];
  const nextTheme = TEMPLATES[str(patch?.theme)] ? str(patch.theme) : "";
  if (nextTheme && nextTheme !== deck.theme) {
    deck.theme = nextTheme;
    parts.push(`配色换成「${TEMPLATES[nextTheme].label}」`);
  }
  const newTitle = str(patch?.title);
  if (newTitle && newTitle !== deck.title) {
    deck.title = newTitle;
    parts.push("标题已更新");
  }

  const ops = Array.isArray(patch?.changes) ? patch.changes.filter(Boolean) : [];
  const idx = (v) => (Number.isInteger(Number(v)) ? Number(v) : -1);

  const dels = ops
    .filter((o) => o.op === "delete")
    .map((o) => idx(o.index))
    .sort((a, b) => b - a);
  for (const i of dels) {
    if (i < 0 || i >= deck.slides.length) continue;
    deck.slides.splice(i, 1);
    parts.push(`删除第 ${i + 1} 页`);
  }

  for (const o of ops.filter((o) => o.op === "insert")) {
    const raw = idx(o.at);
    const at = Math.max(0, Math.min(raw < 0 ? deck.slides.length : raw, deck.slides.length));
    deck.slides.splice(at, 0, normalizeSlide(o.slide));
    parts.push(`新增第 ${at + 1} 页`);
  }

  const replaced = [];
  for (const o of ops.filter((o) => o.op === "replace")) {
    const i = idx(o.index);
    const prev = deck.slides[i];
    if (!prev) continue;
    // Merge onto the current page so a partial `slide` still yields a valid one.
    const ns = normalizeSlide({ ...slideShape(prev), ...(o.slide || {}) });
    // Artwork survives an edit that only touched the text.
    if (prev.imageUrl) {
      ns.imageUrl = prev.imageUrl;
      ns.id = prev.id;
    }
    ns.artSeed = Number(prev.artSeed) || 0;
    if (!ns.imagePrompt) ns.imagePrompt = prev.imagePrompt;
    deck.slides[i] = ns;
    replaced.push(i + 1);
  }
  if (replaced.length) {
    replaced.sort((a, b) => a - b);
    parts.push(
      `第 ${replaced.slice(0, 8).join("、")} 页${replaced.length > 8 ? ` 等 ${replaced.length} 页` : ""}有改动`,
    );
  }
  return parts;
}

// Which frame is this image going into? That decides both the shape the model
// is asked to draw and how much of it to draw:
//
//   • the inline plate on an image-right page is a hair over square and about
//     356 CSS px wide. A 0.5K square is already more pixels than that frame can
//     show, and it is roughly a quarter of the work of 1K — which matters,
//     because per-pixel work is the only thing that reliably shortens this call
//     (see the note in `generateImage`).
//   • a full-bleed page is the whole 16:9 canvas, so it asks for 1K and the
//     matching ratio.
//
// `aspect_ratio` is what Nano Banana reads — its `size_input` is `aspect_ratio`,
// so the `size` below is ignored on that model — while `size` is what the
// size-input fallbacks read. Sending both is safe: an option a model does not
// support is ignored rather than rejected.
function imageSpec(layout) {
  return layout === "image-full"
    ? { aspect_ratio: "16:9", resolution: "1K" }
    : { aspect_ratio: "1:1", resolution: "0.5K" };
}

async function generateImage() {
  const s = currentSlide();
  if (!s) return;
  if (state.busy) return;
  const prompt = str(
    s.imagePrompt ||
      `${s.title || state.deck.title} — minimal editorial illustration, flat vector, muted palette, no text`,
  );
  const spec = imageSpec(s.layout);
  // The wait is unavoidable; being blind during it is not. Counting the seconds
  // out loud is the difference between "working" and "hung" on a call that can
  // legitimately take half a minute.
  const t0 = Date.now();
  setBusy(true, "正在生成配图…");
  const tick = setInterval(() => {
    setBusyText(`正在生成配图… 已等待 ${Math.round((Date.now() - t0) / 1000)} 秒`);
  }, 1000);
  try {
    if (!state.anna) throw new Error("未连接到 Anna 宿主，无法生成图片");
    // This is the app's only genuinely slow call, and it cannot be streamed
    // away: image generation is buffered end to end (`DEFAULT_TIMEOUTS_BY_NS`
    // gives it 180 s for a reason), so latency is provider round-trip plus
    // whatever the model does before it renders.
    //
    // Which model is *not* a lever here. The platform catalogue lists exactly
    // three `text-to-image` models, and `fal-ai/nano-banana-2` is already
    // `is_platform_default` — the account was on it before this hint existed.
    // The alternatives are heavier, not faster: gpt-image-2 bills 182 CU at
    // 1024²/high against Nano Banana 2's 69 at 1K. `thinking_level` is no lever
    // either; "minimal" is that model's default. Both are pinned below anyway,
    // so a future change to the account default cannot make this call
    // slower or more expensive behind our back.
    //
    // That leaves resolution and frame shape — `imageSpec` above — as the real
    // knobs, plus `latency_ms` in the status line so the number is visible
    // rather than felt.
    const out = await state.anna.image.generate({
      prompt,
      n: 1,
      size: "1024x1024",
      ...spec,
      thinking_level: "minimal",
      modelPreferences: { hints: [{ name: "fal-ai/nano-banana-2" }] },
    });
    const url = out?.images?.[0]?.url;
    if (!url) throw new Error("图片接口没有返回图片地址");
    s.imageUrl = url;
    if (s.layout !== "image-right" && s.layout !== "image-full") {
      s.layout = "image-right";
      $("layout-pick").value = s.layout;
    }
    renderAll();
    saveNow();
    const q = out.quota_used;
    const secs = out.latency_ms
      ? `${(out.latency_ms / 1000).toFixed(1)}s`
      : `${((Date.now() - t0) / 1000).toFixed(1)}s`;
    setStatus(
      `配图已生成（${out.model || "image"} · ${spec.resolution}） · ${secs}${
        q && q.images_quota ? ` · 今日 ${q.images_today}/${q.images_quota}` : ""
      }`,
    );
  } catch (e) {
    pushError("生成配图失败", e);
  } finally {
    clearInterval(tick);
    setBusy(false);
  }
}

// Illustrates a fresh draft locally, without touching the network. A first
// pass used to fire five concurrent `image.generate` calls, which cost ~0.4 CU
// and left the user watching a progress line for the better part of a minute
// before their deck finally appeared. Every content page now carries one of the
// built-in motifs instead — drawn in-process, so the draft is finished-looking
// the instant it lands, at no cost and with no presigned URL to expire later.
// Real artwork stays one click away, per page, through 「🎨 生成配图」.
//
// Only plain bullet pages are re-laid out: the cover, section dividers, quotes
// and two-column pages keep the typographic layouts they were designed with,
// which is what makes the deck read like a magazine rather than a photo set.
function illustrateLocally(deck) {
  for (const s of deck.slides) {
    if (s.imageUrl) continue;
    if (s.layout === "bullets") s.layout = "image-right";
  }
}

// ── PPTX rendering (PptxGenJS) ──────────────────────────────────────────────

function pptxCtor() {
  const P = window.PptxGenJS;
  return P && (P.default || P);
}

function bytesToDataUrl(bytes, mime) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(r.result);
    r.onerror = () => reject(r.error || new Error("read failed"));
    r.readAsDataURL(new Blob([bytes], { type: mime }));
  });
}

// Download the generated artwork once and hand it to PptxGenJS as base64, so
// `write()` never has to fetch anything itself (and a dead 30-min presigned
// URL degrades to "no image" instead of a failed export).
async function resolveImages(deck) {
  const map = new Map();
  const th = TEMPLATES[deck.theme] || TEMPLATES.midnight;
  for (const s of deck.slides) {
    if (s.imageUrl) {
      try {
        const res = await fetch(s.imageUrl);
        if (!res.ok) throw new Error(`HTTP ${res.status}`);
        const blob = await res.blob();
        const buf = await blob.arrayBuffer();
        const mime = blob.type || "image/png";
        const dataUrl = await bytesToDataUrl(buf, mime);
        map.set(s.id, { data: dataUrl, ext: mime.includes("jpeg") ? "jpeg" : "png" });
      } catch (e) {
        console.warn("image embed skipped", s.title, e?.message || e);
      }
      continue;
    }
    // No hosted photo: carry the same built-in illustration the canvas drew,
    // rasterised to a PNG. Without this the export showed an empty plate where
    // the preview had artwork — the file disagreed with the page it claims to be.
    // The condition mirrors `imageBox`: any page with an image frame.
    if (s.layout === "image-right" || s.layout === "image-full") {
      try {
        const data = await svgToPngDataUrl(motifSvg(s, th), 800, 600);
        map.set(s.id, { data, ext: "png" });
      } catch (e) {
        console.warn("motif raster skipped", s.title, e?.message || e);
      }
    }
  }
  return map;
}

function addHeading(pptx, slide, s, th, opts = {}) {
  const y = opts.y ?? 0.72;
  // The same three-tier masthead the canvas draws: a small-caps strip, the
  // display-line headline, then a hairline. The headline face is the template's
  // choice, not the UI font's.
  if (opts.eyebrow) {
    slide.addText(opts.eyebrow.left || " ", {
      x: 0.85, y: y - 0.36, w: 8, h: 0.28,
      fontSize: 9, color: th.text, fontFace: FONT, charSpacing: 2,
    });
    slide.addText(opts.eyebrow.right || " ", {
      x: 8.85, y: y - 0.36, w: 3.6, h: 0.28,
      fontSize: 9, color: th.text, fontFace: FONT, charSpacing: 2, align: "right",
    });
  }
  slide.addText(s.title || " ", {
    x: 0.85,
    y,
    w: 11.6,
    h: 0.95,
    fontSize: opts.fontSize ?? 30,
    bold: true,
    color: th.title,
    fontFace: th.serif ? DISPLAY_FONT : FONT,
    valign: "middle",
  });
  slide.addShape("rect", {
    x: 0.85,
    y: y + 1.02,
    w: 11.6,
    h: 0.013,
    fill: { color: th.rule },
    line: { color: th.rule, width: 0 },
  });
}

// The running footer: what this deck is on the left, where we are on the right,
// over the same hairline colour as the template's other rules.
function addFooter(slide, th, deck, i, n) {
  slide.addShape("rect", {
    x: 0.85, y: 6.86, w: 11.6, h: 0.013,
    fill: { color: th.rule }, line: { color: th.rule, width: 0 },
  });
  slide.addText(str(deck?.title || " ") || " ", {
    x: 0.85, y: 6.93, w: 8, h: 0.3,
    fontSize: 9, color: th.text, fontFace: FONT, charSpacing: 1,
  });
  slide.addText(pageLabel(i, n), {
    x: 9.35, y: 6.93, w: 3.1, h: 0.3,
    fontSize: 9, color: th.text, fontFace: FONT, charSpacing: 1, align: "right",
  });
}

function bulletRuns(list) {
  return list.map((text) => ({
    text,
    options: { bullet: { code: "2022" }, breakLine: true },
  }));
}

// The texture the canvas paints, rasterised once per deck. A failed raster is
// not worth failing an export over, so this degrades to the flat fill.
function slideBg(bgs, th, tinted) {
  const data = tinted ? bgs?.tint : bgs?.main;
  return data ? { data } : { color: tinted ? th.bg2 : th.bg };
}

function paintDeckSlide(pptx, s, th, images, deck, i, n, bgs) {
  const slide = pptx.addSlide();
  slide.background = slideBg(bgs, th, false);
  const img = images.get(s.id);
  const display = th.serif ? DISPLAY_FONT : FONT;
  const eyebrow = { left: str(deck?.title || ""), right: pageLabel(i, n) };

  if (s.layout === "title") {
    slide.addText((str(deck?.topic) || "presentation").toUpperCase(), {
      x: 0.95, y: 2.2, w: 11.4, h: 0.3,
      fontSize: 10, color: th.accent, fontFace: FONT, charSpacing: 3,
    });
    slide.addShape("rect", {
      x: 0.95,
      y: 2.6,
      w: 1.3,
      h: 0.07,
      fill: { color: th.accent },
      line: { color: th.accent, width: 0 },
    });
    slide.addText(s.title || " ", {
      x: 0.95,
      y: 2.8,
      w: 11.4,
      h: 1.5,
      fontSize: 46,
      bold: true,
      color: th.title,
      fontFace: display,
      valign: "top",
    });
    if (s.subtitle) {
      slide.addText(s.subtitle, {
        x: 0.95,
        y: 4.45,
        w: 11.4,
        h: 0.9,
        fontSize: 19,
        color: th.text,
        fontFace: FONT,
      });
    }
    addFooter(slide, th, deck, i, n);
  } else if (s.layout === "section") {
    slide.background = slideBg(bgs, th, true);
    slide.addText(pageLabel(i, n).slice(0, 2), {
      x: 1.0, y: 2.15, w: 11.3, h: 0.9,
      fontSize: 40, bold: true, color: th.accent, fontFace: DISPLAY_FONT, align: "center",
    });
    slide.addText(s.title || " ", {
      x: 1.0,
      y: 3.05,
      w: 11.3,
      h: 1.2,
      fontSize: 34,
      bold: true,
      color: th.title,
      fontFace: display,
      align: "center",
      valign: "middle",
    });
    if (s.subtitle) {
      slide.addText(s.subtitle, {
        x: 1.0,
        y: 4.3,
        w: 11.3,
        h: 0.8,
        fontSize: 17,
        color: th.text,
        fontFace: FONT,
        align: "center",
      });
    }
    addFooter(slide, th, deck, i, n);
  } else if (s.layout === "quote") {
    slide.addText("\u201C", {
      x: 0.8,
      y: 1.3,
      w: 1.4,
      h: 1.2,
      fontSize: 72,
      bold: true,
      color: th.accent,
      fontFace: DISPLAY_FONT,
    });
    slide.addText(s.quote || s.title || " ", {
      x: 1.5,
      y: 2.5,
      w: 10.4,
      h: 3.0,
      fontSize: 24,
      italic: true,
      color: th.title,
      fontFace: DISPLAY_FONT,
      align: "center",
      valign: "middle",
    });
    if (s.subtitle) {
      slide.addText(s.subtitle, {
        x: 1.5,
        y: 5.6,
        w: 10.4,
        h: 0.6,
        fontSize: 15,
        color: th.text,
        fontFace: FONT,
        align: "center",
      });
    }
    addFooter(slide, th, deck, i, n);
  } else if (s.layout === "image-full") {
    if (img) {
      slide.addImage({
        data: img.data,
        x: 0,
        y: 0,
        w: 13.333,
        h: 7.5,
        sizing: { type: "cover", w: 13.333, h: 7.5 },
      });
    }
    slide.addShape("rect", {
      x: 0,
      y: 0,
      w: 13.333,
      h: 7.5,
      fill: { color: "000000", transparency: img ? 42 : 0 },
      line: { color: "000000", width: 0 },
    });
    slide.addText(s.title || " ", {
      x: 0.95,
      y: 4.55,
      w: 11.4,
      h: 1.2,
      fontSize: 34,
      bold: true,
      color: "FFFFFF",
      fontFace: display,
      valign: "bottom",
    });
    if (s.subtitle) {
      slide.addText(s.subtitle, {
        x: 0.95,
        y: 5.8,
        w: 11.4,
        h: 0.8,
        fontSize: 17,
        color: "E8ECF4",
        fontFace: FONT,
      });
    }
  } else if (s.layout === "image-right") {
    addHeading(pptx, slide, s, th, { eyebrow });
    slide.addText(bulletRuns(s.bullets), {
      x: 0.9,
      y: 2.0,
      w: 6.0,
      h: 4.6,
      fontSize: 17,
      color: th.text,
      fontFace: FONT,
      lineSpacingMultiple: 1.25,
      paraSpaceAfter: 8,
      valign: "top",
    });
    if (img) {
      slide.addImage({
        data: img.data,
        x: 7.35,
        y: 1.0,
        w: 5.15,
        h: 5.6,
        sizing: { type: "cover", w: 5.15, h: 5.6 },
      });
    } else {
      slide.addShape("roundRect", {
        x: 7.35,
        y: 1.0,
        w: 5.15,
        h: 5.6,
        fill: { color: th.bg2 },
        line: { color: th.rule, width: 1 },
        rectRadius: 0.08,
      });
      slide.addText("配图位置\n（回到 App 点「生成配图」）", {
        x: 7.55,
        y: 3.3,
        w: 4.75,
        h: 1.0,
        fontSize: 13,
        color: th.text,
        fontFace: FONT,
        align: "center",
      });
    }
    addFooter(slide, th, deck, i, n);
  } else {
    // bullets / two-column
    addHeading(pptx, slide, s, th, { eyebrow });
    const half = Math.ceil(s.bullets.length / 2);
    if (s.layout === "two-column" && s.bullets.length > 1) {
      slide.addText(bulletRuns(s.bullets.slice(0, half)), {
        x: 0.9,
        y: 2.0,
        w: 5.5,
        h: 4.6,
        fontSize: 17,
        color: th.text,
        fontFace: FONT,
        lineSpacingMultiple: 1.25,
        paraSpaceAfter: 8,
        valign: "top",
      });
      slide.addText(bulletRuns(s.bullets.slice(half)), {
        x: 6.9,
        y: 2.0,
        w: 5.5,
        h: 4.6,
        fontSize: 17,
        color: th.text,
        fontFace: FONT,
        lineSpacingMultiple: 1.25,
        paraSpaceAfter: 8,
        valign: "top",
      });
    } else {
      slide.addText(bulletRuns(s.bullets), {
        x: 0.9,
        y: 2.0,
        w: 11.5,
        h: 4.6,
        fontSize: 18,
        color: th.text,
        fontFace: FONT,
        lineSpacingMultiple: 1.3,
        paraSpaceAfter: 10,
        valign: "top",
      });
    }
    addFooter(slide, th, deck, i, n);
  }

  if (s.notes) slide.addNotes(s.notes);
  return slide;
}

async function buildPptxBase64(deck) {
  const Ctor = pptxCtor();
  if (!Ctor) throw new Error("PptxGenJS 未加载");
  if (!deck || !deck.slides.length) throw new Error("还没有内容可以导出");

  const th = TEMPLATES[deck.theme] || TEMPLATES.midnight;
  // Both rasters are deck-wide, so they are paid for once here rather than per
  // slide — the slides then only differ in which ground they pick.
  const [images, bgs] = await Promise.all([resolveImages(deck), slideBackgrounds(th)]);
  const pptx = new Ctor();
  pptx.layout = "LAYOUT_WIDE"; // 13.333 × 7.5 in
  pptx.author = "AI PPT Studio";
  pptx.company = "AI PPT Studio";
  pptx.title = deck.title || "Untitled deck";
  pptx.subject = deck.topic || "";

  const n = deck.slides.length;
  deck.slides.forEach((s, i) => paintDeckSlide(pptx, s, th, images, deck, i, n, bgs));

  const b64 = await pptx.write({ outputType: "base64" });
  return String(b64).replace(/^data:[^,]*,/, "");
}

function b64ToBlob(b64, mime) {
  const bin = atob(b64);
  const len = bin.length;
  const bytes = new Uint8Array(len);
  for (let i = 0; i < len; i++) bytes[i] = bin.charCodeAt(i);
  return new Blob([bytes], { type: mime });
}

function safeName(deck) {
  const base = str(deck.title || deck.topic || "deck")
    .replace(/[\\/:*?"<>|\n\r\t]+/g, " ")
    .trim()
    .slice(0, 60);
  return `${base || "deck"}.pptx`;
}

async function exportPptx() {
  if (state.deck && !state.deck.slides.length) {
    setStatus("还没有内容可以导出。");
    return;
  }
  if (state.busy) return;
  setBusy(true, "正在渲染 .pptx…");
  try {
    const b64 = await buildPptxBase64(state.deck);
    const blob = b64ToBlob(b64, PPTX_MIME);
    const url = URL.createObjectURL(blob);
    const a = el("a", null, { href: url, download: safeName(state.deck) });
    document.body.appendChild(a);
    a.click();
    a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 20000);
    setStatus(`已导出 ${(blob.size / 1024).toFixed(0)} KB 的 .pptx（可编辑）。`);
  } catch (e) {
    pushError("导出失败", e);
  } finally {
    setBusy(false);
  }
}

async function sharePptx() {
  if (!state.deck || !state.deck.slides.length) {
    setStatus("还没有内容可以上传。");
    return;
  }
  if (!state.anna) {
    setStatus("不在 Anna 宿主里，无法上传；可以先用「导出 .pptx」保存到本地。");
    return;
  }
  if (state.busy) return;
  setBusy(true, "正在上传并获取链接…");
  try {
    const b64 = await buildPptxBase64(state.deck);
    const out = await state.anna.upload.inline({
      filename: safeName(state.deck),
      mime_type: PPTX_MIME,
      content_b64: b64,
      purpose: "user_artifact",
    });
    state.lastShare = out;
    const mins = Math.round((out.expires_in || 1800) / 60);
    pushChat(
      "assistant",
      `已上传（${(out.bytes_size / 1024).toFixed(0)} KB）。下载链接约 ${mins} 分钟后过期，链接已放进下方，方便复制分享。`,
    );
    renderChat();
    setStatus("上传完成，链接已生成。");
    const open = el("button", "chip", { type: "button", textContent: "打开链接" });
    open.addEventListener("click", () => window.open(out.download_url, "_blank", "noopener"));
    const copy = el("button", "chip", { type: "button", textContent: "复制链接" });
    copy.addEventListener("click", async () => {
      try {
        await navigator.clipboard.writeText(out.download_url);
        copy.textContent = "已复制";
      } catch {
        setStatus(out.download_url);
      }
    });
    const bar = el("div", "compose-row");
    bar.append(open, copy);
    $("chat").append(bar);
    $("chat").scrollTop = $("chat").scrollHeight;
  } catch (e) {
    pushError("上传失败", e);
  } finally {
    setBusy(false);
  }
}

// ── rendering ───────────────────────────────────────────────────────────────

function renderAll() {
  renderThumbs();
  renderStage();
  renderChat();
  renderStatus();
  syncStageTools();
  $("deck-title").value = state.deck?.title || "";
  const t = state.deck?.theme || "midnight";
  $("theme-pick").value = t;
  $("art-pick").value = state.deck?.art || "auto";
  $("bg-pick").value = state.deck?.bg || "auto";
  document
    .querySelectorAll(".swatch")
    .forEach((b) => b.setAttribute("aria-pressed", String(b.dataset.theme === t)));
}

function renderThumbs() {
  const box = $("thumbs");
  const deck = state.deck;
  box.replaceChildren();
  $("slide-count").textContent = deck?.slides.length ? `${deck.slides.length} 页` : "";
  if (!deck || !deck.slides.length) {
    const p = el("div", "muted", { textContent: "还没有幻灯片" });
    p.style.padding = "4px";
    box.append(p);
    return;
  }
  const th = theme();
  deck.slides.forEach((s, i) => {
    const b = el("button", "thumb", { type: "button" });
    // Same ground the canvas paints, so a thumbnail is a true miniature rather
    // than a flat chip that only happens to match the palette.
    paintGround(b, th, s.layout === "section" ? th.bg2 : th.bg);
    b.style.color = "#" + th.text;
    b.setAttribute("aria-current", String(i === state.selected));
    b.appendChild(el("div", "t-title", { textContent: s.title || "（无标题）", style: `color:#${th.title}` }));
    const n = Math.max(1, Math.min(3, s.bullets.length || 0));
    for (let k = 0; k < n; k++) {
      const line = el("div", "t-line");
      line.style.background = "#" + th.accent;
      line.style.width = `${68 - k * 14}%`;
      b.appendChild(line);
    }
    b.appendChild(el("span", "t-idx", { textContent: String(i + 1) }));
    b.addEventListener("click", () => {
      state.selected = i;
      renderAll();
    });
    box.append(b);
  });
}

function stadField(tag, cls, value, onInput, ph) {
  const f = el(tag, `fld ${cls}`);
  f.value = value || "";
  f.spellcheck = false;
  if (tag === "textarea") {
    f.rows = 2;
  } else {
    f.type = "text";
  }
  if (ph) f.placeholder = ph;
  f.addEventListener("input", () => {
    onInput(f.value);
    scheduleSave();
    renderThumbs();
  });
  return f;
}

function bulletRow(s, i, th) {
  const row = el("div", "brow");
  const dot = el("span", "dot");
  dot.style.background = "#" + th.accent;
  const input = stadField("input", "bullet", s.bullets[i], (v) => {
    s.bullets[i] = v;
  }, "要点");
  input.addEventListener("keydown", (e) => {
    if (e.key === "Enter") {
      e.preventDefault();
      s.bullets.splice(i + 1, 0, "");
      renderStage();
      focusBullet(i + 1);
      scheduleSave();
      renderThumbs();
    } else if (e.key === "Backspace" && input.value === "" && s.bullets.length > 1) {
      e.preventDefault();
      s.bullets.splice(i, 1);
      renderStage();
      focusBullet(Math.max(0, i - 1));
      scheduleSave();
      renderThumbs();
    }
  });
  row.append(dot, input);
  return row;
}

function focusBullet(i) {
  const inputs = $("stage").querySelectorAll(".brow input");
  const t = inputs[Math.min(i, inputs.length - 1)];
  if (t) {
    t.focus();
    t.setSelectionRange(t.value.length, t.value.length);
  }
}

function bulletsBlock(s, th, twoCol) {
  const list = el("div", twoCol ? "bullets two" : "bullets");
  if (!s.bullets.length) {
    const p = el("div", "muted", { textContent: "这一页还没有要点" });
    list.append(p);
  }
  s.bullets.forEach((_, i) => list.append(bulletRow(s, i, th)));
  const add = el("button", "chip", { type: "button", textContent: "＋ 要点" });
  add.addEventListener("click", () => {
    s.bullets.push("");
    renderStage();
    focusBullet(s.bullets.length - 1);
    scheduleSave();
    renderThumbs();
  });
  list.append(add);
  return list;
}

// ── built-in artwork ────────────────────────────────────────────────────────
//
// Every illustration is drawn in-process as inline SVG, so a first draft is
// composed the instant it lands, costs no quota, and can never break the way a
// 30-minute presigned URL does. They are grouped into five art directions —
// 科技 / 商务 / 简约 / 休闲 / 设计 — each carrying six compositions, so a deck
// keeps one visual voice while no two pages of it repeat.
//
// Each entry draws into a 400×300 box and receives exactly three colours from
// the active template: `a` the accent, `b` the tinted ground, `r` the hairline.
// Nothing else gets in, which is what keeps a deck coherent when the palette
// changes underneath it.

function hashStr(v) {
  const s = String(v ?? "");
  let h = 0;
  for (let i = 0; i < s.length; i++) h = (h * 31 + s.charCodeAt(i)) >>> 0;
  return h;
}

// Flat-top hexagon vertices, used by the lattice motif.
function hexPts(cx, cy, s) {
  const pts = [];
  for (let i = 0; i < 6; i++) {
    const ang = ((60 * i - 30) * Math.PI) / 180;
    pts.push(`${(cx + s * Math.cos(ang)).toFixed(1)},${(cy + s * Math.sin(ang)).toFixed(1)}`);
  }
  return pts.join(" ");
}

const MOTIFS = {
  tech: [
    // 1 — circuit traces: orthogonal routes with a pad at every turn.
    (a, b, r) => {
      const p = [];
      [70, 150, 230].forEach((y, k) => {
        const hero = k === 1;
        p.push(
          `<path d="M0 ${y} H${150 + k * 55} V${y + 55} H400" fill="none" stroke="${hero ? a : r}" stroke-width="${hero ? 2.4 : 1.4}" opacity="${hero ? 0.9 : 0.45}"/>`,
        );
        p.push(`<circle cx="${150 + k * 55}" cy="${y + 55}" r="5.5" fill="${hero ? a : r}" opacity="0.85"/>`);
      });
      return p;
    },
    // 2 — a hex lattice with one lit cell.
    (a, b, r) => {
      const p = [];
      const s = 30;
      for (let row = 0; row < 5; row++) {
        for (let col = 0; col < 7; col++) {
          const cx = col * s * 1.73 - (row % 2 ? s * 0.87 : 0) + 6;
          const cy = row * s * 1.5 + 12;
          const lit = row === 2 && col === 3;
          p.push(
            `<polygon points="${hexPts(cx, cy, s)}" fill="${lit ? a : "none"}" stroke="${lit ? a : r}" stroke-width="${lit ? 2 : 1}" opacity="${lit ? 0.95 : 0.38}"/>`,
          );
        }
      }
      return p;
    },
    // 3 — a radar sweep from the lower-left corner, with contacts.
    (a, b, r) => {
      const p = [];
      for (let i = 1; i <= 6; i++) {
        p.push(`<circle cx="30" cy="280" r="${i * 46}" fill="none" stroke="${r}" stroke-width="1" opacity="0.4"/>`);
      }
      p.push(`<path d="M30 280 L30 40 A240 240 0 0 1 236 154 Z" fill="${a}" opacity="0.14"/>`);
      p.push(`<line x1="30" y1="280" x2="245" y2="120" stroke="${a}" stroke-width="2" opacity="0.8"/>`);
      [[190, 222], [122, 152], [252, 92]].forEach(([x, y]) =>
        p.push(`<circle cx="${x}" cy="${y}" r="5.5" fill="${a}" opacity="0.9"/>`),
      );
      return p;
    },
    // 4 — a trend dashboard: columns, a plotted line, a baseline.
    (a, b, r) => {
      const p = [];
      p.push(`<line x1="30" y1="270" x2="382" y2="270" stroke="${r}" stroke-width="1.4" opacity="0.7"/>`);
      [54, 96, 138, 186, 224].forEach((h, i) => {
        p.push(
          `<rect x="${44 + i * 66}" y="${270 - h}" width="38" height="${h}" fill="${i === 3 ? a : r}" opacity="${i === 3 ? 0.9 : 0.32}"/>`,
        );
      });
      p.push(`<path d="M63 206 L129 158 L195 122 L261 66 L327 36" fill="none" stroke="${a}" stroke-width="2.6" opacity="0.95"/>`);
      return p;
    },
    // 5 — a chip package with pins on all four sides.
    (a, b, r) => {
      const p = [];
      p.push(`<rect x="120" y="90" width="160" height="120" rx="14" fill="none" stroke="${a}" stroke-width="2.4" opacity="0.9"/>`);
      p.push(`<rect x="152" y="122" width="96" height="56" rx="6" fill="${a}" opacity="0.22"/>`);
      for (let i = 0; i < 5; i++) {
        const y = 108 + i * 26;
        p.push(`<line x1="48" y1="${y}" x2="120" y2="${y}" stroke="${r}" stroke-width="2" opacity="0.55"/>`);
        p.push(`<line x1="280" y1="${y}" x2="352" y2="${y}" stroke="${r}" stroke-width="2" opacity="0.55"/>`);
      }
      for (let i = 0; i < 4; i++) {
        const x = 146 + i * 36;
        p.push(`<line x1="${x}" y1="48" x2="${x}" y2="90" stroke="${r}" stroke-width="2" opacity="0.55"/>`);
        p.push(`<line x1="${x}" y1="210" x2="${x}" y2="252" stroke="${r}" stroke-width="2" opacity="0.55"/>`);
      }
      return p;
    },
    // 6 — a core with two orbits and travelling nodes.
    (a, b, r) => {
      const p = [];
      p.push(`<circle cx="200" cy="150" r="34" fill="${a}" opacity="0.85"/>`);
      p.push(`<ellipse cx="200" cy="150" rx="152" ry="58" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.6"/>`);
      p.push(`<ellipse cx="200" cy="150" rx="88" ry="142" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.45" transform="rotate(24 200 150)"/>`);
      p.push(`<circle cx="352" cy="150" r="9" fill="${a}" opacity="0.9"/>`);
      p.push(`<circle cx="118" cy="52" r="7" fill="${a}" opacity="0.7"/>`);
      return p;
    },
  ],
  business: [
    // 1 — a donut with one emphasised segment.
    (a, b, r) => {
      const p = [];
      const cx = 200;
      const cy = 150;
      const R = 104;
      const w = 34;
      p.push(`<circle cx="${cx}" cy="${cy}" r="${R}" fill="none" stroke="${r}" stroke-width="${w}" opacity="0.32"/>`);
      const at = (deg) => {
        const t = ((deg - 90) * Math.PI) / 180;
        return [cx + R * Math.cos(t), cy + R * Math.sin(t)];
      };
      const [x1, y1] = at(0);
      const [x2, y2] = at(135);
      p.push(
        `<path d="M${x1} ${y1} A${R} ${R} 0 0 1 ${x2} ${y2}" fill="none" stroke="${a}" stroke-width="${w}" opacity="0.92"/>`,
      );
      p.push(`<circle cx="${cx}" cy="${cy}" r="${R - w / 2 - 8}" fill="none" stroke="${r}" stroke-width="1" opacity="0.3"/>`);
      return p;
    },
    // 2 — a stack of offset cards, the top one filled.
    (a, b, r) => {
      const p = [];
      const card = (x, y, fill, op) =>
        `<rect x="${x}" y="${y}" width="200" height="110" rx="12" fill="${fill}" opacity="${op}" stroke="${r}" stroke-width="1.2"/>`;
      p.push(card(60, 122, "none", 0.85));
      p.push(card(90, 96, b, 0.9));
      p.push(card(120, 70, a, 0.92));
      p.push(`<line x1="148" y1="108" x2="288" y2="108" stroke="${b}" stroke-width="5" opacity="0.7"/>`);
      p.push(`<line x1="148" y1="130" x2="240" y2="130" stroke="${b}" stroke-width="5" opacity="0.45"/>`);
      return p;
    },
    // 3 — a globe with graticule and two markers.
    (a, b, r) => {
      const p = [];
      p.push(`<circle cx="200" cy="150" r="106" fill="${a}" opacity="0.12"/>`);
      p.push(`<circle cx="200" cy="150" r="106" fill="none" stroke="${a}" stroke-width="2" opacity="0.85"/>`);
      [34, 68].forEach((ry) =>
        p.push(`<ellipse cx="200" cy="150" rx="106" ry="${ry}" fill="none" stroke="${r}" stroke-width="1.1" opacity="0.6"/>`),
      );
      [34, 72].forEach((rx) =>
        p.push(`<ellipse cx="200" cy="150" rx="${rx}" ry="106" fill="none" stroke="${r}" stroke-width="1.1" opacity="0.6"/>`),
      );
      p.push(`<line x1="94" y1="150" x2="306" y2="150" stroke="${r}" stroke-width="1.1" opacity="0.6"/>`);
      p.push(`<circle cx="152" cy="104" r="7" fill="${a}" opacity="0.9"/>`);
      p.push(`<circle cx="248" cy="190" r="5" fill="${a}" opacity="0.8"/>`);
      return p;
    },
    // 4 — a growth curve over a measured grid.
    (a, b, r) => {
      const p = [];
      for (let x = 40; x < 400; x += 45)
        p.push(`<line x1="${x}" y1="40" x2="${x}" y2="272" stroke="${r}" stroke-width="1" opacity="0.26"/>`);
      for (let y = 60; y < 280; y += 45)
        p.push(`<line x1="20" y1="${y}" x2="390" y2="${y}" stroke="${r}" stroke-width="1" opacity="0.26"/>`);
      p.push(`<path d="M60 240 L140 200 L210 218 L300 120 L352 78" fill="none" stroke="${a}" stroke-width="3" opacity="0.95"/>`);
      p.push(`<path d="M356 74 L322 80 L346 108 Z" fill="${a}" opacity="0.95"/>`);
      return p;
    },
    // 5 — three KPI tiles, the middle one carried in accent.
    (a, b, r) => {
      const p = [];
      const w = 98;
      for (let i = 0; i < 3; i++) {
        const x = 30 + i * (w + 16);
        const hero = i === 1;
        p.push(
          `<rect x="${x}" y="96" width="${w}" height="112" rx="10" fill="${hero ? a : b}" opacity="${hero ? 0.9 : 0.75}" stroke="${r}" stroke-width="1.1"/>`,
        );
        [[126, 1], [146, 0.62], [168, 0.42]].forEach(([yy, k]) =>
          p.push(
            `<rect x="${x + 14}" y="${yy}" width="${(w - 28) * k}" height="8" rx="4" fill="${hero ? b : r}" opacity="${hero ? 0.8 : 0.5}"/>`,
          ),
        );
      }
      return p;
    },
    // 6 — an organisation pyramid.
    (a, b, r) => {
      const p = [];
      p.push(`<rect x="168" y="40" width="64" height="34" rx="6" fill="${a}" opacity="0.92"/>`);
      for (let i = 0; i < 3; i++) {
        const x = 60 + i * 100;
        p.push(`<path d="M200 74 V104 H${x + 32} V140" fill="none" stroke="${r}" stroke-width="1.6" opacity="0.6"/>`);
        p.push(`<rect x="${x}" y="140" width="64" height="34" rx="6" fill="${r}" opacity="0.55"/>`);
      }
      for (let i = 0; i < 4; i++) {
        p.push(`<rect x="${34 + i * 88}" y="228" width="52" height="28" rx="6" fill="${r}" opacity="0.3"/>`);
      }
      return p;
    },
  ],
  minimal: [
    // 1 — one outlined disc, one solid one, one dot.
    (a, b, r) => [
      `<circle cx="288" cy="82" r="120" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.55"/>`,
      `<circle cx="150" cy="196" r="74" fill="${a}" opacity="0.85"/>`,
      `<circle cx="332" cy="228" r="9" fill="${a}" opacity="0.9"/>`,
    ],
    // 2 — four rules, one of them the accent.
    (a, b, r) => [
      `<line x1="60" y1="96" x2="340" y2="96" stroke="${r}" stroke-width="1.2" opacity="0.5"/>`,
      `<line x1="60" y1="140" x2="280" y2="140" stroke="${r}" stroke-width="1.2" opacity="0.5"/>`,
      `<line x1="60" y1="196" x2="340" y2="196" stroke="${a}" stroke-width="6" opacity="0.9"/>`,
      `<line x1="60" y1="240" x2="200" y2="240" stroke="${r}" stroke-width="1.2" opacity="0.5"/>`,
    ],
    // 3 — a nested square pair with an outlined corner block.
    (a, b, r) => [
      `<rect x="96" y="66" width="186" height="186" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.6"/>`,
      `<rect x="140" y="110" width="98" height="98" fill="${a}" opacity="0.88"/>`,
      `<rect x="250" y="220" width="46" height="46" fill="none" stroke="${a}" stroke-width="2" opacity="0.9"/>`,
    ],
    // 4 — two parallel diagonals, marked at their ends.
    (a, b, r) => [
      `<line x1="40" y1="270" x2="360" y2="40" stroke="${r}" stroke-width="1.4" opacity="0.55"/>`,
      `<line x1="40" y1="220" x2="300" y2="40" stroke="${a}" stroke-width="2.6" opacity="0.9"/>`,
      `<circle cx="40" cy="270" r="8" fill="${a}" opacity="0.9"/>`,
      `<circle cx="300" cy="40" r="6" fill="${a}" opacity="0.7"/>`,
    ],
    // 5 — a column chart reduced to its silhouette.
    (a, b, r) => {
      const p = [];
      [70, 120, 170, 214, 150, 96].forEach((h, i) => {
        p.push(
          `<rect x="${54 + i * 50}" y="${252 - h}" width="26" height="${h}" rx="13" fill="${i === 3 ? a : r}" opacity="${i === 3 ? 0.92 : 0.4}"/>`,
        );
      });
      p.push(`<line x1="36" y1="252" x2="366" y2="252" stroke="${r}" stroke-width="1.2" opacity="0.6"/>`);
      return p;
    },
    // 6 — two concentric quarter arcs and a solid block.
    (a, b, r) => [
      `<path d="M40 280 A240 240 0 0 1 280 40" fill="none" stroke="${a}" stroke-width="3" opacity="0.9"/>`,
      `<path d="M40 280 A170 170 0 0 1 210 110" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.55"/>`,
      `<rect x="286" y="52" width="60" height="60" fill="${a}" opacity="0.85"/>`,
      `<rect x="40" y="192" width="34" height="34" fill="none" stroke="${r}" stroke-width="1.6" opacity="0.7"/>`,
    ],
  ],
  casual: [
    // 1 — stacked organic blobs, one translucent.
    (a, b, r) => [
      `<path d="M60 180 C 40 100, 120 40, 200 62 C 290 88, 340 150, 300 216 C 258 286, 150 296, 96 250 C 70 228, 70 214, 60 180 Z" fill="${a}" opacity="0.2"/>`,
      `<path d="M228 132 C 268 108, 336 124, 336 178 C 336 232, 268 252, 232 224 C 200 200, 200 152, 228 132 Z" fill="${a}" opacity="0.6"/>`,
      `<circle cx="120" cy="230" r="28" fill="none" stroke="${r}" stroke-width="1.6" opacity="0.7"/>`,
    ],
    // 2 — layered waves.
    (a, b, r) => {
      const p = [];
      for (let i = 0; i < 5; i++) {
        const y = 100 + i * 40;
        const hero = i === 2;
        p.push(
          `<path d="M0 ${y} C 90 ${y - 34}, 210 ${y + 34}, 400 ${y - 14}" fill="none" stroke="${hero ? a : r}" stroke-width="${hero ? 3 : 1.5}" opacity="${hero ? 0.9 : 0.5}"/>`,
        );
      }
      return p;
    },
    // 3 — bubbles of assorted weight.
    (a, b, r) => {
      const p = [];
      [[86, 222, 52, 0.7], [168, 146, 34, 0.35], [240, 212, 44, 0.5], [302, 118, 26, 0.8], [138, 74, 20, 0.45], [332, 238, 16, 0.6]].forEach(
        ([x, y, rad, op]) => p.push(`<circle cx="${x}" cy="${y}" r="${rad}" fill="${a}" opacity="${op}"/>`),
      );
      p.push(`<circle cx="212" cy="86" r="42" fill="none" stroke="${r}" stroke-width="1.6" opacity="0.6"/>`);
      return p;
    },
    // 4 — rounded tiles on a checker, some lit.
    (a, b, r) => {
      const p = [];
      for (let row = 0; row < 3; row++) {
        for (let col = 0; col < 5; col++) {
          const on = (row + col) % 3 === 0;
          p.push(
            `<rect x="${42 + col * 66}" y="${50 + row * 70}" width="48" height="52" rx="14" fill="${on ? a : r}" opacity="${on ? 0.8 : 0.28}"/>`,
          );
        }
      }
      return p;
    },
    // 5 — a drawn squiggle under a light echo.
    (a, b, r) => [
      `<path d="M20 210 C 80 130, 130 268, 200 190 C 262 122, 300 236, 380 150" fill="none" stroke="${a}" stroke-width="4" opacity="0.9" stroke-linecap="round"/>`,
      `<circle cx="380" cy="150" r="10" fill="${a}" opacity="0.9"/>`,
      `<circle cx="20" cy="210" r="6" fill="${r}" opacity="0.7"/>`,
      `<path d="M20 96 C 90 40, 170 150, 250 84" fill="none" stroke="${r}" stroke-width="1.6" opacity="0.45"/>`,
    ],
    // 6 — three overlapping discs.
    (a, b, r) => [
      `<circle cx="146" cy="140" r="86" fill="${a}" opacity="0.28"/>`,
      `<circle cx="254" cy="140" r="86" fill="${a}" opacity="0.28"/>`,
      `<circle cx="200" cy="222" r="86" fill="${a}" opacity="0.22"/>`,
      `<circle cx="200" cy="150" r="150" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.45"/>`,
    ],
  ],
  design: [
    // 1 — a Bauhaus composition: disc, half-disc, block.
    (a, b, r) => [
      `<circle cx="132" cy="112" r="72" fill="${a}" opacity="0.9"/>`,
      `<path d="M188 60 A72 72 0 0 0 188 204 Z" fill="${a}" opacity="0.45"/>`,
      `<rect x="232" y="150" width="112" height="112" fill="${a}" opacity="0.7"/>`,
      `<line x1="40" y1="262" x2="360" y2="262" stroke="${r}" stroke-width="1.6" opacity="0.6"/>`,
    ],
    // 2 — three discs in layered transparency.
    (a, b, r) => [
      `<circle cx="160" cy="160" r="98" fill="${a}" opacity="0.5"/>`,
      `<circle cx="252" cy="118" r="78" fill="${a}" opacity="0.88"/>`,
      `<circle cx="228" cy="228" r="62" fill="${b}" opacity="0.85"/>`,
      `<circle cx="228" cy="228" r="62" fill="none" stroke="${r}" stroke-width="1.4" opacity="0.6"/>`,
    ],
    // 3 — a poster grid: six columns, one ruled band, one block.
    (a, b, r) => {
      const p = [];
      for (let i = 0; i < 6; i++)
        p.push(`<line x1="${64 + i * 52}" y1="40" x2="${64 + i * 52}" y2="272" stroke="${r}" stroke-width="1" opacity="0.22"/>`);
      p.push(`<rect x="64" y="120" width="156" height="60" fill="${a}" opacity="0.9"/>`);
      p.push(`<rect x="272" y="72" width="52" height="52" fill="${a}" opacity="0.5"/>`);
      p.push(`<line x1="64" y1="272" x2="324" y2="272" stroke="${a}" stroke-width="3" opacity="0.8"/>`);
      return p;
    },
    // 4 — a type specimen: three rounded bars and a full stop.
    (a, b, r) => [
      `<rect x="60" y="84" width="230" height="34" rx="17" fill="${a}" opacity="0.9"/>`,
      `<rect x="60" y="136" width="284" height="34" rx="17" fill="${r}" opacity="0.45"/>`,
      `<rect x="60" y="188" width="180" height="34" rx="17" fill="${r}" opacity="0.45"/>`,
      `<circle cx="322" cy="205" r="26" fill="${a}" opacity="0.85"/>`,
    ],
    // 5 — nested quarter arcs with a disc pinned in the corner.
    (a, b, r) => {
      const p = [];
      for (let i = 1; i <= 5; i++) {
        const rad = i * 46;
        p.push(
          `<path d="M20 280 A${rad} ${rad} 0 0 1 ${20 + rad} ${280 - rad}" fill="none" stroke="${i === 3 ? a : r}" stroke-width="${i === 3 ? 3 : 1.3}" opacity="${i === 3 ? 0.9 : 0.45}"/>`,
        );
      }
      p.push(`<circle cx="330" cy="80" r="34" fill="${a}" opacity="0.85"/>`);
      return p;
    },
    // 6 — diagonal hatching interrupted by a solid plate.
    (a, b, r) => {
      const p = [];
      for (let i = -300; i < 420; i += 24)
        p.push(`<line x1="${i}" y1="300" x2="${i + 300}" y2="0" stroke="${r}" stroke-width="1.1" opacity="0.3"/>`);
      p.push(`<rect x="196" y="96" width="132" height="132" fill="${a}" opacity="0.88"/>`);
      p.push(`<circle cx="120" cy="196" r="46" fill="none" stroke="${a}" stroke-width="2.4" opacity="0.85"/>`);
      return p;
    },
  ],
};

function artKind() {
  const k = state.deck?.art;
  return ART_STYLES.some(([v]) => v === k) && k !== "auto"
    ? k
    : TEMPLATE_ART[state.deck?.theme] || "design";
}

function motifSvg(s, th) {
  const pool = MOTIFS[artKind()] || MOTIFS.design;
  const h = hashStr(`${str(s.id)}|${str(s.title)}|${Number(s.artSeed) || 0}`);
  const body = pool[h % pool.length]("#" + th.accent, "#" + th.bg2, "#" + th.rule);
  return `<svg viewBox="0 0 400 300" preserveAspectRatio="xMidYMid slice" xmlns="http://www.w3.org/2000/svg" role="img" aria-label=""><rect width="400" height="300" fill="#${th.bg2}"/>${body.join("")}</svg>`;
}

// ── built-in backgrounds ────────────────────────────────────────────────────
//
// A flat fill reads as a default rather than a decision. Each template gets a
// texture instead — a grid, a dot field, paper grain, a slow gradient wash —
// drawn at low contrast so body copy stays legible on top of it. The canvas and
// the .pptx read the same SVG: the canvas through a CSS background-image, the
// export through a one-off canvas rasterisation, so the file someone downloads
// is the page they saw.
//
// Weight, not just opacity, is what makes these readable. The artwork is 1600
// wide and the canvas is ~940, so a mark is scaled to ~0.59×: a 1.2px hairline
// at 30 % alpha left the SVG as a 0.7px smudge, which is exactly why most of
// these were reported as doing nothing at all. Every stroke below is wide
// enough to land on screen as a real pixel after the downscale.

function bgKind() {
  const k = state.deck?.bg;
  return BG_STYLES.some(([v]) => v === k) && k !== "auto"
    ? k
    : TEMPLATE_BG[state.deck?.theme] || "dots";
}

function bgSvg(th, kind, ground) {
  const a = "#" + th.accent;
  const r = "#" + th.rule;
  const g = "#" + ground;
  const W = 1600;
  const H = 900;
  let defs = "";
  let art = "";

  if (kind === "grid") {
    defs = `<pattern id="p" width="80" height="80" patternUnits="userSpaceOnUse"><path d="M80 0 H0 V80" fill="none" stroke="${r}" stroke-width="3" opacity="0.62"/></pattern>`;
    art = `<rect width="${W}" height="${H}" fill="url(#p)"/>`;
  } else if (kind === "dots") {
    defs = `<pattern id="p" width="44" height="44" patternUnits="userSpaceOnUse"><circle cx="22" cy="22" r="3.4" fill="${r}" opacity="0.66"/></pattern>`;
    art = `<rect width="${W}" height="${H}" fill="url(#p)"/>`;
  } else if (kind === "hatch") {
    defs = `<pattern id="p" width="24" height="24" patternUnits="userSpaceOnUse" patternTransform="rotate(45)"><line x1="0" y1="0" x2="0" y2="24" stroke="${r}" stroke-width="3.4" opacity="0.55"/></pattern>`;
    art = `<rect width="${W}" height="${H}" fill="url(#p)"/>`;
  } else if (kind === "grain") {
    defs = `<pattern id="p" width="26" height="26" patternUnits="userSpaceOnUse"><circle cx="4" cy="6" r="2" fill="${r}" opacity="0.5"/><circle cx="17" cy="4" r="1.5" fill="${r}" opacity="0.36"/><circle cx="10" cy="17" r="2.2" fill="${r}" opacity="0.44"/><circle cx="22" cy="21" r="1.3" fill="${r}" opacity="0.3"/></pattern>`;
    art = `<rect width="${W}" height="${H}" fill="url(#p)"/>`;
  } else if (kind === "wash") {
    defs = `<radialGradient id="g1" cx="0.12" cy="0.05" r="0.95"><stop offset="0" stop-color="${a}" stop-opacity="0.34"/><stop offset="1" stop-color="${a}" stop-opacity="0"/></radialGradient><radialGradient id="g2" cx="0.92" cy="1" r="0.85"><stop offset="0" stop-color="${a}" stop-opacity="0.24"/><stop offset="1" stop-color="${a}" stop-opacity="0"/></radialGradient>`;
    art = `<rect width="${W}" height="${H}" fill="url(#g1)"/><rect width="${W}" height="${H}" fill="url(#g2)"/>`;
  } else if (kind === "arc") {
    for (let i = 1; i <= 12; i++) {
      art += `<circle cx="${W}" cy="0" r="${i * 135}" fill="none" stroke="${r}" stroke-width="2.6" opacity="0.5"/>`;
    }
  }

  return `<svg xmlns="http://www.w3.org/2000/svg" viewBox="0 0 ${W} ${H}" preserveAspectRatio="none"><defs>${defs}</defs><rect width="${W}" height="${H}" fill="${g}"/>${art}</svg>`;
}

const _bgUri = new Map();

function bgUri(th, kind, ground) {
  const key = `${kind}|${ground}|${th.accent}|${th.rule}`;
  let v = _bgUri.get(key);
  if (v === undefined) {
    v = `url("data:image/svg+xml;charset=utf-8,${encodeURIComponent(bgSvg(th, kind, ground))}")`;
    _bgUri.set(key, v);
  }
  return v;
}

// Paints the ground on any node — the canvas, a thumbnail, the empty state.
function paintGround(node, th, ground) {
  const kind = bgKind();
  node.style.background = "#" + ground;
  node.style.backgroundImage = kind === "none" ? "none" : bgUri(th, kind, ground);
  node.style.backgroundSize = "100% 100%";
  node.style.backgroundRepeat = "no-repeat";
}

// The same SVG, turned into a raster the .pptx can carry. A failed raster is not
// worth aborting an export over — the slide falls back to its flat fill.
// Chrome rasters an SVG image at its *intrinsic* size before `drawImage`
// scales it, so an SVG that only declares a viewBox would be rendered at the
// 300×150 default and then blown up — the texture would arrive five times too
// coarse. Pinning width/height to the target keeps the rasterisation at 1:1.
function svgToPngDataUrl(svg, w, h) {
  const sized = svg.replace(/<svg\b/, `<svg width="${w}" height="${h}"`);
  return new Promise((resolve, reject) => {
    const img = new Image();
    img.onload = () => {
      try {
        const c = document.createElement("canvas");
        c.width = w;
        c.height = h;
        c.getContext("2d").drawImage(img, 0, 0, w, h);
        resolve(c.toDataURL("image/png"));
      } catch (e) {
        reject(e);
      }
    };
    img.onerror = () => reject(new Error("图形栅格化失败"));
    img.src = `data:image/svg+xml;charset=utf-8,${encodeURIComponent(sized)}`;
  });
}

async function slideBackgrounds(th) {
  const kind = bgKind();
  if (kind === "none") return null;
  try {
    // A low-contrast texture does not need more than ~96 dpi on a 13.3in slide,
    // and the raster rides inside every slide of the .pptx — so the size is a
    // real cost, unlike the canvas copy which stays vector.
    const [main, tint] = await Promise.all([
      svgToPngDataUrl(bgSvg(th, kind, th.bg), 1280, 720),
      svgToPngDataUrl(bgSvg(th, kind, th.bg2), 1280, 720),
    ]);
    return { main, tint };
  } catch (e) {
    console.warn("background raster failed", e);
    return null;
  }
}

function imageBox(s) {
  const box = el("div", "imgbox");
  if (s.imageUrl) {
    const img = el("img");
    img.src = s.imageUrl;
    img.alt = "";
    // A dead presigned URL must not leave a broken-image glyph in the layout;
    // the motif below is a better fallback than nothing.
    img.addEventListener("error", () => {
      s.imageUrl = "";
      box.replaceChildren();
      box.classList.add("motif");
      box.innerHTML = motifSvg(s, theme());
    });
    box.append(img);
  } else {
    // The built-in illustration is the page's default plate, not a placeholder
    // waiting on input — every page that has an image frame gets artwork, so a
    // deck never renders as an empty grey rectangle.
    box.classList.add("motif");
    box.innerHTML = motifSvg(s, theme());
  }
  return box;
}

function eyebrowRow(left, right) {
  const row = el("div", "eyebrow");
  row.append(
    el("span", "eb-l", { textContent: left }),
    el("span", "eb-r", { textContent: right }),
  );
  return row;
}

function pageLabel(i, n) {
  return `${String(i + 1).padStart(2, "0")} / ${String(n).padStart(2, "0")}`;
}

function stageFoot() {
  const f = el("div", "foot");
  f.append(
    el("span", "fo-l", { textContent: str(state.deck?.title || "") }),
    el("span", "fo-r", { textContent: pageLabel(state.selected, state.deck?.slides.length || 1) }),
  );
  return f;
}

function renderStage() {
  const stage = $("stage");
  const s = currentSlide();
  const th = theme();
  stage.replaceChildren();
  stage.className = "stage";
  // Two decisions the layout below only names, never recomputes: whether
  // display type is set in a serif, and the hairline colour that has to read on
  // this template's ground. Both come from the same template record the .pptx
  // painter reads.
  stage.classList.toggle("serif-display", !!th.serif);
  stage.style.setProperty("--rule", "#" + th.rule);
  const n = state.deck?.slides.length || 1;

  if (!s) {
    paintGround(stage, th, th.bg);
    stage.style.color = "#" + th.text;
    const box = el("div", "stage-center");
    box.append(
      el("div", "s-sub", {
        textContent:
          "还没有幻灯片。输入主题点「✨ 生成初稿」，或点左侧「＋ 新增一页」自己搭。",
      }),
    );
    stage.append(box);
    return;
  }

  stage.classList.toggle("bg-image", s.layout === "image-full");
  // The tinted ground is reserved for section breaks, as in the export.
  paintGround(stage, th, s.layout === "section" ? th.bg2 : th.bg);
  stage.style.color = "#" + th.text;

  if (s.layout === "title") {
    const center = el("div", "stage-center");
    const kicker = el("div", "kicker", {
      textContent: str(state.deck?.topic) || "presentation",
    });
    kicker.style.color = "#" + th.accent;
    const line = el("div", "s-accent-line");
    line.style.background = "#" + th.accent;
    const t = stadField("input", "s-title", s.title, (v) => (s.title = v), "标题");
    t.style.color = "#" + th.title;
    const sub = stadField("input", "s-sub", s.subtitle, (v) => (s.subtitle = v), "副标题（可留空）");
    center.append(kicker, line, t, sub);
    stage.append(center, stageFoot());
  } else if (s.layout === "section") {
    const center = el("div", "stage-center");
    const num = el("div", "sec-num", { textContent: pageLabel(state.selected, n).slice(0, 2) });
    num.style.color = "#" + th.accent;
    num.style.textAlign = "center";
    const t = stadField("input", "s-title", s.title, (v) => (s.title = v), "章节标题");
    t.style.color = "#" + th.title;
    t.style.textAlign = "center";
    const sub = stadField("input", "s-sub", s.subtitle, (v) => (s.subtitle = v), "副标题（可留空）");
    sub.style.textAlign = "center";
    center.append(num, t, sub);
    stage.append(center, stageFoot());
  } else if (s.layout === "quote") {
    const center = el("div", "stage-center");
    const mark = el("div", "quote-mark", { textContent: "\u201C" });
    mark.style.color = "#" + th.accent;
    mark.style.textAlign = "center";
    const q = stadField("textarea", "s-title", s.quote || s.title, (v) => {
      s.quote = v;
      s.title = v.slice(0, 60);
    }, "写一句被引用的话…");
    q.style.color = "#" + th.title;
    q.style.textAlign = "center";
    const sub = stadField("input", "s-sub", s.subtitle, (v) => (s.subtitle = v), "出处 / 署名（可留空）");
    sub.style.textAlign = "center";
    center.append(mark, q, sub);
    stage.append(center, stageFoot());
  } else if (s.layout === "image-full") {
    const box = imageBox(s);
    const veil = el("div", "veil");
    const overlay = el("div", "overlay");
    const t = stadField("input", "s-title", s.title, (v) => (s.title = v), "标题");
    t.style.color = "#FFFFFF";
    const sub = stadField("input", "s-sub", s.subtitle, (v) => (s.subtitle = v), "副标题（可留空）");
    sub.style.color = "#E8ECF4";
    overlay.append(t, sub);
    stage.append(box, veil, overlay);
  } else {
    const head = el("div", "stage-head");
    head.append(eyebrowRow(str(state.deck?.title || ""), pageLabel(state.selected, n)));
    const t = stadField("input", "s-title", s.title, (v) => (s.title = v), "标题");
    t.style.color = "#" + th.title;
    head.append(t, el("div", "rule-line"));
    if (s.layout === "image-right") {
      const body = el("div", "stage-body");
      const left = el("div", "left");
      left.append(bulletsBlock(s, th, false));
      body.append(left, imageBox(s));
      stage.append(head, body);
    } else {
      stage.append(head, bulletsBlock(s, th, s.layout === "two-column"));
    }
    stage.append(stageFoot());
  }
}

function renderChat() {
  const box = $("chat");
  box.replaceChildren();
  for (const m of state.chat) {
    box.append(el("div", `msg ${m.role}`, { textContent: m.text }));
  }
  box.scrollTop = box.scrollHeight;
}

function pushChat(role, text) {
  state.chat.push({ role, text });
  if (state.chat.length > 60) state.chat.shift();
  renderChat();
}

function pushError(label, e) {
  const code = e?.code ? `[${e.code}] ` : "";
  const msg = e?.message || String(e);
  console.error(label, e);
  pushChat("error", `${label}：${code}${msg}`);
  setStatus(`${label} — ${code}${msg}`);
}

function renderStatus(model, ms, usage, ttftMs) {
  if (model) state.lastModel = model;
  if (ms != null) state.lastMs = ms;
  if (ttftMs != null) state.lastTtft = ttftMs;
  if (usage) state.lastUsage = usage;
  const parts = [];
  if (state.lastModel) parts.push(`模型 ${state.lastModel}`);
  if (state.lastMs != null) parts.push(`${(state.lastMs / 1000).toFixed(1)}s`);
  // Time-to-first-token separates "the model is queueing or thinking" from
  // "the answer is just long": a large ttft with few tokens is the former.
  if (state.lastTtft) parts.push(`首字 ${(state.lastTtft / 1000).toFixed(1)}s`);
  if (state.lastUsage?.totalTokens) parts.push(`本次 ${state.lastUsage.totalTokens} tok`);
  if (state.totals.calls)
    parts.push(`会话累计 ${state.totals.calls} 次 / ${state.totals.tokens} tok`);
  $("usage").textContent = parts.join(" · ");
  if (state.lastModel) $("llm-model").textContent = state.lastModel;
}

function setStatus(text) {
  const s = $("status");
  s.textContent = text;
}

function updateConnectionStatus() {
  if (state.connected) {
    setStatus("已连接 Anna · 就绪");
    $("llm-model").textContent = "Anna LLM";
  } else {
    setStatus("未连接宿主（独立预览）· 界面与导出可用，AI 需要从 Anna 打开");
    $("llm-model").textContent = "未连接";
  }
}

function setBusyText(text) {
  if (text) $("busy-text").textContent = text;
}

function setBusy(on, text) {
  state.busy = !!on;
  // The overlay is lifted as soon as the first streamed page is on screen, so
  // it is no longer a reliable "is the app still working?" signal. This is.
  $("app").dataset.busy = on ? "1" : "0";
  $("busy").hidden = !on;
  if (text) $("busy-text").textContent = text;
  $("btn-generate").disabled = on;
  $("btn-send").disabled = on;
  $("btn-export").disabled = on;
  $("btn-share").disabled = on;
}

function syncStageTools() {
  const has = !!currentSlide();
  for (const id of [
    "btn-slide-up",
    "btn-slide-down",
    "btn-slide-del",
    "btn-slide-img",
    "btn-shuffle-art",
    "notes",
    "layout-pick",
  ]) {
    $(id).disabled = !has;
  }
  if (has) {
    $("layout-pick").value = currentSlide().layout;
    $("notes").value = currentSlide().notes || "";
  } else {
    $("notes").value = "";
  }
}

// ── controls ────────────────────────────────────────────────────────────────

function buildThemeSwatches() {
  const box = $("themes");
  for (const [key, t] of Object.entries(TEMPLATES)) {
    const b = el("button", "swatch", { type: "button", title: `${t.label} — ${t.note}` });
    b.dataset.theme = key;
    // Two-tone: the ground the template paints, and the accent it draws with.
    // A single flat dot cannot tell 编辑·米白 from 单色·黑白, both of which are
    // white papers.
    b.style.background = `linear-gradient(135deg, #${t.bg} 0 58%, #${t.accent} 58% 100%)`;
    b.setAttribute("aria-pressed", "false");
    b.addEventListener("click", () => {
      if (!state.deck) return;
      state.deck.theme = key;
      renderAll();
      scheduleSave();
    });
    box.append(b);
  }
}

function buildThemeSelect() {
  const sel = $("theme-pick");
  for (const [key, t] of Object.entries(TEMPLATES)) {
    sel.append(el("option", null, { value: key, textContent: t.label }));
  }
}

function buildLayoutSelect() {
  const sel = $("layout-pick");
  for (const [v, label] of LAYOUTS) {
    sel.append(el("option", null, { value: v, textContent: label }));
  }
}

function buildArtSelect() {
  const sel = $("art-pick");
  for (const [v, label] of ART_STYLES) {
    sel.append(el("option", null, { value: v, textContent: label }));
  }
}

function buildBgSelect() {
  const sel = $("bg-pick");
  for (const [v, label] of BG_STYLES) {
    sel.append(el("option", null, { value: v, textContent: label }));
  }
}

function buildQuickChips() {
  const box = $("quick");
  for (const [label, text] of QUICK) {
    const c = el("button", "chip", { type: "button", textContent: label });
    c.addEventListener("click", () => {
      // `$` is getElementById: a "#" prefix yields null and the click dies
      // before `revise` is ever reached, so the chip looked like a dead label.
      $("chat-input").value = text;
      revise(text);
      $("chat-input").value = "";
    });
    box.append(c);
  }
}

function observeStage() {
  const stage = $("stage");
  const ro = new ResizeObserver((entries) => {
    for (const e of entries) {
      const w = e.contentRect.width;
      // The unit matters — see the `--s` note in style.css.
      if (w) stage.style.setProperty("--s", `${w / 100}px`);
    }
  });
  ro.observe($("stage").parentElement);
}

function wireInputs() {
  $("deck-title").addEventListener("input", () => {
    if (!state.deck) return;
    state.deck.title = $("deck-title").value;
    scheduleSave();
    if (state.anna) state.anna.window.set_title({ title: state.deck.title });
  });

  $("btn-generate").addEventListener("click", () => generateDeck($("topic").value));
  $("topic").addEventListener("keydown", (e) => {
    if (e.key === "Enter") generateDeck($("topic").value);
  });

  $("btn-send").addEventListener("click", () => {
    const v = $("chat-input").value;
    $("chat-input").value = "";
    revise(v);
  });
  $("chat-input").addEventListener("keydown", (e) => {
    if ((e.metaKey || e.ctrlKey) && e.key === "Enter") {
      const v = e.target.value;
      e.target.value = "";
      revise(v);
    }
  });

  $("btn-export").addEventListener("click", exportPptx);
  $("btn-share").addEventListener("click", sharePptx);
  $("btn-slide-img").addEventListener("click", generateImage);
  $("btn-add-slide").addEventListener("click", () => {
    if (!state.deck) state.deck = emptyDeck();
    state.deck.slides.push({
      id: uid(),
      layout: "bullets",
      title: "新的一页",
      subtitle: "",
      bullets: ["第一条要点", "第二条要点"],
      quote: "",
      notes: "",
      imagePrompt: "",
      imageUrl: "",
    });
    state.selected = state.deck.slides.length - 1;
    renderAll();
    scheduleSave();
  });
  $("btn-slide-del").addEventListener("click", () => {
    if (!state.deck || !state.deck.slides.length) return;
    state.deck.slides.splice(state.selected, 1);
    state.selected = Math.max(0, Math.min(state.selected, state.deck.slides.length - 1));
    renderAll();
    scheduleSave();
  });
  $("btn-slide-up").addEventListener("click", () => moveSlide(-1));
  $("btn-slide-down").addEventListener("click", () => moveSlide(1));

  $("layout-pick").addEventListener("change", () => {
    const s = currentSlide();
    if (!s) return;
    s.layout = $("layout-pick").value;
    renderAll();
    scheduleSave();
  });
  $("theme-pick").addEventListener("change", () => {
    if (!state.deck) return;
    state.deck.theme = $("theme-pick").value;
    renderAll();
    scheduleSave();
  });
  // Deck-wide, like the theme: the library is a house style, not a per-page
  // switch — mixing directions is exactly what makes a deck look assembled
  // from clip art.
  $("art-pick").addEventListener("change", () => {
    if (!state.deck) return;
    state.deck.art = $("art-pick").value;
    renderAll();
    scheduleSave();
  });
  $("bg-pick").addEventListener("change", () => {
    if (!state.deck) return;
    state.deck.bg = $("bg-pick").value;
    renderAll();
    scheduleSave();
  });
  // Wanted a different built-in illustration on this page, but keep everything
  // else? The seed is the whole state needed to walk the library.
  $("btn-shuffle-art").addEventListener("click", () => {
    const s = currentSlide();
    if (!s) return;
    s.artSeed = (Number(s.artSeed) || 0) + 1;
    renderAll();
    scheduleSave();
  });
  $("notes").addEventListener("input", () => {
    const s = currentSlide();
    if (!s) return;
    s.notes = $("notes").value;
    scheduleSave();
  });

  // Two-step confirm instead of window.confirm(); modals can be blocked inside
  // the app iframe, which would silently swallow the click.
  const newBtn = $("btn-new");
  let newArmed = 0;
  newBtn.addEventListener("click", () => {
    if (Date.now() - newArmed > 3000) {
      newArmed = Date.now();
      newBtn.textContent = "确认清空？";
      setTimeout(() => {
        if (Date.now() - newArmed >= 2900) newBtn.textContent = "新建";
      }, 3100);
      return;
    }
    newArmed = 0;
    newBtn.textContent = "新建";
    const keepLabel = theme().label;
    const prev = state.deck;
    state.deck = emptyDeck();
    state.deck.theme = TEMPLATES[prev?.theme] ? prev.theme : "midnight";
    state.deck.art = ART_STYLES.some(([k]) => k === prev?.art) ? prev.art : "auto";
    state.deck.bg = BG_STYLES.some(([k]) => k === prev?.bg) ? prev.bg : "auto";
    state.selected = 0;
    state.lastShare = null;
    $("topic").value = "";
    pushChat("note", `草稿已清空，主题保持「${keepLabel}」。`);
    renderAll();
    saveNow();
  });

  $("btn-sample").addEventListener("click", () => {
    state.deck = sampleDeck();
    state.selected = 0;
    $("topic").value = state.deck.topic;
    pushChat("note", "载入了离线示例。所有编辑、导出功能都可用（AI 相关功能需要从 Anna 打开）。");
    renderAll();
    scheduleSave();
  });
}

function moveSlide(delta) {
  if (!state.deck) return;
  const i = state.selected;
  const j = i + delta;
  if (j < 0 || j >= state.deck.slides.length) return;
  const [s] = state.deck.slides.splice(i, 1);
  state.deck.slides.splice(j, 0, s);
  state.selected = j;
  renderAll();
  scheduleSave();
}

// ── offline sample (no AI, no host needed) ──────────────────────────────────

function sampleDeck() {
  const deck = {
    title: "AI 原生产品的 10 分钟分享",
    topic: "给团队讲「AI 原生产品」的 10 分钟分享",
    theme: "midnight",
    slides: [
      {
        id: uid(),
        layout: "title",
        title: "AI 原生产品",
        subtitle: "10 分钟，讲清楚它和「加了 AI 的旧产品」有什么不同",
        bullets: [],
        quote: "",
        notes: "开场用一句话给出结论：AI 原生不是加功能，而是把模型当成新的主循环。",
        imagePrompt: "",
        imageUrl: "",
      },
      {
        id: uid(),
        layout: "bullets",
        title: "三个判断标准",
        subtitle: "",
        bullets: [
          "能力来自模型，而不是写死的规则",
          "交互面向意图，而不是菜单和表单",
          "价值随模型升级自动增长",
        ],
        quote: "",
        notes: "逐条解释：模型是能力来源；用户说意图；模型变强产品直接变强。",
        imagePrompt: "minimal editorial illustration, three connected nodes, flat vector, muted palette, no text",
        imageUrl: "",
      },
      {
        id: uid(),
        layout: "two-column",
        title: "旧产品的困境 vs 新产品的机会",
        subtitle: "",
        bullets: [
          "旧：每个需求都要写代码",
          "旧：边界由产品经理定义",
          "旧：升级要排期",
          "新：一句提示词就是新功能",
          "新：边界由模型能力定义",
          "新：底层换模型即可升级",
        ],
        quote: "",
        notes: "左右对照讲，落在「迭代速度」这一个差异上。",
        imagePrompt: "",
        imageUrl: "",
      },
      {
        id: uid(),
        layout: "quote",
        title: "",
        subtitle: "— 我们的产品原则",
        bullets: [],
        quote: "把模型放进主循环，而不是挂在旁边。",
        notes: "停顿两秒，让这句话落地。",
        imagePrompt: "",
        imageUrl: "",
      },
      {
        id: uid(),
        layout: "bullets",
        title: "下一步",
        subtitle: "",
        bullets: [
          "本周：选一个流程做 AI 原生改造",
          "下周：上线可用的最小闭环",
          "月底：用真实数据复盘",
        ],
        quote: "",
        notes: "给出明确的责任和时间点，收尾。",
        imagePrompt: "",
        imageUrl: "",
      },
    ],
  };
  // The demo deck shows off the same first-pass look a generated deck gets.
  illustrateLocally(deck);
  return deck;
}

// ── go ──────────────────────────────────────────────────────────────────────

init().catch((e) => {
  console.error(e);
  setStatus(`初始化失败：${e?.message || e}`);
});
