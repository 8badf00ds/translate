/* ExcelTranslator Web - offline browser translation POC */
(() => {
  "use strict";

  const DEFAULT_GLOSSARY = {
    "产品名称": "Product Name", "产品描述": "Product Description", "客户名称": "Customer Name",
    "供应商名称": "Supplier Name", "合同金额": "Contract Amount", "订单金额": "Order Amount",
    "合同编号": "Contract No.", "订单编号": "Order No.", "负责人": "Owner", "备注": "Remarks",
    "状态": "Status", "已完成": "Completed", "进行中": "In Progress", "未开始": "Not Started",
    "待定": "TBD", "不适用": "N/A", "截止日期": "Due Date", "交付日期": "Delivery Date",
    "创建日期": "Created Date", "更新时间": "Updated At", "数量": "Quantity", "单价": "Unit Price",
    "总价": "Total Amount", "合计": "Total", "税率": "Tax Rate", "销售额": "Sales Amount",
    "同比增长": "YoY Growth", "环比增长": "MoM Growth", "联系电话": "Contact Number",
    "电话号码": "Phone Number", "邮箱地址": "Email Address", "有限公司": "Co., Ltd.",
    "华东大区": "East China Region", "发票抬头": "Invoice Title", "序号": "No.",
  };

  const LITERAL_RULES = [
    { name: "date", re: /\d{4}[-/年]\d{1,2}[-/月]\d{1,2}日?/g,
      replace: (m) => { const p = m[0].match(/\d+/g); return p && p.length >= 3 ? `${p[0].padStart(4,"0")}-${p[1].padStart(2,"0")}-${p[2].padStart(2,"0")}` : m[0]; } },
    { name: "cny", re: /(\d[\d,]*(?:\.\d+)?)\s*(?:元|人民币|RMB|￥|¥)/g, replace: (m) => `CNY ${m[1]}` },
    { name: "phone", re: /(?<!\d)(?:\+?86[-\s]?)?(?:1[3-9]\d-\d{4}-\d{4}|1[3-9]\d{9})(?!\d)|(?<!\d)0\d{2,3}-\d{7,8}(?!\d)/g, replace: (m) => m[0] },
    { name: "email", re: /[A-Za-z0-9._%+-]+@[A-Za-z0-9.-]+\.[A-Za-z]{2,}/g, replace: (m) => m[0] },
    { name: "url", re: /https?:\/\/[^\s，。；、）)]+/g, replace: (m) => m[0] },
    { name: "version", re: /\bv?\d+\.\d+(?:\.\d+)+\b/g, replace: (m) => m[0] },
    { name: "idcode", re: /\b[A-Za-z]{2,}[-_]?\d{4,}\b/g, replace: (m) => m[0] },
    { name: "time", re: /\b\d{1,2}:\d{2}(?::\d{2})?\b/g, replace: (m) => m[0] },
    { name: "percent", re: /\b\d+(?:\.\d+)?\s*%\b/g, replace: (m) => m[0] },
    { name: "longnum", re: /\b\d{6,}\b/g, replace: (m) => m[0] },
  ];

  const CHINESE_RE = /[\u4e00-\u9fff]/;
  const LINE_BREAK_RE = /(\r\n|\n|\r)/g;
  let translator = null;
  let translatorPromise = null;
  let glossary = { ...DEFAULT_GLOSSARY };
  let glossaryRegex = buildGlossaryRegex(glossary);

  const $ = (id) => document.getElementById(id);
  const logEl = $("log");
  const statusEl = $("status");
  const progressEl = $("progress");
  const initBtn = $("init");

  function log(message) {
    logEl.classList.remove("hidden");
    const time = new Date().toLocaleTimeString("zh-CN", { hour12: false });
    logEl.textContent += `[${time}] ${message}\n`;
    logEl.scrollTop = logEl.scrollHeight;
  }
  function status(message) { statusEl.textContent = message; log(message); }
  function progress(done, total) {
    const pct = total ? Math.round((done / total) * 100) : 0;
    progressEl.style.width = `${pct}%`;
    statusEl.textContent = `进度 ${done}/${total} (${pct}%)`;
  }
  function escapeRe(s) { return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"); }
  function buildGlossaryRegex(g) {
    const keys = Object.keys(g).sort((a, b) => b.length - a.length);
    return keys.length ? new RegExp(keys.map(escapeRe).join("|"), "g") : null;
  }
  function normalizeSpacing(text) {
    return text.replace(/\s+/g, " ").trim()
      .replace(/\s+([,.;:!?%)\]])/g, "$1")
      .replace(/([(\[])\s+/g, "$1");
  }
  function normalizeForModel(text) {
    // The original Marian model was trained with SentencePiece nmt_nfkc normalization.
    try { return text.normalize("NFKC"); } catch (_) { return text; }
  }
  const CJK_PUNCT_TRANS = {
    "（": "(", "）": ")", "【": "[", "】": "]", "，": ",", "。": ".",
    "；": ";", "：": ":", "！": "!", "？": "?", "、": ",",
    "“": "\"", "”": "\"", "‘": "'", "’": "'",
  };
  function translateCjkPunctuation(text) {
    return text.replace(/[（）【】，。；：！？、“”‘’]/g, (ch) => CJK_PUNCT_TRANS[ch] || ch);
  }
  function segmentLine(text) {
    const matches = findMatches(text);
    if (!matches.length) return [{ kind: "text", value: text }];
    const parts = [];
    let last = 0;
    for (const match of matches) {
      if (match.start > last) parts.push({ kind: "text", value: text.slice(last, match.start) });
      parts.push({ kind: match.priority === 0 ? "term" : "fixed", value: match.fixed });
      last = match.end;
    }
    if (last < text.length) parts.push({ kind: "text", value: text.slice(last) });
    return parts;
  }
  function needsSpace(previous, following) {
    if (!previous || !following) return false;
    if (",.;:!?%)]}\"'".includes(following)) return false;
    if ("([{\"'".includes(previous)) return false;
    return true;
  }
  function joinFallbackPieces(pieces) {
    let result = "";
    for (const piece of pieces) {
      const trimmed = piece.trim();
      if (!trimmed) continue;
      if (result && needsSpace(result[result.length - 1], trimmed[0])) result += " ";
      result += trimmed;
    }
    return normalizeSpacing(result);
  }
  function findMatches(text) {
    const raw = [];
    if (glossaryRegex) {
      glossaryRegex.lastIndex = 0;
      let m;
      while ((m = glossaryRegex.exec(text)) !== null) {
        raw.push({ start: m.index, end: m.index + m[0].length, fixed: glossary[m[0]], priority: 0 });
        if (!m[0]) glossaryRegex.lastIndex += 1;
      }
    }
    LITERAL_RULES.forEach((rule, index) => {
      rule.re.lastIndex = 0;
      let m;
      while ((m = rule.re.exec(text)) !== null) {
        raw.push({ start: m.index, end: m.index + m[0].length, fixed: rule.replace(m), priority: index + 1 });
        if (!m[0]) rule.re.lastIndex += 1;
      }
    });
    raw.sort((a, b) => a.start - b.start || (b.end - b.start) - (a.end - a.start) || a.priority - b.priority);
    const accepted = [];
    let lastEnd = 0;
    for (const item of raw) {
      if (item.start < lastEnd) continue;
      accepted.push(item);
      lastEnd = item.end;
    }
    return accepted;
  }
  function protect(text) {
    const matches = findMatches(text);
    if (!matches.length) return { text, mapping: {} };
    let prefix = "XQZ";
    const pad = (i) => `${prefix}${i}QX`;
    while (matches.some((_, i) => text.includes(pad(i)))) prefix += "X";
    let result = "";
    const mapping = {};
    let last = 0;
    matches.forEach((match, index) => {
      result += text.slice(last, match.start);
      const token = pad(index);
      mapping[token] = match.fixed;
      result += token;
      last = match.end;
    });
    result += text.slice(last);
    return { text: result, mapping };
  }
  function restore(translated, mapping) {
    let result = translated;
    const tokens = Object.keys(mapping);
    if (!tokens.length) return { ok: true, text: result };
    for (const token of tokens) {
      const pattern = new RegExp(token.split("").map(escapeRe).join("[\\s\\-_]*"), "gi");
      const matches = [...result.matchAll(pattern)];
      if (matches.length !== 1) return { ok: false, text: translated };
      const match = matches[0];
      result = result.slice(0, match.index) + ` ${mapping[token]} ` + result.slice(match.index + match[0].length);
    }
    return { ok: true, text: normalizeSpacing(result) };
  }
  function splitLineSegments(text) {
    LINE_BREAK_RE.lastIndex = 0;
    // Keep the original split index so blank lines / leading newlines do not flip
    // the text/line-break parity.
    return text.split(LINE_BREAK_RE)
      .map((part, index) => ({ isBreak: index % 2 === 1, part }))
      .filter((segment) => segment.part !== "");
  }
  function extractCores(text) {
    const cores = [];
    for (const segment of splitLineSegments(text)) {
      if (segment.isBreak) continue;
      const core = segment.part.replace(/^\s+|\s+$/g, "");
      if (core && CHINESE_RE.test(core)) cores.push(core);
    }
    return cores;
  }
  function rebuildCell(text, translations) {
    let result = "";
    for (const segment of splitLineSegments(text)) {
      if (segment.isBreak) { result += segment.part; continue; }
      const leading = (segment.part.match(/^\s*/) || [""])[0];
      const trailing = (segment.part.match(/\s*$/) || [""])[0];
      const core = segment.part.slice(leading.length, segment.part.length - trailing.length);
      if (core && CHINESE_RE.test(core) && translations.has(core)) {
        result += leading + translations.get(core) + trailing;
      } else {
        result += segment.part;
      }
    }
    return result;
  }
  async function loadUserGlossary() {
    try {
      const response = await fetch("./glossary.json", { cache: "no-store" });
      if (!response.ok) return;
      const user = await response.json();
      for (const [key, value] of Object.entries(user)) {
        if (typeof key === "string" && typeof value === "string" && key.trim()) glossary[key.trim()] = value.trim();
      }
      glossaryRegex = buildGlossaryRegex(glossary);
      log(`已加载用户术语表 ${Object.keys(user).length} 条`);
    } catch (error) {
      log("未找到用户术语表，使用内置术语表");
    }
  }
  async function loadTranslator() {
    if (!window.transformers) {
      window.transformers = await import("./vendor/transformers.web.min.js");
    }
    if (!window.transformers) throw new Error("transformers.js 未加载");
    const env = window.transformers.env;
    env.allowLocalModels = true;
    env.allowRemoteModels = false;
    env.localModelPath = "./models/";
    if (env.backends && env.backends.onnx && env.backends.onnx.wasm) {
      env.backends.onnx.wasm.wasmPaths = new URL("./vendor/", window.location.href).href;
      const cores = (typeof navigator !== "undefined" && navigator.hardwareConcurrency) || 1;
      const isolated = typeof self !== "undefined" && self.crossOriginIsolated;
      env.backends.onnx.wasm.numThreads = isolated ? Math.max(1, Math.min(4, cores)) : 1;
      log(`WASM 推理线程: ${env.backends.onnx.wasm.numThreads}${isolated ? "" : "（未启用跨源隔离，回退单线程）"}`);
    }
    status("正在加载离线翻译模型，请稍候...");
    const lastProgress = new Map();
    translator = await window.transformers.pipeline("translation", "opus-mt-zh-en", {
      dtype: "q8",
      device: "wasm",
      progress_callback: (p) => {
        if (p.status === "progress" && p.progress) {
          const file = p.file || "";
          const pct = Math.round(p.progress);
          const previous = lastProgress.get(file);
          if (previous === undefined || pct === 100 || pct - previous >= 10) {
            lastProgress.set(file, pct);
            log(`模型加载 ${file} ${pct}%`);
          }
        }
      },
    });
    log("翻译模型加载完成");
    return translator;
  }
  function initTranslator() {
    if (translator) return Promise.resolve(translator);
    if (!translatorPromise) {
      translatorPromise = loadTranslator().catch((error) => {
        translatorPromise = null;
        throw error;
      });
    }
    return translatorPromise;
  }
  const MAX_SOURCE_TOKENS = 480;
  const PRIMARY_BREAK_RE = /[^。！？!?；;]+[。！？!?；;]*|[。！？!?；;]+/g;
  const SECONDARY_BREAK_RE = /[^，,、：:]+[，,、：:]*|[，,、：:]+/g;
  function countTokens(engine, text) {
    const tokenizer = engine && engine.tokenizer;
    if (!tokenizer || typeof tokenizer.encode !== "function") return null;
    try {
      const ids = tokenizer.encode(normalizeForModel(text));
      return ids && typeof ids.length === "number" ? ids.length : null;
    } catch (_) {
      return null;
    }
  }
  function fitsSourceLimit(engine, text, maxTokens) {
    const count = countTokens(engine, text);
    if (count === null) return text.length <= 800;
    return count <= maxTokens;
  }
  function isAsciiWordChar(ch) {
    return !!ch && /[A-Za-z0-9_]/.test(ch);
  }
  function hardSplitByTokens(engine, text, maxTokens) {
    const pieces = [];
    const length = text.length;
    let start = 0;
    while (start < length) {
      let low = start + 1;
      let high = length;
      let best = start + 1;
      while (low <= high) {
        const middle = Math.floor((low + high) / 2);
        if (fitsSourceLimit(engine, text.slice(start, middle), maxTokens)) {
          best = middle;
          low = middle + 1;
        } else {
          high = middle - 1;
        }
      }
      if (best < length && isAsciiWordChar(text[best - 1]) && isAsciiWordChar(text[best])) {
        let back = best;
        while (back > start && isAsciiWordChar(text[back - 1])) back -= 1;
        if (back > start) best = back;
      }
      pieces.push(text.slice(start, best));
      start = best;
    }
    return pieces;
  }
  function splitLongText(engine, text, maxTokens = MAX_SOURCE_TOKENS) {
    if (!text || fitsSourceLimit(engine, text, maxTokens)) return [text];
    const pieces = [];
    const sentences = text.match(PRIMARY_BREAK_RE) || [];
    for (const sentence of sentences) {
      if (!sentence) continue;
      if (fitsSourceLimit(engine, sentence, maxTokens)) {
        pieces.push(sentence);
        continue;
      }
      const clauses = sentence.match(SECONDARY_BREAK_RE) || [];
      for (const clause of clauses) {
        if (!clause) continue;
        if (fitsSourceLimit(engine, clause, maxTokens)) pieces.push(clause);
        else pieces.push(...hardSplitByTokens(engine, clause, maxTokens));
      }
    }
    if (!pieces.length) pieces.push(...hardSplitByTokens(engine, text, maxTokens));
    const chunks = [];
    let current = "";
    for (const piece of pieces) {
      const candidate = current + piece;
      if (current && !fitsSourceLimit(engine, candidate, maxTokens)) {
        chunks.push(current);
        current = piece;
      } else {
        current = candidate;
      }
    }
    if (current) chunks.push(current);
    return chunks.length ? chunks : [text];
  }
  async function translateChunk(engine, text) {
    const output = await engine(normalizeForModel(text), {
      max_new_tokens: 512,
    });
    const item = Array.isArray(output) ? output[0] : output;
    return item && item.translation_text ? item.translation_text : "";
  }
  async function translateText(engine, text) {
    const chunks = splitLongText(engine, text);
    if (chunks.length <= 1) return translateChunk(engine, text);
    log(`长文本拆分为 ${chunks.length} 段翻译（${text.length} 字符）`);
    const parts = [];
    for (const chunk of chunks) {
      const translated = await translateChunk(engine, chunk);
      if (translated && translated.trim()) parts.push(translated.trim());
    }
    return parts.join(" ").trim();
  }
  async function translateLines(lines) {
    let engine = null;
    const getEngine = async () => {
      if (!engine) engine = await initTranslator();
      return engine;
    };
    const unique = [];
    const seen = new Set();
    const direct = new Map();
    const mappingByLine = [];
    for (const line of lines) {
      const protectedLine = protect(line);
      mappingByLine.push(protectedLine.mapping);
      // Fully covered by glossary terms / literal rules: no Chinese left after protection,
      // so restoring the placeholders directly is exact and avoids a model call.
      if (!CHINESE_RE.test(protectedLine.text)) {
        if (!direct.has(protectedLine.text)) direct.set(protectedLine.text, protectedLine.text);
        continue;
      }
      if (!seen.has(protectedLine.text)) {
        seen.add(protectedLine.text);
        unique.push(protectedLine.text);
      }
    }
    if (direct.size) log(`已直接还原 ${direct.size} 条纯术语/字面量文本`);
    const translated = [];
    if (unique.length) {
      const activeEngine = await getEngine();
      // This ONNX Marian export mis-generates when a padded batch has mixed lengths;
      // translate one line at a time for correctness (WASM CPU is the bottleneck anyway).
      for (let index = 0; index < unique.length; index++) {
        translated.push(await translateText(activeEngine, unique[index]));
        progress(index + 1, unique.length);
      }
    }
    const map = new Map(direct);
    unique.forEach((protectedLine, index) => map.set(protectedLine, translated[index] || ""));

    // First pass: restore placeholders. If the model drops or mangles a placeholder,
    // fall back to translating the Chinese fragments around fixed English parts and
    // stitching them back together (same strategy as the desktop version).
    const restored = new Array(lines.length);
    const fallbackPlans = new Map();
    const fallbackUnique = [];
    const fallbackSeen = new Set();
    for (let i = 0; i < lines.length; i++) {
      const protectedLine = protect(lines[i]).text;
      const raw = map.get(protectedLine) || "";
      const result = restore(raw, mappingByLine[i]);
      if (result.ok && result.text.trim()) {
        restored[i] = direct.has(protectedLine)
          ? normalizeSpacing(translateCjkPunctuation(result.text))
          : result.text;
        continue;
      }
      log(`占位符还原失败，改用分段翻译: ${lines[i].slice(0, 80)}`);
      const plan = [];
      for (const segment of segmentLine(lines[i])) {
        if (segment.kind === "term" || segment.kind === "fixed") {
          plan.push({ kind: "fixed", value: segment.value });
        } else if (CHINESE_RE.test(segment.value)) {
          const core = segment.value.trim();
          if (core) {
            plan.push({ kind: "translate", value: core });
            if (!fallbackSeen.has(core)) {
              fallbackSeen.add(core);
              fallbackUnique.push(core);
            }
          }
        } else {
          const fixed = translateCjkPunctuation(segment.value).trim();
          if (fixed) plan.push({ kind: "fixed", value: fixed });
        }
      }
      fallbackPlans.set(i, plan);
    }
    if (fallbackUnique.length) {
      status(`分段翻译 ${fallbackUnique.length} 条片段...`);
      const activeEngine = await getEngine();
      const fallbackMap = new Map();
      for (let index = 0; index < fallbackUnique.length; index++) {
        fallbackMap.set(fallbackUnique[index], await translateText(activeEngine, fallbackUnique[index]));
      }
      for (const [i, plan] of fallbackPlans) {
        const pieces = plan.map((item) =>
          item.kind === "translate" ? (fallbackMap.get(item.value) || item.value) : item.value
        );
        const stitched = joinFallbackPieces(pieces);
        restored[i] = stitched || lines[i];
      }
    }
    for (let i = 0; i < lines.length; i++) {
      if (restored[i] === undefined) restored[i] = lines[i];
    }
    return restored;
  }
  let workerRequestId = 0;
  function requestWorker(worker, message, transfer) {
    return new Promise((resolve, reject) => {
      const id = ++workerRequestId;
      const cleanup = () => {
        clearTimeout(timeout);
        worker.removeEventListener("message", onMessage);
        worker.removeEventListener("error", onError);
      };
      const onMessage = (event) => {
        const data = event.data;
        if (!data || data.id !== id) return;
        cleanup();
        if (data.type === "error") reject(new Error(data.message || "工作簿处理失败"));
        else resolve(data);
      };
      const onError = (event) => {
        cleanup();
        reject(new Error(event.message || "工作线程出错"));
      };
      const timeout = setTimeout(() => {
        cleanup();
        reject(new Error("工作簿处理超时，请拆分文件或改用桌面版"));
      }, 180000);
      worker.addEventListener("message", onMessage);
      worker.addEventListener("error", onError);
      worker.postMessage({ ...message, id }, transfer || []);
    });
  }
  async function translateWorkbook(arrayBuffer, fileName) {
    progressEl.style.width = "0%";
    status("正在后台读取工作簿...");
    const startedAt = Date.now();
    const worker = new Worker("./worker.js");
    const elapsedTimer = setInterval(() => {
      statusEl.textContent = `正在后台读取工作簿... 已用 ${Math.round((Date.now() - startedAt) / 1000)}s`;
    }, 1000);
    try {
      const loaded = await requestWorker(worker, { type: "load", buffer: arrayBuffer }, [arrayBuffer]);
      clearInterval(elapsedTimer);
      const targets = [];
      const uniqueCores = [];
      const seen = new Set();
      for (const cell of loaded.cells) {
        const cores = extractCores(cell.text);
        if (!cores.length) continue;
        targets.push({ ...cell, cores });
        for (const core of cores) {
          if (!seen.has(core)) {
            seen.add(core);
            uniqueCores.push(core);
          }
        }
      }
      if (!uniqueCores.length) status("未发现需要翻译的中文单元格");
      else status(`发现 ${targets.length} 个候选单元格，${uniqueCores.length} 条唯一文本`);
      const translated = uniqueCores.length ? await translateLines(uniqueCores) : [];
      const map = new Map(uniqueCores.map((core, index) => [core, translated[index]]));
      const updates = [];
      for (const cell of targets) {
        const translations = new Map(cell.cores.map((core) => [core, map.get(core) || core]));
        const updated = rebuildCell(cell.text, translations);
        if (updated !== cell.text) {
          updates.push({ sheet: cell.sheet, row: cell.row, col: cell.col, kind: cell.kind, text: updated });
        }
      }
      status(`正在后台生成 ${fileName.replace(/\.xlsx$/i, "")}_EN.xlsx...`);
      const written = await requestWorker(worker, { type: "finish", updates });
      return written.buffer;
    } finally {
      clearInterval(elapsedTimer);
      worker.terminate();
    }
  }
  function downloadWorkbook(buffer, fileName) {
    const base = fileName.replace(/\.xlsx$/i, "");
    const blob = new Blob([buffer], { type: "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet" });
    const url = URL.createObjectURL(blob);
    const link = document.createElement("a");
    link.href = url;
    link.download = `${base}_EN.xlsx`;
    document.body.appendChild(link);
    link.click();
    link.remove();
    URL.revokeObjectURL(url);
    status(`完成：已生成 ${link.download}`);
  }
  let busy = false;
  async function handleFiles(files) {
    if (busy) { status("正在处理文件，请稍候..."); return; }
    const xlsx = [...files].filter((file) => /\.xlsx$/i.test(file.name));
    if (!xlsx.length) { status("请选择 .xlsx 文件"); return; }
    busy = true;
    initBtn.disabled = true;
    try {
      for (const file of xlsx) {
        status(`处理文件: ${file.name}`);
        const buffer = await translateWorkbook(await file.arrayBuffer(), file.name);
        downloadWorkbook(buffer, file.name);
      }
    } catch (error) {
      log(`错误: ${error && error.stack ? error.stack : error}`);
      status(`处理失败: ${error && error.message ? error.message : error}`);
    } finally {
      busy = false;
      initBtn.disabled = false;
    }
  }

  const drop = $("drop");
  const fileInput = $("file");
  drop.addEventListener("dragover", (event) => { event.preventDefault(); drop.classList.add("hover"); });
  drop.addEventListener("dragleave", () => drop.classList.remove("hover"));
  drop.addEventListener("drop", (event) => {
    event.preventDefault();
    drop.classList.remove("hover");
    if (event.dataTransfer && event.dataTransfer.files && event.dataTransfer.files.length) {
      handleFiles(event.dataTransfer.files);
    }
  });
  fileInput.addEventListener("change", () => {
    if (fileInput.files && fileInput.files.length) handleFiles(fileInput.files);
    fileInput.value = "";
  });
  initBtn.addEventListener("click", async () => {
    initBtn.disabled = true;
    try {
      await loadUserGlossary();
      await initTranslator();
      status("模型已就绪，可以拖入 xlsx 文件");
    } catch (error) {
      log(`初始化失败: ${error && error.stack ? error.stack : error}`);
      status(`初始化失败: ${error && error.message ? error.message : error}`);
    } finally {
      initBtn.disabled = false;
    }
  });
  initBtn.disabled = false;
  loadUserGlossary().catch(() => {});
})();
