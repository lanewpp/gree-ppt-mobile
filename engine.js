/**
 * 格力精工蓝 PPT 手机端纯前端引擎（安卓 Chrome 优先，零云主机，100% 本地运行）
 * 能力：
 *   1. 本地 JSZip 无损提取旧 .pptx 原文（硬限 10 页）
 *   2. 直连 OpenAI 兼容多模态大模型 API 生成 gree_v2 / gree 单文件 HTML
 *   3. 离屏 1280x720 iframe + html-to-image 2K 无字底板 + 通用 DOM 坐标测量 + PptxGenJS 本地合成可编辑 .pptx
 */

export const MAX_SLIDES = 10;
export const SINGLE_SLIDE_CHAR_WARN = 320;

function decodeXmlEntities(str) {
  return str
    .replace(/&lt;/g, "<")
    .replace(/&gt;/g, ">")
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'")
    .replace(/&amp;/g, "&")
    .replace(/&#(\d+);/g, (_, n) => String.fromCharCode(parseInt(n, 10)))
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCharCode(parseInt(h, 16)));
}

function extractParagraphsFromXml(xmlFragment) {
  const paragraphs = [];
  const pMatches = xmlFragment.match(/<a:p\b[\s\S]*?<\/a:p>/g) || [];
  for (const pXml of pMatches) {
    const tMatches = pXml.match(/<a:t\b[^>]*>([\s\S]*?)<\/a:t>/g) || [];
    const line = tMatches
      .map((t) => decodeXmlEntities(t.replace(/<a:t\b[^>]*>|<\/a:t>/g, "")))
      .join("")
      .trim();
    if (line) paragraphs.push(line);
  }
  return paragraphs;
}

function extractTablesFromSlideXml(slideXml) {
  const tables = [];
  const tblMatches = slideXml.match(/<a:tbl\b[\s\S]*?<\/a:tbl>/g) || [];
  for (const tblXml of tblMatches) {
    const rows = [];
    const trMatches = tblXml.match(/<a:tr\b[\s\S]*?<\/a:tr>/g) || [];
    for (const trXml of trMatches) {
      const cells = [];
      const tcMatches = trXml.match(/<a:tc\b[\s\S]*?<\/a:tc>/g) || [];
      for (const tcXml of tcMatches) {
        cells.push(extractParagraphsFromXml(tcXml).join(" ").replace(/\|/g, "\\|"));
      }
      if (cells.length) rows.push(cells);
    }
    if (rows.length) {
      const colCount = Math.max(...rows.map((r) => r.length));
      const norm = rows.map((r) => {
        while (r.length < colCount) r.push("");
        return r;
      });
      tables.push(
        [
          `| ${norm[0].join(" | ")} |`,
          `| ${norm[0].map(() => "---").join(" | ")} |`,
          ...norm.slice(1).map((r) => `| ${r.join(" | ")} |`),
        ].join("\n")
      );
    }
  }
  return tables;
}

/**
 * 1. 手机浏览器本地解析 .pptx 原文为 Markdown
 */
export async function extractPptxInBrowser(file, limit = MAX_SLIDES) {
  if (!window.JSZip) throw new Error("JSZip 未加载");
  const arrayBuffer = await file.arrayBuffer();
  const zip = await window.JSZip.loadAsync(arrayBuffer);

  const slideFiles = Object.keys(zip.files)
    .filter((name) => /^ppt\/slides\/slide\d+\.xml$/i.test(name))
    .sort((a, b) => {
      const na = parseInt(a.match(/slide(\d+)\.xml/i)[1], 10);
      const nb = parseInt(b.match(/slide(\d+)\.xml/i)[1], 10);
      return na - nb;
    });

  if (!slideFiles.length) {
    throw new Error("未在 PPTX 文件中找到有效幻灯片内容");
  }

  const totalSlides = slideFiles.length;
  const takeFiles = slideFiles.slice(0, limit);
  const sections = [];

  for (let i = 0; i < takeFiles.length; i++) {
    const xml = await zip.files[takeFiles[i]].async("string");
    const tables = extractTablesFromSlideXml(xml);
    const xmlNoTbl = xml.replace(/<a:tbl\b[\s\S]*?<\/a:tbl>/g, "");
    const paragraphs = extractParagraphsFromXml(xmlNoTbl);

    const slideNum = takeFiles[i].match(/slide(\d+)\.xml/i)[1];
    const notesKey = `ppt/notesSlides/notesSlide${slideNum}.xml`;
    let notesText = "";
    if (zip.files[notesKey]) {
      const notesXml = await zip.files[notesKey].async("string");
      notesText = extractParagraphsFromXml(notesXml)
        .filter((line) => line !== slideNum)
        .join(" ");
    }

    const lines = [`<!-- 第 ${i + 1} 页 -->`];
    if (paragraphs.length > 0) {
      lines.push(`## ${paragraphs[0]}`);
      for (const p of paragraphs.slice(1)) lines.push(`- ${p}`);
    } else {
      lines.push(`## 第 ${i + 1} 页`);
    }
    for (const tbl of tables) lines.push("", tbl);
    if (notesText) lines.push("", `<!-- notes: ${notesText} -->`);
    sections.push(lines.join("\n"));
  }

  return {
    totalSlides,
    processedSlides: takeFiles.length,
    exceededLimit: totalSlides > limit,
    markdown: sections.join("\n\n---\n\n"),
    slideMarkdowns: sections,
  };
}

/**
 * 将图片 File 压缩为合适分辨率的 JPEG DataURL（降低手机上传流量并加速多模态识别）
 */
export function compressImageToDataUrl(file, maxEdge = 1440, quality = 0.82) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onerror = () => reject(new Error("读取图片失败"));
    reader.onload = () => {
      const img = new Image();
      img.onerror = () => reject(new Error("解析图片失败"));
      img.onload = () => {
        let { width, height } = img;
        if (width > maxEdge || height > maxEdge) {
          const ratio = Math.min(maxEdge / width, maxEdge / height);
          width = Math.round(width * ratio);
          height = Math.round(height * ratio);
        }
        const canvas = document.createElement("canvas");
        canvas.width = width;
        canvas.height = height;
        const ctx = canvas.getContext("2d");
        ctx.fillStyle = "#ffffff";
        ctx.fillRect(0, 0, width, height);
        ctx.drawImage(img, 0, 0, width, height);
        resolve(canvas.toDataURL("image/jpeg", quality));
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  });
}

/**
 * 从 AI 返回文本中提取 <section class="slide"> 列表与可选的自定义 <style>
 */
export function extractFragmentFromAiOutput(raw) {
  const fenced = raw.match(/```(?:html)?\s*([\s\S]*?)```/i);
  const cleaned = (fenced ? fenced[1] : raw).trim();

  if (/<section\b/i.test(cleaned) && !/<\/section>/i.test(cleaned)) {
    throw new Error("模型返回的 HTML 不完整（缺少 </section> 闭合标签，疑似被截断），请重试");
  }

  const sections = [];
  const secRe = /<section\b[^>]*>[\s\S]*?<\/section>/gi;
  let m;
  while ((m = secRe.exec(cleaned)) !== null) {
    sections.push(m[0].trim());
  }

  if (!sections.length) {
    throw new Error("模型返回内容未包含有效的 <section class=\"slide\"> 幻灯片结构，请重试或更换模型");
  }

  const extraStyles = [];
  const styleRe = /<style\b[^>]*>([\s\S]*?)<\/style>/gi;
  let sm;
  while ((sm = styleRe.exec(cleaned)) !== null) {
    const css = (sm[1] || "").trim();
    // 若模型仍重复输出了内置底盘（含 .deck-canvas 与 * { box-sizing），跳过重复基础样式
    if (css && !(css.includes(".deck-canvas") && css.includes("box-sizing: border-box"))) {
      extraStyles.push(css);
    }
  }

  return { sections, extraStyles };
}

/**
 * 将单页 AI 自定义 CSS 隔离到当前页选择器下，并剥离对 .slide 显隐/定位/尺寸的危险覆写，
 * 防止多页合并时后一页的 <style> 污染前面页面或导致非当前页叠在底板上。
 */
function scopeSlideCss(css, scopeSelector) {
  if (!css || !css.trim()) return "";
  const cleaned = css.replace(/\/\*[\s\S]*?\*\//g, "");
  return cleaned.replace(/([^{}@]+)\{([^{}]*)\}/g, (match, rawSelectors, rawBody) => {
    const selList = rawSelectors
      .split(",")
      .map((s) => s.trim())
      .filter(Boolean);
    if (!selList.length) return "";
    let body = rawBody;
    const targetsSlideRoot = selList.some((s) => /^(?:section)?\.slide(?:\.is-active)?$/i.test(s));
    if (targetsSlideRoot) {
      body = body.replace(
        /(?:^|;)\s*(?:display|position|inset|top|left|right|bottom|width|height|visibility|opacity|z-index)\s*:[^;]+/gi,
        ""
      );
    }
    if (!body.trim()) return "";
    const scopedSelectors = selList.map((s) => {
      if (s.includes(scopeSelector)) return s;
      if (/^(?:html|body|\.deck-stage|\.deck-canvas)\b/i.test(s)) return scopeSelector;
      if (/^(?:section)?\.slide(?:\.is-active)?\b/i.test(s)) {
        return s.replace(/^(?:section)?\.slide(?:\.is-active)?/i, scopeSelector);
      }
      return `${scopeSelector} ${s}`;
    });
    return `${scopedSelectors.join(", ")} { ${body.trim()} }`;
  });
}

/**
 * 将引擎底盘 CSS + 多页 <section> 拼装为完整自包含单文件 HTML PPT
 */
export function assembleGreeDeckHtml({
  starterCss,
  extraStyles = [],
  sections = [],
  title = "格力精工蓝 PPT",
}) {
  const total = sections.length;
  const pad2 = (n) => String(n).padStart(2, "0");

  const normalizedSections = sections.map((sec, idx) => {
    const pageNum = idx + 1;
    let out = sec.replace(/<section\b([^>]*)>/i, (_, attrs) => {
      let a = attrs || "";
      // 规范 class：确保包含 slide，且只有第 1 页带 is-active
      if (/class\s*=\s*["']([^"']*)["']/i.test(a)) {
        a = a.replace(/class\s*=\s*["']([^"']*)["']/i, (__, cls) => {
          const tokens = cls
            .split(/\s+/)
            .filter(Boolean)
            .filter((t) => t !== "is-active");
          if (!tokens.includes("slide")) tokens.unshift("slide");
          if (pageNum === 1) tokens.push("is-active");
          return `class="${tokens.join(" ")}"`;
        });
      } else {
        a += ` class="slide${pageNum === 1 ? " is-active" : ""}"`;
      }
      // 规范 data-slide
      if (/data-slide\s*=\s*["'][^"']*["']/i.test(a)) {
        a = a.replace(/data-slide\s*=\s*["'][^"']*["']/i, `data-slide="${pageNum}"`);
      } else {
        a += ` data-slide="${pageNum}"`;
      }
      return `<section${a}>`;
    });

    // 同步修正 gree 经典风 / 工艺工程风页脚页码（例如 01 / 01 -> 01 / 03）
    out = out.replace(
      /(<(?:div|span)\s+class=["'][^"']*(?:g1-footer-page|pe-footer-page)[^"']*["'][^>]*>)[\s\S]*?(<\/(?:div|span)>)/i,
      `$1${pad2(pageNum)} / ${pad2(total)}$2`
    );
    return out;
  });

  const mergedExtraCss = [...new Set(extraStyles.filter(Boolean))].join("\n");
  const slideGuardCss = `/* Deck visibility guard (non-overridable) */
.deck-canvas > .slide:not(.is-active) { display: none !important; visibility: hidden !important; opacity: 0 !important; pointer-events: none !important; }
.deck-canvas > .slide.is-active { display: flex !important; position: absolute !important; inset: 0 !important; width: 1280px !important; height: 720px !important; }`;

  return `<!DOCTYPE html>
<html lang="zh-CN">
<head>
<meta charset="UTF-8" />
<meta name="viewport" content="width=device-width, initial-scale=1.0" />
<title>${title}</title>
<style>
${starterCss}
${mergedExtraCss ? `\n/* Custom overrides */\n${mergedExtraCss}` : ""}
${slideGuardCss}
</style>
</head>
<body>
<div class="deck-stage">
  <div class="deck-canvas">
${normalizedSections.join("\n")}
  </div>
</div>
<script>
(function(){
  var slides = Array.prototype.slice.call(document.querySelectorAll('.slide'));
  var cur = 0;
  function show(i){
    if(!slides.length) return;
    cur = Math.max(0, Math.min(slides.length - 1, i));
    slides.forEach(function(s, idx){ s.classList.toggle('is-active', idx === cur); });
  }
  document.addEventListener('keydown', function(e){
    if(e.key === 'ArrowRight' || e.key === 'PageDown' || e.key === ' ') show(cur + 1);
    if(e.key === 'ArrowLeft' || e.key === 'PageUp') show(cur - 1);
  });
})();
</script>
</body>
</html>`;
}

/**
 * 2. 调用 OpenAI 兼容 API（含 Claude 原生回退）生成格力精工蓝单文件 HTML
 */
export async function callAiGenerateHtml({
  apiBase,
  apiKey,
  model,
  theme = "gree",
  inputType,
  text = "",
  pptxSlides = [],
  imageDataUrls = [],
  splitMode = "single", // "single" | "split"
  onProgress = () => {},
}) {
  const cleanBase = apiBase.replace(/\/+$/, "");
  const endpoint = cleanBase.endsWith("/chat/completions")
    ? cleanBase
    : `${cleanBase}/chat/completions`;
  const modelName = (model || "").trim();
  const isClaudeModel = /claude/i.test(modelName);
  const isDeepSeekFlash = /deepseek[-_]?flash/i.test(modelName);
  const isDeepSeekThinking =
    isDeepSeekFlash || (/deepseek/i.test(modelName) && /reasoner|r1/i.test(modelName));
  const isLegacyDeepSeekChat =
    /deepseek/i.test(modelName) && !isDeepSeekThinking && !/v4/i.test(modelName);
  const resolveMaxTokens = (mode = "single") => {
    if (isLegacyDeepSeekChat) return 8192;
    if (isDeepSeekThinking) return mode === "split" ? 65536 : 32768;
    return 16384;
  };

  const greeV2StarterCss = `/* gree_v2 精工蓝标准骨架（必须完整保留并复用这些组件类，禁止退化成传统深蓝大顶栏） */
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body { width: 100%; height: 100%; background: #e8eef5; font-family: "PingFang SC", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif; color: #0f1f38; overflow: hidden; }
.deck-stage { width: 100vw; height: 100vh; display: flex; align-items: center; justify-content: center; }
.deck-canvas { position: relative; width: 1280px; height: 720px; background: #ffffff; overflow: hidden; box-shadow: 0 20px 60px rgba(0,43,92,0.14); }
.slide { position: absolute; inset: 0; width: 1280px; height: 720px; padding: 32px 42px 26px; display: none; flex-direction: column; gap: 14px; background: #ffffff; background-image: radial-gradient(rgba(0,86,179,0.065) 1px, transparent 1px); background-size: 24px 24px; }
.slide.is-active { display: flex; }
.slide::before { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 4px; background: linear-gradient(90deg, #002b5c 0%, #0056b3 58%, #3898ff 100%); }
.gv2-header { display: flex; align-items: center; justify-content: space-between; gap: 16px; padding-bottom: 10px; border-bottom: 1px solid #e2eaf4; flex-shrink: 0; }
.gv2-title-wrap { display: flex; align-items: center; gap: 12px; min-width: 0; }
.gv2-title-bar { width: 5px; height: 32px; border-radius: 3px; background: linear-gradient(180deg, #0056b3, #3898ff); flex-shrink: 0; }
.gv2-title-stack { display: flex; flex-direction: column; gap: 2px; min-width: 0; }
.gv2-title { font-size: 26px; font-weight: 800; color: #002b5c; letter-spacing: -0.01em; line-height: 1.2; }
.gv2-subtitle { font-size: 13px; font-weight: 500; color: #4b617d; line-height: 1.3; }
.gv2-tag { font-size: 12px; font-weight: 700; color: #0056b3; background: #edf4fc; border: 1px solid #c9ddf5; padding: 5px 14px; border-radius: 999px; white-space: nowrap; flex-shrink: 0; }
.gv2-banner { background: linear-gradient(90deg, #f3f8ff 0%, #f8fbff 100%); border: 1px solid #d5e4f5; border-left: 4px solid #0056b3; border-radius: 10px; padding: 10px 16px; font-size: 14px; line-height: 1.54; color: #1d3557; flex-shrink: 0; }
.gv2-hl { color: #0056b3; font-weight: 800; }
.gv2-hl-neg { color: #c42b40; font-weight: 800; }
.gv2-main { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 12px; }
.gv2-stack { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 11px; }
.gv2-sec-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-shrink: 0; }
.gv2-sec-heading { position: relative; padding-left: 12px; font-size: 15px; font-weight: 800; color: #002b5c; line-height: 1.25; }
.gv2-sec-heading::before { content: ""; position: absolute; left: 0; top: 50%; transform: translateY(-50%); width: 4px; height: 15px; border-radius: 2px; background: linear-gradient(180deg, #0056b3, #3898ff); }
.gv2-key-tag { display: inline-flex; align-items: center; justify-content: center; color: #0056b3; background: #eaf3fd; border: 1px solid #c4dcf7; font-weight: 700; padding: 3px 11px; border-radius: 999px; font-size: 12px; white-space: nowrap; flex-shrink: 0; text-align: center; }
.gv2-grid-2 { flex: 1; min-height: 0; display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
.gv2-grid-3 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); gap: 15px; }
.gv2-grid-4 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; }
.gv2-grid-3.is-auto, .gv2-grid-2.is-auto { flex: 0 0 auto; min-height: auto; }
.gv2-grid-3.is-grow, .gv2-grid-2.is-grow { flex: 1 1 auto; min-height: 0; }
.gv2-track { display: grid; grid-template-columns: 1fr 22px 1fr 22px 1fr 22px 1fr; align-items: center; gap: 6px; flex-shrink: 0; }
.gv2-track-node { height: 34px; border-radius: 8px; background: #edf4fc; border: 1px solid #c6dcf6; color: #002b5c; font-size: 13px; font-weight: 800; display: flex; align-items: center; justify-content: center; gap: 6px; }
.gv2-track-node.is-focus { background: linear-gradient(135deg, #002b5c, #0056b3); color: #ffffff; border-color: transparent; }
.gv2-track-arrow { text-align: center; color: #5b8fc7; font-size: 16px; font-weight: 800; }
.gv2-card { background: #ffffff; border: 1px solid #d6e2f0; border-radius: 12px; padding: 15px 17px; display: flex; flex-direction: column; gap: 10px; box-shadow: 0 4px 14px rgba(0,43,92,0.045); position: relative; overflow: hidden; }
.gv2-card::before { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 3px; background: linear-gradient(90deg, #0056b3, #66b2ff); }
.gv2-card.is-focus { border: 1.5px solid #0056b3; background: linear-gradient(180deg, #f4f9ff 0%, #ffffff 38%); box-shadow: 0 8px 22px rgba(0,86,179,0.09); }
.gv2-card.is-focus::before { height: 4px; background: linear-gradient(90deg, #002b5c, #0056b3); }
.gv2-card.is-neg::before, .gv2-card.is-red::before { background: linear-gradient(90deg, #dc2626, #f87171); }
.gv2-card.is-green::before { background: linear-gradient(90deg, #059669, #34d399); }
.gv2-card.is-compact { padding: 12px 15px 12px; gap: 8px; }
.gv2-card-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding-bottom: 7px; border-bottom: 1px solid #eaf1f9; flex-shrink: 0; }
.gv2-card-title { font-size: 15.5px; font-weight: 800; color: #002b5c; display: flex; align-items: center; gap: 8px; line-height: 1.25; }
.gv2-card.is-compact .gv2-card-title { font-size: 14.5px; }
.gv2-pill { font-size: 11.5px; font-weight: 800; color: #0056b3; background: #eaf3fd; border: 1px solid #c4dcf7; padding: 3px 10px; border-radius: 999px; white-space: nowrap; flex-shrink: 0; }
.gv2-step-num { font-size: 12px; font-weight: 800; color: #0056b3; background: #eaf3fd; border: 1px solid #c4dcf7; min-width: 28px; height: 24px; padding: 0 7px; border-radius: 6px; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; white-space: nowrap; }
.gv2-micro-slot { height: 72px; border: 1px dashed #b9d2ee; border-radius: 8px; background: #f8fbff; display: flex; align-items: center; justify-content: center; padding: 8px 10px; }
.gv2-neg-box { background: #fff6f7; border: 1px solid #f4cfd5; border-left: 3.5px solid #d9384e; border-radius: 8px; padding: 11px 14px; font-size: 13.5px; line-height: 1.55; color: #5c1f2a; }
.gv2-pos-box { flex: 1; background: #f2f8ff; border: 1px solid #c7dff8; border-left: 3.5px solid #0056b3; border-radius: 8px; padding: 11px 14px; font-size: 13.5px; line-height: 1.55; color: #0f294a; display: flex; flex-direction: column; gap: 8px; }
.gv2-sub-label { font-size: 12px; font-weight: 800; letter-spacing: 0.04em; margin-bottom: 4px; display: block; color: #0056b3; }
.gv2-sub-label.is-neg { color: #c42b40; }
.gv2-num-list { flex: 1; display: flex; flex-direction: column; gap: 10px; }
.gv2-num-item { display: flex; align-items: flex-start; gap: 9px; font-size: 14px; line-height: 1.5; color: #1b2f4b; }
.gv2-item-row { flex: 1; background: #f7faff; border: 1px solid #dce8f7; border-radius: 8px; padding: 10px 12px; display: flex; align-items: center; gap: 10px; font-size: 13.5px; line-height: 1.48; color: #162d4d; }
.gv2-num-badge { width: 22px; height: 22px; border-radius: 50%; background: #0056b3; color: #ffffff; font-size: 11px; font-weight: 800; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; }
.gv2-num-badge.is-neg { background: #d9384e; }
.gv2-takeaway { border-left: 3.5px solid #0056b3; padding: 9px 16px; background: #f4f8fe; border-radius: 0 8px 8px 0; font-size: 13.5px; font-weight: 600; color: #0f294a; line-height: 1.5; flex-shrink: 0; }
.gv2-flow-bar { display: flex; align-items: center; justify-content: center; gap: 12px; background: #f5f9ff; border: 1px solid #cfe0f3; border-radius: 10px; padding: 10px 18px; flex-shrink: 0; }
.gv2-flow-node { padding: 6px 18px; border-radius: 999px; background: #ffffff; border: 1.5px solid #0056b3; color: #002b5c; font-size: 13px; font-weight: 700; white-space: nowrap; }
.gv2-flow-node.is-final { background: linear-gradient(135deg, #002b5c, #0056b3); color: #ffffff; border-color: transparent; }
/* 场景E：上下多分区混合效益总览 */
.gv2-kv-list { display: flex; flex-direction: column; gap: 8px; flex: 1; min-height: 0; }
.gv2-kv-row { flex: 1; display: flex; align-items: center; gap: 9px; padding: 8px 10px; border-radius: 8px; background: #f6faff; border: 1px solid #dce9f8; font-size: 13.2px; line-height: 1.46; color: #243954; }
.gv2-kv-row:has(.is-old) { background: #fff8f9; border-color: #f6dce0; }
.gv2-kv-badge { flex-shrink: 0; min-width: 46px; padding: 2px 7px; border-radius: 5px; font-size: 11.5px; font-weight: 700; text-align: center; line-height: 1.35; }
.gv2-kv-badge.is-old { background: #fde8eb; color: #b91c34; border: 1px solid #f4cfd5; }
.gv2-kv-badge.is-new { background: #e3f0ff; color: #0056b3; border: 1px solid #bfd8fa; }
.gv2-kv-val { flex: 1; min-width: 0; font-size: 13.2px; line-height: 1.46; color: #243954; }
.gv2-calc-box { min-height: 46px; display: flex; align-items: center; background: #eef5fe; border: 1px solid #cfe1f7; border-left: 3px solid #0056b3; border-radius: 7px; padding: 7px 10px; font-size: 12.4px; line-height: 1.45; color: #2b4466; flex-shrink: 0; }
.gv2-metric-bar { background: linear-gradient(90deg, #002b5c 0%, #0056b3 100%); color: #ffffff; border-radius: 8px; padding: 7px 12px; font-size: 13.5px; font-weight: 800; text-align: center; flex-shrink: 0; }
.gv2-body-text { font-size: 13.6px; line-height: 1.56; color: #243954; }
.gv2-body-text strong { color: #002b5c; font-weight: 800; }
.gv2-roi-bar { flex-shrink: 0; display: flex; align-items: center; justify-content: center; gap: 10px; background: linear-gradient(90deg, #002b5c 0%, #0056b3 65%, #2b82e5 100%); color: #ffffff; border-radius: 9px; padding: 10px 18px; font-size: 14px; font-weight: 800; text-align: center; box-shadow: 0 6px 16px rgba(0,43,92,0.14); }
/* 场景F：非对称流程架构对比 + 右侧结构化双卡清单 */
.gv2-arch-stage { flex: 1; min-height: 0; display: grid; grid-template-columns: 1.55fr 28px 0.72fr 1.15fr; gap: 10px; align-items: stretch; }
.gv2-arch-bridge { display: flex; align-items: center; justify-content: center; }
.gv2-arch-arrow { width: 28px; height: 28px; border-radius: 50%; background: linear-gradient(135deg, #002b5c, #0056b3); color: #ffffff; display: flex; align-items: center; justify-content: center; font-size: 14px; font-weight: 800; box-shadow: 0 4px 10px rgba(0,86,179,0.22); }
.gv2-panel { background: #ffffff; border: 1px solid #cfe0f3; border-radius: 12px; box-shadow: 0 4px 14px rgba(0,43,92,0.05); display: flex; flex-direction: column; overflow: hidden; }
.gv2-panel.is-neg { border-color: #e6cdd3; }
.gv2-panel-head { background: linear-gradient(125deg, #002b5c 0%, #0056b3 100%); color: #ffffff; padding: 9px 14px; display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-shrink: 0; }
.gv2-panel-head.is-muted { background: linear-gradient(125deg, #475569 0%, #64748b 100%); }
.gv2-panel-title { font-size: 15px; font-weight: 800; color: #ffffff; line-height: 1.25; }
.gv2-panel-tag { display: inline-flex; align-items: center; justify-content: center; font-size: 10.5px; font-weight: 700; color: #ffffff; background: rgba(255,255,255,0.16); border: 1px solid rgba(255,255,255,0.3); padding: 2px 9px; border-radius: 999px; white-space: nowrap; flex-shrink: 0; }
.gv2-panel-body { flex: 1; min-height: 0; padding: 10px 12px; display: flex; flex-direction: column; gap: 8px; }
.gv2-flow-cols { flex: 1; min-height: 0; display: grid; gap: 8px; align-items: start; }
.gv2-flow-cols.is-3 { grid-template-columns: 1.38fr 0.85fr 0.85fr; }
.gv2-flow-cols.is-2 { grid-template-columns: 1fr 1fr; }
.gv2-flow-col { display: flex; flex-direction: column; align-items: center; gap: 5px; min-width: 0; }
.gv2-flow-split { width: 100%; display: grid; grid-template-columns: 1fr 1fr; gap: 5px; align-items: start; }
.gv2-fnode { width: 100%; padding: 5px 7px; border-radius: 7px; font-size: 11.5px; font-weight: 700; line-height: 1.25; text-align: center; white-space: nowrap; }
.gv2-fnode.is-ok { background: linear-gradient(135deg, #002b5c, #0056b3); color: #ffffff; }
.gv2-fnode.is-ok-soft { background: #edf4fc; color: #002b5c; border: 1px solid #bfd8f6; }
.gv2-fnode.is-gap { background: #fff4e8; color: #b45309; border: 1.5px solid #f59e0b; }
.gv2-fnode.is-wrap { white-space: normal; }
.gv2-flow-down { font-size: 11px; font-weight: 800; color: #5b8fc7; line-height: 1; text-align: center; }
.gv2-flow-warn { width: 100%; padding: 5px 8px 7px; border-radius: 6px; background: #fff1f2; border: 1px solid #fecdd3; border-left: 3px solid #dc2626; color: #b91c1c; font-size: 10.5px; font-weight: 700; line-height: 1.38; text-align: left; }
.gv2-flow-legend { display: flex; align-items: center; justify-content: center; gap: 14px; padding-top: 6px; border-top: 1px dashed #dce7f4; font-size: 11px; color: #4b617d; flex-shrink: 0; }
.gv2-legend-item { display: inline-flex; align-items: center; gap: 5px; white-space: nowrap; }
.gv2-legend-dot { width: 9px; height: 9px; border-radius: 3px; flex-shrink: 0; }
.gv2-legend-dot.is-ok { background: #0056b3; }
.gv2-legend-dot.is-gap { background: #f59e0b; }
.gv2-legend-dot.is-warn { background: #dc2626; }
.gv2-side-stack { display: flex; flex-direction: column; gap: 10px; min-height: 0; }
.gv2-side-stack > * { flex: 0 1 auto; min-height: 0; }
.gv2-issue-list { flex: 0 1 auto; min-height: 0; display: flex; flex-direction: column; gap: 6px; }
.gv2-issue-item { flex: 0 0 auto; display: flex; align-items: flex-start; gap: 8px; padding: 7px 10px; border-radius: 8px; background: #fff8f8; border: 1px solid #f6d5d9; }
.gv2-issue-item.is-blue { background: #f5f9ff; border-color: #d4e4f7; }
.gv2-issue-body { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 2px; }
.gv2-issue-title { font-size: 12.2px; font-weight: 800; color: #0f1f38; line-height: 1.3; }
.gv2-issue-desc { font-size: 11.4px; font-weight: 400; color: #3f526b; line-height: 1.38; }
/* 场景G：六宫格需求矩阵 + 底部 5 项横向目标栏 */
.gv2-matrix-6 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(2, 1fr); gap: 12px; }
.gv2-card-desc { flex: 1; font-size: 12.8px; line-height: 1.5; color: #2b3f59; display: flex; align-items: center; }
.gv2-card-foot { flex-shrink: 0; margin-top: 6px; padding: 5px 10px; border-radius: 6px; background: #f4f8fe; border-left: 3px solid #93b4d8; font-size: 11.5px; font-weight: 700; color: #4b617d; line-height: 1.32; }
.gv2-card.is-red .gv2-card-foot, .gv2-card.is-neg .gv2-card-foot { background: #fff5f5; border-left-color: #ef4444; color: #991b1b; }
.gv2-card.is-green .gv2-card-foot { background: #f0fdf7; border-left-color: #10b981; color: #065f46; }
.gv2-goals-row { flex-shrink: 0; display: grid; grid-template-columns: repeat(5, 1fr); gap: 10px; }
.gv2-goal-card { background: linear-gradient(180deg, #f8fbff 0%, #ffffff 100%); border: 1px solid #d5e4f5; border-radius: 10px; padding: 10px 10px 9px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 4px; text-align: center; }
.gv2-goal-title { width: 100%; font-size: 13.5px; font-weight: 800; color: #002b5c; line-height: 1.25; }
.gv2-goal-desc { width: 100%; font-size: 11.8px; color: #4b617d; line-height: 1.42; text-align: center; }`;

  const greeV1StarterCss = `/* gree 经典工业精工蓝 V2 定稿标准骨架（纯白点阵画布 + 顶部细蓝条 + 编号铭牌页眉 + 双色SVG图标 + 星环信息图） */
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body { width: 100%; height: 100%; background: #dce5f2; font-family: "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif; color: #102036; overflow: hidden; }
.deck-stage { width: 100vw; height: 100vh; display: flex; align-items: center; justify-content: center; }
.deck-canvas { position: relative; width: 1280px; height: 720px; background: #ffffff; overflow: hidden; box-shadow: 0 24px 64px rgba(0,43,92,0.16); }
.slide { position: absolute; inset: 0; width: 1280px; height: 720px; padding: 26px 46px 44px; display: none; flex-direction: column; background: #ffffff; background-image: radial-gradient(rgba(0,86,179,0.085) 1px, transparent 1px); background-size: 24px 24px; overflow: hidden; }
.slide.is-active { display: flex; }
.slide::before { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 5px; background: linear-gradient(90deg, #002b5c 0%, #0056b3 45%, #0078d7 80%, #0ea5e9 100%); z-index: 10; }
.g1-bg-arc { position: absolute; right: -80px; top: -90px; width: 380px; height: 380px; pointer-events: none; opacity: 0.55; z-index: 0; }
.slide > *:not(.g1-bg-arc):not(.g1-footer) { position: relative; z-index: 2; }
.g1-header { display: flex; align-items: center; justify-content: space-between; gap: 16px; padding-bottom: 12px; margin-bottom: 14px; border-bottom: 1.5px solid #e0e8f3; flex-shrink: 0; }
.g1-header-left { display: flex; align-items: center; gap: 14px; }
.g1-badge-num { width: 42px; height: 42px; border-radius: 10px; background: linear-gradient(135deg, #002b5c 0%, #0056b3 60%, #0078d7 100%); color: #ffffff; display: flex; align-items: center; justify-content: center; font-family: "JetBrains Mono", Menlo, monospace; font-size: 16px; font-weight: 700; box-shadow: 0 6px 16px rgba(0,86,179,0.24); flex-shrink: 0; }
.g1-kicker { position: relative; padding-left: 20px; font-family: "JetBrains Mono", Menlo, monospace; font-size: 10.5px; font-weight: 700; letter-spacing: 0.14em; text-transform: uppercase; color: #0078d7; margin-bottom: 2px; line-height: 1.3; }
.g1-kicker::before { content: ""; position: absolute; left: 0; top: 50%; transform: translateY(-50%); width: 14px; height: 2px; background: #0078d7; border-radius: 2px; }
.g1-title { font-size: 25px; font-weight: 700; color: #102036; letter-spacing: -0.015em; line-height: 1.2; }
.g1-subtitle { font-size: 13px; font-weight: 500; color: #4b617d; margin-top: 3px; line-height: 1.3; }
.g1-pill { display: inline-flex; align-items: center; gap: 7px; font-size: 12px; font-weight: 600; color: #003a75; background: linear-gradient(135deg, #f0f6ff 0%, #e4effe 100%); border: 1px solid #c2d4eb; padding: 6px 14px; border-radius: 999px; white-space: nowrap; }
.g1-pill-dot { width: 7px; height: 7px; border-radius: 50%; background: #0078d7; box-shadow: 0 0 0 3px rgba(0,120,215,0.18); flex-shrink: 0; }
.g1-banner { display: flex; align-items: center; gap: 14px; background: linear-gradient(90deg, #f3f8ff 0%, #ffffff 100%); border: 1px solid #c2d4eb; border-left: 4px solid #0056b3; border-radius: 10px; padding: 11px 16px; margin-bottom: 14px; box-shadow: 0 4px 14px rgba(0,58,117,0.04); flex-shrink: 0; }
.g1-banner-icon { width: 34px; height: 34px; border-radius: 8px; background: #e6f0fd; display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
.g1-banner-text { flex: 1; font-size: 13.8px; line-height: 1.56; color: #3f526b; }
.g1-banner-text strong { color: #003a75; font-weight: 700; }
.g1-key-tag { display: inline-flex; align-items: center; justify-content: center; gap: 4px; color: #0056b3; background: #e6f1fe; border: 1px solid #bfd8fa; font-weight: 700; padding: 3px 11px; border-radius: 999px; font-size: 12px; white-space: nowrap; flex-shrink: 0; text-align: center; }
.g1-hub-stage { flex: 1; min-height: 0; display: grid; grid-template-columns: 1fr 276px 1fr; gap: 16px; align-items: center; }
.g1-col { display: flex; flex-direction: column; gap: 14px; height: 100%; justify-content: center; }
.g1-center { display: flex; flex-direction: column; align-items: center; justify-content: center; }
.g1-grid-2 { flex: 1; min-height: 0; display: grid; grid-template-columns: 1fr 1fr; gap: 20px; }
.g1-grid-3 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; }
.g1-card { background: #ffffff; border: 1px solid #e0e8f3; border-radius: 12px; padding: 14px 16px 13px; box-shadow: 0 8px 24px rgba(0,58,117,0.06); position: relative; overflow: hidden; display: flex; flex-direction: column; }
.g1-card::after { content: ""; position: absolute; top: 0; left: 0; right: 0; height: 3px; background: linear-gradient(90deg, #003a75, #0078d7); }
.g1-card.is-alt::after { background: linear-gradient(90deg, #0078d7, #0ea5e9); }
.g1-card-head { display: flex; align-items: center; justify-content: flex-start; gap: 10px; margin-bottom: 10px; padding-bottom: 8px; border-bottom: 1px dashed #e0e8f3; flex-shrink: 0; }
.g1-card-title-wrap { display: flex; align-items: center; gap: 10px; min-width: 0; }
.g1-icon-box { width: 32px; height: 32px; border-radius: 8px; background: linear-gradient(135deg, #ebf4ff 0%, #dcebff 100%); border: 1px solid #c9dff9; display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
.g1-card-title { font-size: 16px; font-weight: 700; color: #002b5c; line-height: 1.25; }
.g1-step-chip { margin-left: auto; display: inline-flex; align-items: center; justify-content: center; font-family: "JetBrains Mono", Menlo, monospace; font-size: 11px; font-weight: 700; color: #ffffff; background: linear-gradient(135deg, #003a75, #0078d7); padding: 2px 9px; border-radius: 999px; letter-spacing: 0.04em; white-space: nowrap; flex-shrink: 0; text-align: center; }
.g1-list { list-style: none; margin: 0; padding: 0; display: grid; gap: 6px; }
.g1-list li { font-size: 13.8px; line-height: 1.44; color: #3f526b; padding: 5px 10px 5px 22px; border-radius: 6px; position: relative; background: #fafbfd; border: 1px solid transparent; }
.g1-list li::before { content: ""; position: absolute; left: 9px; top: 12px; width: 5px; height: 5px; border-radius: 50%; background: #a5b8d0; }
.g1-list li.is-key { color: #0056b3; font-weight: 600; background: linear-gradient(90deg, #edf5ff 0%, #f6faff 100%); border-color: #cfe2fa; }
.g1-list li.is-key::before { background: #0078d7; box-shadow: 0 0 0 3px rgba(0,120,215,0.16); }
.g1-panel { background: #ffffff; border: 1px solid #c2d4eb; border-radius: 14px; box-shadow: 0 8px 24px rgba(0,58,117,0.06); display: flex; flex-direction: column; overflow: hidden; }
.g1-panel.is-neg { border-color: #e9cdd2; }
.g1-panel-head { background: linear-gradient(125deg, #002b5c 0%, #003a75 55%, #0056b3 100%); color: #ffffff; padding: 11px 16px; display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-shrink: 0; }
.g1-panel-head.is-muted { background: linear-gradient(125deg, #475569 0%, #64748b 100%); }
.g1-panel-head-left { display: flex; align-items: center; gap: 11px; min-width: 0; }
.g1-panel-title { font-size: 16px; font-weight: 700; color: #ffffff; line-height: 1.25; }
.g1-panel-tag { display: inline-flex; align-items: center; justify-content: center; font-family: "JetBrains Mono", Menlo, monospace; font-size: 10.5px; font-weight: 700; color: #ffffff; background: rgba(255,255,255,0.16); border: 1px solid rgba(255,255,255,0.3); padding: 2px 9px; border-radius: 999px; white-space: nowrap; flex-shrink: 0; text-align: center; }
.g1-panel-icon { width: 32px; height: 32px; border-radius: 8px; background: rgba(255,255,255,0.15); border: 1px solid rgba(255,255,255,0.26); display: flex; align-items: center; justify-content: center; flex-shrink: 0; }
.g1-panel-body { flex: 1; min-height: 0; padding: 14px 16px; display: flex; flex-direction: column; gap: 11px; }
/* 场景B：前后对比演进舞台（撑满高度 + 中央过渡箭头 + 底部公式栏） */
.g1-compare-stage { flex: 1; min-height: 0; display: grid; grid-template-columns: 1fr 48px 1fr; gap: 10px; align-items: stretch; }
.g1-vs-bridge { display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 6px; }
.g1-vs-circle { width: 42px; height: 42px; border-radius: 50%; background: linear-gradient(135deg, #003a75 0%, #0078d7 100%); display: flex; align-items: center; justify-content: center; box-shadow: 0 6px 16px rgba(0,86,179,0.28); }
.g1-compare-list { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 10px; }
.g1-compare-item { flex: 1; display: flex; align-items: center; gap: 12px; padding: 10px 14px; border-radius: 10px; font-size: 14.5px; font-weight: 600; line-height: 1.45; }
.g1-compare-item.is-neg { background: #fff6f7; border: 1px solid #f4cfd5; color: #5c1f2a; }
.g1-compare-item.is-pos { background: linear-gradient(90deg, #eff6ff 0%, #f8fbff 100%); border: 1px solid #c6defa; color: #003a75; }
.g1-num-circle { width: 26px; height: 26px; border-radius: 50%; display: inline-flex; align-items: center; justify-content: center; font-family: "JetBrains Mono", Menlo, monospace; font-size: 12px; font-weight: 700; color: #ffffff; flex-shrink: 0; text-align: center; }
.g1-num-circle.is-neg { background: linear-gradient(135deg, #d9384e, #ef5366); }
.g1-num-circle.is-pos { background: linear-gradient(135deg, #003a75, #0078d7); }
.g1-roadmap-bar { background: linear-gradient(90deg, #f3f8ff 0%, #ffffff 100%); border: 1px solid #c2d4eb; border-left: 4px solid #0056b3; border-radius: 10px; padding: 10px 16px; margin-top: 12px; display: flex; flex-direction: column; gap: 7px; flex-shrink: 0; }
.g1-formula-row { display: flex; align-items: center; justify-content: center; gap: 10px; flex-wrap: nowrap; }
.g1-formula-chip { display: inline-flex; align-items: center; justify-content: center; padding: 4px 14px; border-radius: 999px; font-size: 12.5px; font-weight: 700; white-space: nowrap; text-align: center; }
.g1-formula-chip.is-tag { background: #003a75; color: #ffffff; }
.g1-formula-chip.is-node { background: #ffffff; color: #003a75; border: 1.5px solid #93bdf0; }
.g1-formula-chip.is-result { background: linear-gradient(135deg, #003a75, #0078d7); color: #ffffff; box-shadow: 0 4px 12px rgba(0,86,179,0.22); }
.g1-formula-op { display: inline-flex; align-items: center; justify-content: center; font-size: 15px; font-weight: 800; color: #0056b3; width: 20px; text-align: center; }
.g1-roadmap-desc { font-size: 13px; line-height: 1.5; color: #3f526b; text-align: center; }
/* 场景D：双栏问题诊断（原因剖析 + 撑满高度的编号改善举措卡） */
.g1-neg-box { background: #fff6f7; border: 1px solid #f4cfd5; border-left: 3.5px solid #d9384e; border-radius: 9px; padding: 10px 13px; font-size: 13.2px; line-height: 1.52; color: #5c1f2a; flex-shrink: 0; }
.g1-pos-box { flex: 1; min-height: 0; background: #f4f9ff; border: 1px solid #c9dff7; border-left: 3.5px solid #0056b3; border-radius: 9px; padding: 10px 13px; display: flex; flex-direction: column; gap: 8px; }
.g1-sec-badge { display: inline-flex; align-items: center; justify-content: center; font-size: 11.5px; font-weight: 700; padding: 2px 9px; border-radius: 6px; width: fit-content; margin-bottom: 5px; text-align: center; }
.g1-sec-badge.is-neg { background: #fde2e6; color: #b91c34; }
.g1-sec-badge.is-pos { background: #dbeafe; color: #003a75; margin-bottom: 0; }
.g1-action-list { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 8px; }
.g1-action-item { flex: 1; display: flex; align-items: center; gap: 10px; background: #ffffff; border: 1px solid #d5e6fa; border-radius: 8px; padding: 7px 11px; }
.g1-action-num { width: 22px; height: 22px; border-radius: 6px; background: linear-gradient(135deg, #003a75, #0078d7); color: #ffffff; display: inline-flex; align-items: center; justify-content: center; font-family: "JetBrains Mono", Menlo, monospace; font-size: 11px; font-weight: 700; flex-shrink: 0; text-align: center; }
.g1-action-text { font-size: 13.2px; line-height: 1.44; color: #2b3f59; }
.g1-action-text strong { color: #003a75; font-weight: 700; }
/* 场景E：上下多分区 / 混合效益总览（按内容比例分配高度 + Flex 键值行绝不叠字） */
.g1-stack { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 11px; }
.g1-sec-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-shrink: 0; }
.g1-sec-heading { position: relative; padding-left: 12px; font-size: 15px; font-weight: 700; color: #002b5c; line-height: 1.25; }
.g1-sec-heading::before { content: ""; position: absolute; left: 0; top: 50%; transform: translateY(-50%); width: 4px; height: 15px; border-radius: 2px; background: linear-gradient(180deg, #003a75, #0078d7); }
.g1-grid-3.is-auto, .g1-grid-2.is-auto { flex: 0 0 auto; min-height: auto; }
.g1-grid-3.is-grow, .g1-grid-2.is-grow { flex: 1 1 auto; min-height: 0; }
.g1-card.is-compact { padding: 12px 15px 12px; gap: 8px; }
.g1-card.is-compact .g1-card-head { margin-bottom: 2px; padding-bottom: 7px; }
.g1-card.is-compact .g1-card-title { font-size: 14.2px; letter-spacing: -0.01em; }
.g1-kv-list { display: flex; flex-direction: column; gap: 8px; flex: 1; min-height: 0; }
.g1-kv-row { flex: 1; display: flex; align-items: center; gap: 9px; padding: 8px 10px; border-radius: 8px; background: #f6faff; border: 1px solid #dce9f8; font-size: 13.2px; line-height: 1.46; color: #243954; }
.g1-kv-row:has(.is-old) { background: #fff8f9; border-color: #f6dce0; }
.g1-kv-badge { flex-shrink: 0; min-width: 46px; padding: 2px 7px; border-radius: 5px; font-size: 11.5px; font-weight: 700; text-align: center; line-height: 1.35; }
.g1-kv-badge.is-old { background: #fde8eb; color: #b91c34; border: 1px solid #f4cfd5; }
.g1-kv-badge.is-new { background: #e3f0ff; color: #0056b3; border: 1px solid #bfd8fa; }
.g1-kv-val { flex: 1; min-width: 0; font-size: 13.2px; line-height: 1.46; color: #243954; }
.g1-calc-box { min-height: 48px; display: flex; align-items: center; background: #eef5fe; border: 1px solid #cfe1f7; border-left: 3px solid #0078d7; border-radius: 7px; padding: 7px 10px; font-size: 12.4px; line-height: 1.45; color: #2b4466; flex-shrink: 0; }
.g1-metric-bar { background: linear-gradient(90deg, #003a75 0%, #0078d7 100%); color: #ffffff; border-radius: 8px; padding: 7px 12px; font-size: 13.5px; font-weight: 700; text-align: center; flex-shrink: 0; }
.g1-body-text { font-size: 13.6px; line-height: 1.56; color: #243954; }
.g1-body-text strong { color: #003a75; font-weight: 700; }
.g1-roi-bar { flex-shrink: 0; display: flex; align-items: center; justify-content: center; gap: 10px; background: linear-gradient(90deg, #002b5c 0%, #004b93 55%, #0066c4 100%); color: #ffffff; border-radius: 9px; padding: 10px 18px; font-size: 14px; font-weight: 700; text-align: center; box-shadow: 0 6px 16px rgba(0,58,117,0.16); }
/* 场景F：非对称流程架构对比 + 右侧结构化清单（严禁把复杂多分支与单链路强行 1:1 等宽平分） */
.g1-arch-stage { flex: 1; min-height: 0; display: grid; grid-template-columns: 1.55fr 28px 0.72fr 1.15fr; gap: 10px; align-items: stretch; }
.g1-arch-stage .g1-panel-head { padding: 9px 12px; gap: 6px; min-height: 46px; }
.g1-arch-stage .g1-panel-head-left { gap: 7px; }
.g1-arch-stage .g1-panel-icon { width: 26px; height: 26px; }
.g1-arch-stage .g1-panel-title { font-size: 14.5px; white-space: nowrap; }
.g1-arch-stage .g1-panel-tag { font-size: 10px; padding: 2px 7px; }
.g1-arch-bridge { display: flex; align-items: center; justify-content: center; }
.g1-arch-arrow { width: 28px; height: 28px; border-radius: 50%; background: linear-gradient(135deg, #003a75, #0078d7); display: flex; align-items: center; justify-content: center; box-shadow: 0 4px 10px rgba(0,86,179,0.24); }
.g1-flow-root { display: flex; align-items: center; justify-content: center; gap: 8px; flex-shrink: 0; }
.g1-flow-cols { flex: 1; min-height: 0; display: grid; gap: 8px; align-items: start; }
.g1-flow-cols.is-3 { grid-template-columns: 1.52fr 0.78fr 0.78fr; }
.g1-flow-cols.is-2 { grid-template-columns: 1fr 1fr; }
.g1-flow-col { display: flex; flex-direction: column; align-items: center; gap: 6px; min-width: 0; }
.g1-flow-split { width: 100%; display: grid; grid-template-columns: 1fr 1fr; gap: 5px; align-items: start; }
.g1-flow-node { width: 100%; min-height: 24px; padding: 5px 6px; border-radius: 7px; font-size: 11.5px; font-weight: 700; line-height: 1.25; text-align: center; white-space: nowrap; }
.g1-flow-node.is-ok { background: linear-gradient(135deg, #003a75, #0056b3); color: #ffffff; }
.g1-flow-node.is-ok-soft { background: #edf5ff; color: #003a75; border: 1px solid #b8d5f8; }
.g1-flow-node.is-gap { background: #fff4e8; color: #b45309; border: 1.5px solid #f59e0b; }
.g1-flow-node.is-wrap { white-space: normal; }
.g1-flow-down { font-size: 11px; font-weight: 800; color: #5b8fc7; line-height: 1; text-align: center; }
.g1-flow-warn { width: 100%; padding: 5px 7px 6px; border-radius: 6px; background: #fff1f2; border: 1px solid #fecdd3; border-left: 3px solid #dc2626; color: #b91c1c; font-size: 10.5px; font-weight: 700; line-height: 1.35; text-align: left; }
.g1-flow-legend { display: flex; align-items: center; justify-content: center; gap: 14px; padding-top: 6px; border-top: 1px dashed #e0e8f3; font-size: 11px; color: #4b617d; flex-shrink: 0; }
.g1-legend-item { display: inline-flex; align-items: center; gap: 5px; white-space: nowrap; }
.g1-legend-dot { width: 9px; height: 9px; border-radius: 3px; flex-shrink: 0; }
.g1-legend-dot.is-ok { background: #0056b3; }
.g1-legend-dot.is-gap { background: #f59e0b; }
.g1-legend-dot.is-warn { background: #dc2626; }
.g1-side-stack { display: flex; flex-direction: column; gap: 10px; min-height: 0; }
.g1-side-stack > * { flex: 0 1 auto; min-height: 0; }
.g1-issue-list { flex: 0 1 auto; min-height: 0; display: flex; flex-direction: column; gap: 6px; }
.g1-issue-item { flex: 0 0 auto; display: flex; align-items: flex-start; gap: 8px; padding: 7px 10px; border-radius: 8px; background: #fff8f8; border: 1px solid #f6d5d9; }
.g1-issue-item.is-blue { background: #f5f9ff; border-color: #d4e4f7; }
.g1-issue-body { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 2px; }
.g1-issue-title { font-size: 12.2px; font-weight: 700; color: #0f1f38; line-height: 1.3; }
.g1-issue-desc { font-size: 11.4px; font-weight: 400; color: #3f526b; line-height: 1.38; }
/* 场景G：六宫格需求矩阵 + 底部多目标横排（无多余内嵌灰盒，保证 13px 清晰正文与底部整齐两行目标） */
.g1-matrix-6 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(2, 1fr); gap: 12px; }
.g1-card.is-red::after { background: linear-gradient(90deg, #dc2626, #f87171); }
.g1-card.is-green::after { background: linear-gradient(90deg, #059669, #34d399); }
.g1-card-desc { flex: 1; font-size: 12.8px; line-height: 1.5; color: #2b3f59; display: flex; align-items: center; }
.g1-card-foot { flex-shrink: 0; margin-top: 6px; padding: 5px 10px; border-radius: 6px; background: #f4f8fe; border-left: 3px solid #93b4d8; font-size: 11.5px; font-weight: 600; color: #4b617d; line-height: 1.32; }
.g1-card.is-red .g1-card-foot { background: #fff5f5; border-left-color: #ef4444; color: #991b1b; }
.g1-card.is-green .g1-card-foot { background: #f0fdf7; border-left-color: #10b981; color: #065f46; }
.g1-goals-row { flex-shrink: 0; display: grid; grid-template-columns: repeat(5, 1fr); gap: 10px; }
.g1-goal-card { background: linear-gradient(180deg, #f8fbff 0%, #ffffff 100%); border: 1px solid #d5e4f5; border-radius: 10px; padding: 10px 10px 9px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 4px; text-align: center; }
.g1-goal-title { width: 100%; font-size: 13.5px; font-weight: 700; color: #002b5c; line-height: 1.25; }
.g1-goal-desc { width: 100%; font-size: 11.8px; color: #4b617d; line-height: 1.42; text-align: center; }
.g1-footer { position: absolute; left: 46px; right: 46px; bottom: 14px; display: flex; align-items: center; justify-content: space-between; font-size: 11.5px; color: #7688a1; z-index: 10; pointer-events: none; }
.g1-footer-brand { display: flex; align-items: center; gap: 8px; font-weight: 600; color: #003a75; opacity: 0.78; }
.g1-footer-dot { width: 6px; height: 6px; border-radius: 2px; background: #0078d7; }
.g1-footer-page { font-family: "JetBrains Mono", Menlo, monospace; font-weight: 700; color: #0056b3; }`;

  const processEngineeringStarterCss = `/* process-engineering 工艺工程风标准骨架（冷白工程底 + 深海蓝通栏顶栏 + 左上24px朱红锁块 + 右上红胶囊 + 底部小结栏） */
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body { width: 100%; height: 100%; background: #dfe5f0; font-family: "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif; color: #112851; overflow: hidden; }
.deck-stage { width: 100vw; height: 100vh; display: flex; align-items: center; justify-content: center; }
.deck-canvas { position: relative; width: 1280px; height: 720px; background: #f8f9fd; overflow: hidden; box-shadow: 0 24px 68px rgba(17,40,81,0.18); }
.slide { position: absolute; inset: 0; width: 1280px; height: 720px; padding: 0; display: none; flex-direction: column; background: #f8f9fd; color: #112851; overflow: hidden; font-variant-numeric: tabular-nums; }
.slide.is-active { display: flex; }
/* 顶部深海蓝通栏 + 最左 24px 工业朱红锁块 + 右上红胶囊 */
.pe-header { height: 62px; padding: 0 40px 0 42px; background: linear-gradient(90deg, #c83428 0, #c83428 24px, #112851 24px, #112851 100%); display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-shrink: 0; }
.pe-title-wrap { display: flex; align-items: baseline; gap: 12px; min-width: 0; }
.pe-title { font-size: 27px; font-weight: 800; color: #ffffff; letter-spacing: 0.01em; line-height: 1.2; white-space: nowrap; }
.pe-subtitle { font-size: 13px; font-weight: 500; color: rgba(255,255,255,0.78); line-height: 1.2; }
.pe-part-badge { display: inline-flex; align-items: center; justify-content: center; height: 28px; padding: 0 18px; border-radius: 999px; background: #c83428; color: #ffffff; font-family: "JetBrains Mono", Menlo, monospace; font-size: 12px; font-weight: 700; letter-spacing: 0.06em; white-space: nowrap; flex-shrink: 0; }
/* 正文主区与底部「| 小结」收束栏 */
.pe-body { flex: 1; min-height: 0; padding: 18px 40px 14px; display: flex; flex-direction: column; gap: 12px; }
.pe-footer { height: 42px; padding: 0 40px; background: #f8f9fd; border-top: 1px solid #e2e8f0; display: flex; align-items: center; justify-content: space-between; gap: 16px; flex-shrink: 0; }
.pe-footer-left { display: flex; align-items: center; gap: 10px; min-width: 0; font-size: 13.5px; color: #334155; }
.pe-summary-bar { width: 4px; height: 15px; border-radius: 1px; background: #c83428; flex-shrink: 0; }
.pe-summary-tag { font-size: 13.5px; font-weight: 800; color: #c83428; white-space: nowrap; flex-shrink: 0; }
.pe-summary-text { font-size: 13.5px; color: #334155; line-height: 1.35; }
.pe-footer-page { font-family: "JetBrains Mono", Menlo, monospace; font-size: 12.5px; font-weight: 700; color: #5b6b82; white-space: nowrap; flex-shrink: 0; }
/* 导语、高亮与分区标题 */
.pe-banner { background: #ffffff; border: 1px solid #dde5f0; border-left: 4px solid #c83428; border-radius: 8px; padding: 10px 15px; font-size: 13.8px; line-height: 1.52; color: #334155; flex-shrink: 0; box-shadow: 0 3px 10px rgba(17,40,81,0.04); }
.pe-hl { color: #112851; font-weight: 800; }
.pe-num-alert { color: #c83428; font-weight: 800; }
.pe-sec-row { display: flex; align-items: center; justify-content: space-between; gap: 10px; flex-shrink: 0; }
.pe-sec-heading { position: relative; padding-left: 11px; font-size: 15px; font-weight: 800; color: #112851; line-height: 1.25; }
.pe-sec-heading::before { content: ""; position: absolute; left: 0; top: 50%; transform: translateY(-50%); width: 4px; height: 14px; border-radius: 1px; background: #c83428; }
.pe-key-tag { display: inline-flex; align-items: center; justify-content: center; padding: 3px 11px; border-radius: 999px; background: #eef2f9; border: 1px solid #ced9ea; color: #112851; font-size: 12px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }
.pe-key-tag.is-red { background: #fcede8; border-color: #f2c6be; color: #c83428; }
/* 栅格与布局容器 */
.pe-stack { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 11px; }
.pe-grid-2 { flex: 1; min-height: 0; display: grid; grid-template-columns: 1fr 1fr; gap: 16px; }
.pe-grid-3 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; }
.pe-grid-4 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; }
.pe-grid-5 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(5, 1fr); gap: 12px; }
.pe-grid-2.is-auto, .pe-grid-3.is-auto { flex: 0 0 auto; min-height: auto; }
.pe-grid-2.is-grow, .pe-grid-3.is-grow { flex: 1 1 auto; min-height: 0; }
.pe-exec-grid { flex: 1; min-height: 0; display: grid; grid-template-columns: 154px 1fr 360px; gap: 16px; }
/* 卡片体系（纯白卡 / 深海蓝主力卡 / 朱红警示卡 / 浅蓝辅卡） */
.pe-card { background: #ffffff; border: 1px solid #e2e8f0; border-radius: 10px; padding: 14px 16px; box-shadow: 0 4px 14px rgba(17,40,81,0.05); display: flex; flex-direction: column; gap: 9px; overflow: hidden; }
.pe-card.is-compact { padding: 11px 14px; gap: 7px; }
.pe-card.is-alert { background: #fcede8; border-color: #f2c6be; box-shadow: none; }
.pe-card.is-navy { background: linear-gradient(160deg, #112851 0%, #1e3c72 100%); border: none; color: #ffffff; box-shadow: 0 8px 22px rgba(17,40,81,0.18); }
.pe-card-head { display: flex; align-items: center; justify-content: space-between; gap: 8px; padding-bottom: 7px; border-bottom: 1px solid #eaf0f7; flex-shrink: 0; }
.pe-card.is-alert .pe-card-head { border-bottom-color: #f2c6be; }
.pe-card-title { font-size: 15px; font-weight: 800; color: #112851; line-height: 1.25; }
.pe-card.is-alert .pe-card-title { color: #c83428; }
.pe-soft-box { background: #eef3fa; border: 1px solid #dce5f2; border-radius: 7px; padding: 10px 13px; font-size: 13.5px; line-height: 1.5; color: #334155; }
.pe-alert-box { background: #fcede8; border: 1px solid #f2c6be; border-left: 3.5px solid #c83428; border-radius: 7px; padding: 10px 13px; font-size: 13.5px; line-height: 1.5; color: #6e1c16; }
/* 三阶工程蓝 + 朱红渐变章头卡（目录 / 分模块卡） */
.pe-panel { background: #ffffff; border: 1px solid #dce5f2; border-radius: 10px; box-shadow: 0 4px 14px rgba(17,40,81,0.05); overflow: hidden; display: flex; flex-direction: column; }
.pe-panel-head { padding: 11px 15px; color: #ffffff; background: linear-gradient(135deg, #112851 0%, #233e73 100%); display: flex; align-items: center; justify-content: space-between; gap: 8px; flex-shrink: 0; }
.pe-panel-head.is-tier-2 { background: linear-gradient(135deg, #2e508e 0%, #476aa8 100%); }
.pe-panel-head.is-tier-3 { background: linear-gradient(135deg, #6280b6 0%, #8ba5d0 100%); }
.pe-panel-head.is-alert { background: linear-gradient(135deg, #d23a2d 0%, #e2665e 100%); }
.pe-panel-head.is-muted { background: linear-gradient(135deg, #52678b 0%, #7d92b4 100%); }
.pe-panel-title { font-size: 15.5px; font-weight: 800; color: #ffffff; line-height: 1.25; }
.pe-panel-tag { display: inline-flex; align-items: center; justify-content: center; padding: 2px 9px; border-radius: 999px; background: rgba(255,255,255,0.18); border: 1px solid rgba(255,255,255,0.3); color: #ffffff; font-family: "JetBrains Mono", Menlo, monospace; font-size: 10.5px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }
.pe-panel-body { flex: 1; min-height: 0; padding: 12px 15px; display: flex; flex-direction: column; gap: 9px; }
.pe-tier-box { border-radius: 7px; padding: 10px 12px; color: #ffffff; text-align: center; background: linear-gradient(135deg, #112851 0%, #233e73 100%); display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 2px; }
.pe-tier-box.is-tier-2 { background: linear-gradient(135deg, #2e508e 0%, #476aa8 100%); }
.pe-tier-box.is-tier-3 { background: linear-gradient(135deg, #6280b6 0%, #8ba5d0 100%); }
.pe-tier-box.is-alert { background: linear-gradient(135deg, #d23a2d 0%, #e2665e 100%); }
/* 状态胶囊、编号与列表 */
.pe-pill-navy { display: inline-flex; align-items: center; justify-content: center; padding: 2px 9px; border-radius: 4px; background: #112851; color: #ffffff; font-size: 11.5px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }
.pe-pill-red { display: inline-flex; align-items: center; justify-content: center; padding: 2px 9px; border-radius: 4px; background: #c83428; color: #ffffff; font-size: 11.5px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }
.pe-pill-soft { display: inline-flex; align-items: center; justify-content: center; padding: 2px 9px; border-radius: 999px; background: #eef3fa; color: #112851; border: 1px solid #d5dfee; font-size: 11.5px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }
.pe-num-badge { width: 22px; height: 22px; border-radius: 50%; background: #112851; color: #ffffff; font-family: "JetBrains Mono", Menlo, monospace; font-size: 11px; font-weight: 700; display: inline-flex; align-items: center; justify-content: center; flex-shrink: 0; }
.pe-num-badge.is-red { background: #c83428; }
.pe-list { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 8px; }
.pe-item-row { flex: 1; display: flex; align-items: center; gap: 9px; padding: 8px 11px; border-radius: 7px; background: #f4f7fc; border: 1px solid #e1e8f2; font-size: 13.4px; line-height: 1.46; color: #26354d; }
.pe-item-row.is-alert { background: #fcede8; border-color: #f2c6be; color: #6e1c16; }
.pe-kv-list { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 7px; }
.pe-kv-row { flex: 1; display: flex; align-items: center; gap: 9px; padding: 7px 10px; border-radius: 7px; background: #f4f7fc; border: 1px solid #dce5f2; font-size: 13px; line-height: 1.45; color: #26354d; }
.pe-kv-row.is-alert { background: #fcede8; border-color: #f2c6be; }
.pe-kv-val { flex: 1; min-width: 0; font-size: 13px; line-height: 1.45; color: #26354d; }
.pe-calc-box { min-height: 44px; display: flex; align-items: center; background: #eef3fa; border: 1px solid #d5dfee; border-left: 3px solid #112851; border-radius: 6px; padding: 7px 10px; font-size: 12.2px; line-height: 1.44; color: #334155; flex-shrink: 0; }
.pe-metric-bar { background: linear-gradient(90deg, #112851 0%, #2e508e 100%); color: #ffffff; border-radius: 7px; padding: 7px 12px; font-size: 13.5px; font-weight: 800; text-align: center; flex-shrink: 0; }
.pe-roi-bar { flex-shrink: 0; display: flex; align-items: center; justify-content: center; gap: 10px; background: linear-gradient(90deg, #112851 0%, #1d3c72 70%, #c83428 100%); color: #ffffff; border-radius: 8px; padding: 9px 18px; font-size: 14px; font-weight: 800; text-align: center; }
/* 改善前 VS 改善后对比与工程数据表 */
.pe-vs-header { display: grid; grid-template-columns: 1fr auto 1fr; align-items: center; gap: 12px; flex-shrink: 0; }
.pe-vs-before { padding: 8px 16px; border-radius: 7px; background: linear-gradient(90deg, #52678b 0%, #7d92b4 100%); color: #ffffff; font-size: 15px; font-weight: 700; text-align: center; }
.pe-vs-after { padding: 8px 16px; border-radius: 7px; background: linear-gradient(90deg, #d23a2d 0%, #e2665e 100%); color: #ffffff; font-size: 15px; font-weight: 700; text-align: center; }
.pe-vs-circle { width: 40px; height: 40px; border-radius: 50%; background: #112851; color: #ffffff; font-family: "JetBrains Mono", Menlo, monospace; font-size: 14px; font-weight: 800; display: inline-flex; align-items: center; justify-content: center; }
.pe-vs-row { display: grid; grid-template-columns: 1fr 124px 1fr; align-items: center; gap: 12px; padding: 10px 14px; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 8px; font-size: 13.5px; line-height: 1.45; }
.pe-vs-dim { text-align: center; padding: 5px 10px; border-radius: 999px; background: #112851; color: #ffffff; font-size: 12.5px; font-weight: 700; white-space: nowrap; }
.pe-table { width: 100%; border-collapse: collapse; background: #ffffff; border: 1px solid #dce5f2; border-radius: 8px; overflow: hidden; font-size: 13.5px; }
.pe-table th { background: #112851; color: #ffffff; font-weight: 700; padding: 9px 12px; text-align: left; }
.pe-table td { padding: 9px 12px; border-bottom: 1px solid #e6ecf5; color: #334155; }
.pe-table tbody tr:nth-child(even) td { background: #f4f7fc; }
/* 非对称流程对比 + 六宫格矩阵（与 gree 场景 F/G 同等防重叠能力） */
.pe-arch-stage { flex: 1; min-height: 0; display: grid; grid-template-columns: 1.55fr 28px 0.72fr 1.15fr; gap: 10px; align-items: stretch; }
.pe-arch-bridge { display: flex; align-items: center; justify-content: center; }
.pe-arch-arrow { width: 28px; height: 28px; border-radius: 50%; background: #112851; color: #ffffff; display: flex; align-items: center; justify-content: center; font-size: 14px; font-weight: 800; }
.pe-flow-cols { flex: 1; min-height: 0; display: grid; gap: 8px; align-items: start; }
.pe-flow-cols.is-3 { grid-template-columns: 1.45fr 0.82fr 0.82fr; }
.pe-flow-cols.is-2 { grid-template-columns: 1fr 1fr; }
.pe-flow-col { display: flex; flex-direction: column; align-items: center; gap: 5px; min-width: 0; }
.pe-flow-split { width: 100%; display: grid; grid-template-columns: 1fr 1fr; gap: 5px; align-items: start; }
.pe-fnode { width: 100%; padding: 5px 7px; border-radius: 6px; font-size: 11.5px; font-weight: 700; line-height: 1.25; text-align: center; white-space: nowrap; }
.pe-fnode.is-ok { background: #112851; color: #ffffff; }
.pe-fnode.is-ok-soft { background: #eef3fa; color: #112851; border: 1px solid #c5d4ea; }
.pe-fnode.is-gap { background: #fff4e8; color: #b45309; border: 1.5px solid #f59e0b; }
.pe-fnode.is-wrap { white-space: normal; }
.pe-flow-down { font-size: 11px; font-weight: 800; color: #6280b6; line-height: 1; text-align: center; }
.pe-flow-warn { width: 100%; padding: 5px 8px; border-radius: 6px; background: #fcede8; border: 1px solid #f2c6be; border-left: 3px solid #c83428; color: #9b221a; font-size: 10.5px; font-weight: 700; line-height: 1.35; text-align: left; }
.pe-side-stack { display: flex; flex-direction: column; gap: 10px; min-height: 0; }
.pe-issue-list { display: flex; flex-direction: column; gap: 6px; }
.pe-issue-item { display: flex; align-items: flex-start; gap: 8px; padding: 7px 10px; border-radius: 7px; background: #fcede8; border: 1px solid #f2c6be; }
.pe-issue-item.is-blue { background: #f4f7fc; border-color: #dce5f2; }
.pe-issue-body { flex: 1; min-width: 0; display: flex; flex-direction: column; gap: 2px; }
.pe-issue-title { font-size: 12.2px; font-weight: 800; color: #112851; line-height: 1.3; }
.pe-issue-desc { font-size: 11.4px; color: #334155; line-height: 1.38; }
.pe-matrix-6 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(2, 1fr); gap: 12px; }
.pe-card-desc { flex: 1; font-size: 12.8px; line-height: 1.5; color: #334155; display: flex; align-items: center; }
.pe-card-foot { flex-shrink: 0; margin-top: 4px; padding: 5px 9px; border-radius: 6px; background: #f4f7fc; border-left: 3px solid #2e508e; font-size: 11.5px; font-weight: 700; color: #334155; line-height: 1.32; }
.pe-card.is-alert .pe-card-foot { background: #ffffff; border-left-color: #c83428; color: #9b221a; }
.pe-goals-row { flex-shrink: 0; display: grid; grid-template-columns: repeat(5, 1fr); gap: 10px; }
.pe-goal-card { background: #ffffff; border: 1px solid #dce5f2; border-top: 3px solid #112851; border-radius: 8px; padding: 9px 10px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 4px; text-align: center; }
.pe-goal-title { font-size: 13.5px; font-weight: 800; color: #112851; line-height: 1.25; }
.pe-goal-desc { font-size: 11.8px; color: #475569; line-height: 1.4; text-align: center; }
/* 封面页专属：左竖双色装订条 + 4栏 KPI */
.pe-cover-body { flex: 1; position: relative; padding: 62px 76px 56px 104px; display: flex; flex-direction: column; justify-content: center; gap: 18px; }
.pe-cover-spine { position: absolute; left: 50px; top: 48px; bottom: 48px; width: 14px; background: linear-gradient(180deg, #112851 0%, #112851 72%, #c83428 72%, #c83428 100%); border-radius: 1px; }
.pe-cover-title { font-size: 56px; font-weight: 800; color: #112851; line-height: 1.16; letter-spacing: -0.02em; }
.pe-cover-sub { font-size: 24px; color: #5b6b82; letter-spacing: 0.04em; }
.pe-cover-kpis { display: grid; grid-template-columns: repeat(4, 1fr); gap: 24px; margin-top: 20px; padding-top: 22px; border-top: 1px solid #d8e1ee; }
.pe-kpi-val { font-size: 36px; font-weight: 800; color: #112851; line-height: 1.1; }
.pe-kpi-val.is-alert { color: #c83428; }
.pe-kpi-label { margin-top: 6px; font-size: 14px; color: #5b6b82; }`;

  const equipmentProcessStarterCss = `/* equipment-process 设备工艺风标准骨架（极净工程白底 + 三阶工程钢蓝 + 机械钢炭灰 + 锻造琥珀熔金点睛） */
* { box-sizing: border-box; margin: 0; padding: 0; }
html, body { width: 100%; height: 100%; background: #dce3ee; font-family: "PingFang SC", "Hiragino Sans GB", "Microsoft YaHei", "Noto Sans CJK SC", sans-serif; color: #1e2530; overflow: hidden; }
.deck-stage { width: 100vw; height: 100vh; display: flex; align-items: center; justify-content: center; }
.deck-canvas { position: relative; width: 1280px; height: 720px; background: #ffffff; overflow: hidden; box-shadow: 0 24px 68px rgba(24,39,75,0.16); }
.slide { position: absolute; inset: 0; width: 1280px; height: 720px; padding: 26px 44px 18px; display: none; flex-direction: column; background: #ffffff; color: #1e2530; overflow: hidden; font-variant-numeric: tabular-nums; }
.slide.is-active { display: flex; }
/* 标志性斜切双区封面 */
.slide.ep-cover { padding: 0; }
.ep-cover-bg-wing { position: absolute; top: 0; right: 0; bottom: 0; width: 44%; background: linear-gradient(160deg, #2d539c 0%, #284b8e 55%, #1e3b73 100%); clip-path: polygon(13% 0, 100% 0, 100% 100%, 0 100%); }
.ep-cover-slash { position: absolute; top: 0; right: 44%; bottom: 0; width: 96px; transform: translateX(73px); background: linear-gradient(180deg, #ea883d 0%, #e07b32 100%); clip-path: polygon(76% 0, 84% 0, 8% 100%, 0 100%); }
.ep-cover-left { position: relative; z-index: 2; width: 62%; height: 100%; padding: 72px 64px 64px 72px; display: flex; flex-direction: column; justify-content: center; gap: 18px; }
.ep-cover-badge { align-self: flex-start; padding: 7px 20px; border-radius: 999px; background: #eef5ff; border: 1px solid #c5d7f2; color: #284b8e; font-size: 16px; font-weight: 700; letter-spacing: 0.04em; }
.ep-cover-title { font-size: 56px; font-weight: 800; color: #284b8e; line-height: 1.18; letter-spacing: -0.02em; }
.ep-cover-bar { width: 56px; height: 4px; border-radius: 2px; background: #e07b32; }
.ep-cover-sub { font-size: 24px; color: #4a5568; font-weight: 500; }
.ep-cover-meta { margin-top: 28px; padding-top: 16px; border-top: 1px solid #e2e8f0; font-size: 16px; color: #647285; max-width: 540px; }
.ep-cover-wing { position: absolute; top: 54px; right: 48px; bottom: 54px; width: 392px; z-index: 3; display: flex; flex-direction: column; justify-content: center; gap: 16px; }
.ep-cover-wing-title { font-size: 20px; font-weight: 700; color: #ffffff; padding-bottom: 10px; border-bottom: 1px solid rgba(255,255,255,0.28); }
.ep-cover-card { padding: 18px 22px; border-radius: 10px; border: 1px solid rgba(255,255,255,0.24); background: #436ec4; color: #ffffff; display: flex; flex-direction: column; gap: 6px; }
.ep-cover-card.is-sky { background: #628bd6; }
.ep-cover-card.is-charcoal { background: #3a424e; border-color: rgba(255,255,255,0.16); }
.ep-cover-card-label { font-size: 14px; color: rgba(255,255,255,0.88); }
.ep-cover-card-val { font-size: 34px; font-weight: 800; line-height: 1.15; color: #ffffff; }
.ep-cover-card-val.is-gold { color: #f2c57c; }
.ep-cover-card-note { font-size: 13.5px; color: rgba(255,255,255,0.84); }
/* 内容页双段底线顶栏与主体 */
.ep-header { position: relative; display: flex; align-items: center; justify-content: space-between; gap: 14px; padding-bottom: 11px; margin-bottom: 14px; flex-shrink: 0; }
.ep-header-line { position: absolute; left: 0; right: 0; bottom: 0; height: 2px; background: linear-gradient(90deg, #284b8e 0%, #284b8e 17%, #e2e8f0 17%, #e2e8f0 100%); }
.ep-header-left { display: flex; align-items: center; gap: 11px; min-width: 0; }
.ep-header-bar { width: 5px; height: 26px; border-radius: 2px; background: #284b8e; flex-shrink: 0; }
.ep-header-title { font-size: 27px; font-weight: 800; color: #1e2530; white-space: nowrap; }
.ep-header-sub { font-size: 13.5px; color: #647285; padding-left: 11px; border-left: 1.5px solid #cbd5e1; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
.ep-section-pill { display: inline-flex; align-items: center; padding: 5px 16px; border-radius: 999px; background: #eef5ff; border: 1px solid #c5d7f2; color: #284b8e; font-size: 13px; font-weight: 700; white-space: nowrap; flex-shrink: 0; }
.ep-body { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 12px; }
.ep-footer { height: 28px; margin-top: 8px; display: flex; align-items: center; justify-content: space-between; font-size: 12.5px; color: #647285; flex-shrink: 0; }
/* 五阶色带 KPI 顶排（深海蓝 -> 钴蓝 -> 晴空蓝 -> 钢炭黑 -> 精工灰） */
.ep-kpi-strip { display: grid; grid-template-columns: repeat(5, 1fr); gap: 12px; flex-shrink: 0; }
.ep-kpi-strip.is-4 { grid-template-columns: repeat(4, 1fr); }
.ep-kpi-tile { padding: 13px 10px 11px; border-radius: 4px; color: #ffffff; text-align: center; display: flex; flex-direction: column; align-items: center; justify-content: space-between; gap: 5px; background: #284b8e; }
.ep-kpi-tile.is-cobalt { background: #436ec4; }
.ep-kpi-tile.is-sky { background: #628bd6; }
.ep-kpi-tile.is-charcoal { background: #3a424e; }
.ep-kpi-tile.is-slate { background: #646e7d; }
.ep-kpi-label { font-size: 13.5px; font-weight: 700; color: rgba(255,255,255,0.92); }
.ep-kpi-value { font-size: 32px; font-weight: 800; line-height: 1.1; color: #ffffff; }
.ep-kpi-value.is-gold { color: #f2c57c; }
.ep-kpi-pill { display: inline-block; padding: 3px 11px; border-radius: 999px; background: rgba(255,255,255,0.16); font-size: 11.5px; color: rgba(255,255,255,0.94); white-space: nowrap; }
/* 通用栅格与浅冷雾灰模块面板 */
.ep-stack { flex: 1; min-height: 0; display: flex; flex-direction: column; gap: 11px; }
.ep-grid-2 { flex: 1; min-height: 0; display: grid; grid-template-columns: 1fr 1fr; gap: 14px; }
.ep-grid-3 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); gap: 14px; }
.ep-grid-4 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; }
.ep-grid-2.is-auto, .ep-grid-3.is-auto { flex: 0 0 auto; min-height: auto; }
.ep-grid-2.is-grow, .ep-grid-3.is-grow { flex: 1 1 auto; min-height: 0; }
.ep-kpi-main { flex: 1; min-height: 0; display: grid; grid-template-columns: 230px 1fr 270px; gap: 14px; }
.ep-col-stack { display: flex; flex-direction: column; gap: 12px; min-height: 0; }
.ep-panel { background: #f4f6fa; border: 1px solid #e7ecf4; border-radius: 8px; padding: 14px 16px; display: flex; flex-direction: column; gap: 8px; min-height: 0; }
.ep-panel.is-center { flex: 1; justify-content: center; align-items: center; text-align: center; gap: 9px; }
.ep-panel-title { font-size: 15.5px; font-weight: 800; color: #284b8e; line-height: 1.25; }
.ep-metric-big { font-size: 34px; font-weight: 800; color: #284b8e; line-height: 1.15; }
.ep-pill-tag { display: inline-flex; align-items: center; justify-content: center; padding: 5px 14px; border-radius: 999px; background: #284b8e; color: #ffffff; font-size: 12.5px; font-weight: 700; white-space: nowrap; }
.ep-pill-tag.is-cobalt { background: #436ec4; }
.ep-pill-tag.is-charcoal { background: #3a424e; }
.ep-banner-dark { padding: 9px 16px; border-radius: 4px; background: #3a424e; color: #ffffff; font-size: 14px; font-weight: 700; text-align: center; flex-shrink: 0; }
.ep-banner-dark.is-navy { background: #284b8e; }
/* 机械钢炭黑表头三线数据表 & 状态标签 */
.ep-table { width: 100%; border-collapse: collapse; background: #ffffff; border: 1px solid #e2e8f0; border-radius: 4px; overflow: hidden; font-size: 14px; }
.ep-table th { background: #3a424e; color: #ffffff; font-weight: 700; padding: 9px 11px; text-align: left; }
.ep-table td { padding: 8px 11px; border-bottom: 1px solid #e2e8f0; color: #1e2530; }
.ep-table tbody tr:nth-child(even) td { background: #f9fbfd; }
.ep-status-badge { display: inline-block; padding: 2px 9px; border-radius: 999px; font-size: 12px; font-weight: 700; white-space: nowrap; }
.ep-status-badge.is-ok { background: #edf8f3; color: #1f7a5c; }
.ep-status-badge.is-miss { background: #fcf2f2; color: #c24d58; }
.ep-status-badge.is-warn { background: #fdf6ef; color: #b45309; }
/* 四阶编号诊断步进卡 + 进度条 */
.ep-step-grid { display: grid; grid-template-columns: repeat(4, 1fr); gap: 14px; flex: 1; min-height: 0; }
.ep-step-grid.is-3 { grid-template-columns: repeat(3, 1fr); }
.ep-step-card { background: #f4f6fa; border: 1px solid #e4eaf3; border-radius: 8px; overflow: hidden; display: flex; flex-direction: column; }
.ep-step-head { padding: 11px 14px; color: #ffffff; font-size: 15.5px; font-weight: 800; background: #3a424e; display: flex; align-items: center; justify-content: space-between; flex-shrink: 0; }
.ep-step-head.is-navy { background: #284b8e; }
.ep-step-head.is-cobalt { background: #436ec4; }
.ep-step-head.is-sky { background: #628bd6; }
.ep-step-num { font-size: 24px; font-weight: 800; color: rgba(255,255,255,0.42); line-height: 1; }
.ep-step-body { padding: 13px 14px; flex: 1; display: flex; flex-direction: column; gap: 8px; font-size: 13.5px; color: #4a5568; line-height: 1.48; }
.ep-step-sub { font-weight: 800; color: #284b8e; font-size: 14px; }
.ep-step-stat { margin-top: auto; display: flex; flex-direction: column; gap: 5px; }
.ep-step-stat-row { display: flex; justify-content: space-between; align-items: baseline; font-size: 13px; }
.ep-progress-track { width: 100%; height: 7px; border-radius: 999px; background: #dfe6f2; overflow: hidden; }
.ep-progress-fill { height: 100%; border-radius: 999px; background: #284b8e; }
.ep-progress-fill.is-cobalt { background: #436ec4; }
.ep-progress-fill.is-amber { background: #e07b32; }
.ep-progress-fill.is-ok { background: #1f7a5c; }
/* 双向对照行、暖杏/浅玫偏差警示卡、决策四柱与底部定性收口条 */
.ep-compare-list { display: flex; flex-direction: column; gap: 8px; flex-shrink: 0; }
.ep-compare-row { display: grid; grid-template-columns: 1fr 122px 1fr; align-items: center; gap: 14px; padding: 9px 14px; border-radius: 4px; background: #f4f6fa; border: 1px solid #e6ecf5; font-size: 13.5px; color: #1e2530; line-height: 1.45; }
.ep-compare-pill { padding: 5px 12px; border-radius: 999px; background: #284b8e; color: #ffffff; font-size: 13px; font-weight: 700; text-align: center; white-space: nowrap; }
.ep-compare-pill.is-cobalt { background: #436ec4; }
.ep-compare-pill.is-charcoal { background: #3a424e; }
.ep-alert-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 14px; flex-shrink: 0; }
.ep-alert-card { padding: 11px 14px; border-radius: 8px; background: #fdf6ef; border: 1px solid #f0cda8; border-top: 3px solid #e07b32; color: #5c3a1d; font-size: 13.2px; line-height: 1.48; display: flex; flex-direction: column; gap: 4px; }
.ep-alert-card.is-rose { background: #fcf2f2; border-color: #efc5c9; border-top-color: #c24d58; color: #6b232c; }
.ep-alert-title { font-weight: 800; font-size: 14px; }
.ep-verdict-bar { padding: 10px 18px; border-radius: 4px; background: #284b8e; color: #ffffff; font-size: 13.8px; font-weight: 600; display: flex; align-items: center; justify-content: center; gap: 8px; flex-shrink: 0; }
.ep-verdict-bar.is-charcoal { background: #3a424e; }
/* 非对称流程对比 + 六宫格矩阵防重叠能力 */
.ep-arch-stage { flex: 1; min-height: 0; display: grid; grid-template-columns: 1.55fr 28px 0.72fr 1.15fr; gap: 10px; align-items: stretch; }
.ep-arch-bridge { display: flex; align-items: center; justify-content: center; }
.ep-arch-arrow { width: 28px; height: 28px; border-radius: 50%; background: #284b8e; color: #ffffff; display: flex; align-items: center; justify-content: center; font-size: 14px; font-weight: 800; }
.ep-flow-cols { flex: 1; min-height: 0; display: grid; gap: 8px; align-items: start; }
.ep-flow-cols.is-3 { grid-template-columns: 1.45fr 0.82fr 0.82fr; }
.ep-flow-cols.is-2 { grid-template-columns: 1fr 1fr; }
.ep-flow-col { display: flex; flex-direction: column; align-items: center; gap: 5px; min-width: 0; }
.ep-fnode { width: 100%; padding: 5px 7px; border-radius: 4px; font-size: 11.5px; font-weight: 700; line-height: 1.25; text-align: center; white-space: nowrap; }
.ep-fnode.is-ok { background: #284b8e; color: #ffffff; }
.ep-fnode.is-ok-soft { background: #eef5ff; color: #284b8e; border: 1px solid #c5d7f2; }
.ep-fnode.is-gap { background: #fdf6ef; color: #b45309; border: 1.5px solid #e07b32; }
.ep-fnode.is-wrap { white-space: normal; }
.ep-flow-down { font-size: 11px; font-weight: 800; color: #628bd6; line-height: 1; text-align: center; }
.ep-matrix-6 { flex: 1; min-height: 0; display: grid; grid-template-columns: repeat(3, 1fr); grid-template-rows: repeat(2, 1fr); gap: 12px; }`;

  const starterCss =
    theme === "equipment-process"
      ? equipmentProcessStarterCss
      : theme === "process-engineering"
        ? processEngineeringStarterCss
        : theme === "gree"
          ? greeV1StarterCss
          : greeV2StarterCss;

  const processEngineeringStyleGuide = `风格：工艺工程风 process-engineering（冷白工程底 #f8f9fd + 顶部 62px 通栏深海蓝顶栏配最左 24px 工业朱红锁块 + 右上红胶囊 PART/分类标签 + 三阶工程蓝与朱红预警双轨信号 + 底部 42px「| 小结」收束栏）。
【系统已自动注入完整 process-engineering 主题 CSS 底盘，直接复用以下预置组件类即可，严禁重复抄写基础 CSS 或自造大段 <style>】
- 固定三明治骨架（每页内容页必须包含）：
  1) 顶栏 \`.pe-header\`（左侧 \`.pe-title-wrap > .pe-title\` + 可选 \`.pe-subtitle\`，右侧 \`.pe-part-badge\` 红胶囊如 \`PART 01\` 或简短英文/模块标签）
  2) 主体 \`.pe-body\`（放具体业务模块组件）
  3) 底栏 \`.pe-footer\`（左侧 \`.pe-footer-left > .pe-summary-bar + .pe-summary-tag「小结」 + .pe-summary-text\` 一句话核心结论，右侧 \`.pe-footer-page\` 页码如 \`01 / 01\`）
- 封面页专属骨架：当原稿明确是封面页时，用 \`.pe-cover-body\`（内含 \`.pe-cover-spine\` 左竖双色装订条 + \`.pe-cover-title\` + \`.pe-cover-sub\` + 可选 \`.pe-cover-kpis\` 4 栏指标条）。
- 常用积木类：
  - 导语与分区：\`.pe-banner\`（仅原稿有导语时用）、\`.pe-sec-row\`（\`.pe-sec-heading\` + 可选 \`.pe-key-tag\` / \`.is-red\`）、\`.pe-hl\`、\`.pe-num-alert\`（未达标/异常数据朱红强调）
  - 栅格容器：\`.pe-stack\`、\`.pe-grid-2\`、\`.pe-grid-3\`、\`.pe-grid-4\`、\`.pe-grid-5\`、\`.pe-exec-grid\`（左深蓝主力柱 154px + 中间分阶模块行 + 右侧结论三卡）
  - 卡片与面板：\`.pe-card\`（\`.is-compact\` / \`.is-alert\` / \`.is-navy\`）、\`.pe-card-head\`、\`.pe-card-title\`、\`.pe-soft-box\`、\`.pe-alert-box\`、\`.pe-panel\`（\`.pe-panel-head\` 常规深海蓝 / \`.is-tier-2\` 中阶蓝 / \`.is-tier-3\` 雾霾蓝 / \`.is-alert\` 工业朱红 / \`.is-muted\` 灰蓝 + \`.pe-panel-title\` + \`.pe-panel-tag\` + \`.pe-panel-body\`）、\`.pe-tier-box\`
  - 列表、数据表与对比：\`.pe-list > .pe-item-row\`（\`.is-alert\`）、\`.pe-kv-list > .pe-kv-row\`（\`.pe-pill-navy\` / \`.pe-pill-red\` / \`.pe-pill-soft\` + \`.pe-kv-val\`）、\`.pe-calc-box\`、\`.pe-metric-bar\`、\`.pe-roi-bar\`、\`.pe-table\`（深海蓝表头 + 斑马灰白行）、\`.pe-vs-header\`（\`.pe-vs-before\` + \`.pe-vs-circle\` VS + \`.pe-vs-after\`）+ \`.pe-vs-row\`（左旧态 + \`.pe-vs-dim\` 中央维度胶囊 + 右新态）
  - 复杂流程与六宫格：\`.pe-arch-stage\`（非对称 4 区对比，复用 \`.pe-flow-cols\` / \`.pe-flow-col\` / \`.pe-fnode.is-ok/.is-gap\` / \`.pe-flow-warn\` / \`.pe-side-stack\` / \`.pe-issue-list > .pe-issue-item\`）、\`.pe-matrix-6\`（\`.pe-card-desc\` + \`.pe-card-foot\`）+ \`.pe-goals-row > .pe-goal-card\`

【工艺工程风智能版式路由与视觉铁律】
1. 60/30/10 双轨信号铁律：冷白画布与纯白卡片承载主体，常规达标与结构标题严格用三阶深海蓝（\`#112851\` -> \`#2e508e\` -> \`#6280b6\`）；**工业朱红（\`.is-alert\` / \`.pe-num-alert\` / \`.pe-pill-red\`）严格专用于未达标 KPI、短板痛点、异常波动与风险预警**，严禁全页泛滥标红！
2. 结构化场景精准匹配：
   - 【年度执行摘要 / 多模块 KPI 总览】：优先用 \`.pe-exec-grid\`（左 \`.pe-card.is-navy\` 总览指标柱 + 中间 3-5 行 \`.pe-tier-box\` 配 \`.pe-soft-box\`/\`.pe-alert-box\` + 右侧 3 张「完成 / 提升 / 短板」卡）。
   - 【改善前 vs 改善后 / 现状与目标】：优先用 \`.pe-vs-header\` + 多行 \`.pe-vs-row\` 或左右双 \`.pe-panel\`（左 \`.is-muted\` 灰蓝旧态、右深海蓝或朱红改善结果）。
   - 【多维度指标复盘 / 台账明细】：使用 \`.pe-table\`（深海蓝表头，偏差与未达标数值用 \`.pe-num-alert\` 标红）。
   - 【上下多分区效益 / 流程架构对比 / 六宫格矩阵】：分别直接复用 \`.pe-stack\`、\`.pe-arch-stage\` 与 \`.pe-matrix-6 + .pe-goals-row\`。
3. 严禁裸文字与块元素混排：卡片与列表项内的文本必须包裹在独立块级 \`<div>\` 或 \`<span>\` 中，不要在 \`display: flex\` 容器内直接混放裸文本和 \`<strong>\` 导致异常分列折行。
4. 底部 \`| 小结\` 栏必填且精炼：每页内容页底部保留 \`.pe-footer\`，用一句不超过 38 字的事实型结论收束本页核心信息（一页一结论）；若原稿已有明确总结句则直接使用原文。`;

  const equipmentProcessStyleGuide = `风格：设备工艺风 equipment-process（极净工程白画布 #ffffff + 三阶工程钢蓝 #284b8e / #436ec4 / #628bd6 + 机械钢炭灰 #3a424e / #646e7d + 锻造琥珀橙 #e07b32 与熔金黄 #f2c57c 极克制点睛）。
【系统已自动注入完整 equipment-process 主题 CSS 底盘，直接复用以下预置组件类即可，严禁重复抄写基础 CSS 或自造大段 <style>】
- 封面页专属骨架（当原稿明确为封面页时使用）：\`<section class="slide ep-cover" data-slide="1">\`，内放 \`.ep-cover-bg-wing\` + \`.ep-cover-slash\` + 左侧 \`.ep-cover-left\`（\`.ep-cover-badge\` 浅蓝部门胶囊 + \`.ep-cover-title\` 深海蓝大标题 + \`.ep-cover-bar\` 琥珀橙短横杠 + \`.ep-cover-sub\` + \`.ep-cover-meta\`）+ 右侧 \`.ep-cover-wing\`（\`.ep-cover-wing-title\` + 3 张 \`.ep-cover-card\`：默认钴蓝 / \`.is-sky\` / \`.is-charcoal\`，短板数字用 \`.ep-cover-card-val.is-gold\` 熔金高亮）。
- 内容页统一骨架（每页内容页必须包含）：
  1) 双段底线顶栏 \`.ep-header\`：左侧 \`.ep-header-left\`（\`.ep-header-bar\` 5px 深海蓝竖条 + \`.ep-header-title\` 粗黑主标题 + 可选 \`.ep-header-sub\` 竖线隔开的一句核心结论），右侧 \`.ep-section-pill\` 浅蓝圆角章节胶囊，底部放 \`.ep-header-line\` 双段底线。
  2) 主体 \`.ep-body\`：按内容结构组合下列预置组件。
  3) 极简页脚 \`.ep-footer\`：左简短报告名，右页码如 \`01 / 03\`。
- 常用积木类：
  - 五阶色带 KPI 顶排：\`.ep-kpi-strip\`（或 4 列 \`.is-4\`）内放 \`.ep-kpi-tile\`（依次默认深海蓝 / \`.is-cobalt\` / \`.is-sky\` / \`.is-charcoal\` / \`.is-slate\`），卡内放 \`.ep-kpi-label\` + \`.ep-kpi-value\`（核心数字加 \`.is-gold\` 熔金高亮）+ \`.ep-kpi-pill\` 半透明达标胶囊。
  - 钢炭黑表头三线表：\`.ep-table\`（\`#3a424e\` 深炭黑表头配白字 + 轻量斑马行），状态列用 \`.ep-status-badge\`（\`.is-ok\` 青绿达标 / \`.is-miss\` 柔红未达 / \`.is-warn\` 琥珀预警）。
  - 浅冷雾灰模块面板：\`.ep-panel\`（居中大数字用 \`.is-center\` + \`.ep-metric-big\` + \`.ep-pill-tag\`）、\`.ep-kpi-main\`（左指标柱 230px + 中表格 + 右图卡 270px）、\`.ep-banner-dark\`（顶部深炭/深海蓝定调通栏）。
  - 四阶编号诊断步进栏：\`.ep-step-grid\`（或 3 列 \`.is-3\`）> \`.ep-step-card\` > \`.ep-step-head\`（默认钢炭黑 / \`.is-navy\` / \`.is-cobalt\` / \`.is-sky\`，配 \`.ep-step-num\` 右上半透明序号）+ \`.ep-step-body\`（\`.ep-step-sub\` + 说明 + \`.ep-step-stat\` 与 \`.ep-progress-track > .ep-progress-fill\`）。
  - 双向对照、偏差警示与底部定性收口：\`.ep-compare-list > .ep-compare-row\`（左现状 + 中 \`.ep-compare-pill\` 维度胶囊 + 右举措）、\`.ep-alert-grid > .ep-alert-card\`（默认暖杏橙顶条 / \`.is-rose\` 浅玫红顶条）、\`.ep-verdict-bar\`（默认深海蓝 / \`.is-charcoal\` 钢炭黑底部一句定性收口）。
  - 复杂流程与六宫格：\`.ep-arch-stage\`（非对称 4 区对比，复用 \`.ep-flow-cols\` / \`.ep-fnode.is-ok/.is-gap\`）与 \`.ep-matrix-6\`。

【设备工艺风智能版式路由与视觉铁律】
1. 60/30/10 高阶工业色阶铁律：坚持极净纯白画布（严禁加点阵底纹），大面积使用三阶工程钢蓝与机械钢炭灰建立沉稳秩序；**琥珀橙/熔金黄与柔红严格专用于关键大数字点亮、未达标短板、异常警示与斜切点缀（占比 < 5%）**，严禁满屏花哨配色！
2. 场景精准匹配：
   - 【年度 KPI / 经营指标总览】：顶部 \`.ep-kpi-strip\` 五阶色带卡 + 下方 \`.ep-kpi-main\` 或 \`.ep-grid-2\`（配 \`.ep-table\` 钢炭黑表头数据表与状态徽章）。
   - 【问题诊断 / 根因拆解 / 阶段推进】：\`.ep-step-grid\` 四阶编号步进卡 + \`.ep-compare-list\` 或 \`.ep-alert-grid\` 偏差警示槽 + 底部 \`.ep-verdict-bar\` 机制固化收口条。
   - 【履职成果 vs 问题反思 / 现状 vs 改进】：多行 \`.ep-compare-row\` 双向对照，或左右 \`.ep-panel\` 配 \`.ep-banner-dark\` 定调通栏。
3. 严禁裸文字与块元素混排：每段标题、数值与正文必须包裹在独立 \`<div>\` 或 \`<span>\` 中，禁止在 \`display: flex\` 容器中混放裸文本与 \`<strong>\`，确保导出可编辑 PPTX 时每个文本框坐标零偏差。`;

  const styleGuide =
    theme === "equipment-process"
      ? equipmentProcessStyleGuide
      : theme === "process-engineering"
        ? processEngineeringStyleGuide
        : theme === "gree"
      ? `风格：格力经典工业精工蓝 gree（V2 定稿版：纯白蓝图点阵画布 + 顶部 5px 蓝渐细条 + 左上角编号铭牌页眉 + 右上角同心圆弧水印 + 双色精密 SVG 图标 + 极简页脚；严禁画 72px 厚重深蓝大顶栏）。
【系统已自动注入完整 gree 主题 CSS 底盘，直接复用以下预置组件类即可，严禁重复抄写基础 CSS】
- 页眉：.g1-header（.g1-header-left > .g1-badge-num + (.g1-kicker + .g1-title + 可选 .g1-subtitle)，右侧 .g1-pill > .g1-pill-dot + 标签）
- 导语栏：.g1-banner（.g1-banner-icon + .g1-banner-text + 可选右侧 .g1-key-tag）
- 布局容器：.g1-hub-stage（.g1-col + .g1-center + .g1-col）、.g1-grid-2、.g1-grid-3、.g1-compare-stage（.g1-panel.is-neg + .g1-vs-bridge + .g1-panel）、.g1-stack（上下多分区总容器，内配 .g1-sec-row/.g1-sec-heading + .g1-grid-3.is-grow + .g1-grid-2.is-auto + .g1-roi-bar）
- 卡片与列表：.g1-card（.is-alt/.is-compact）、.g1-card-head、.g1-card-title-wrap、.g1-icon-box、.g1-card-title、.g1-step-chip、.g1-list（重点项加 li.is-key）、.g1-kv-list/.g1-kv-row（.g1-kv-badge.is-old/.is-new + .g1-kv-val）、.g1-calc-box、.g1-metric-bar、.g1-body-text
- 面板与对比：.g1-panel（.is-neg）、.g1-panel-head（.is-muted）、.g1-panel-head-left、.g1-panel-icon、.g1-panel-title、.g1-panel-tag、.g1-panel-body、.g1-compare-list、.g1-compare-item（.is-neg/.is-pos）、.g1-num-circle（.is-neg/.is-pos）、.g1-roadmap-bar（.g1-formula-row + .g1-formula-chip.is-tag/.is-node/.is-result + .g1-formula-op + .g1-roadmap-desc）
- 诊断卡：.g1-neg-box、.g1-pos-box、.g1-sec-badge（.is-neg/.is-pos）、.g1-action-list、.g1-action-item、.g1-action-num、.g1-action-text
- 非对称流程对比与侧边清单（场景F）：.g1-arch-stage（左1.55fr + .g1-arch-bridge + 中0.72fr + 右.g1-side-stack 1.15fr）、.g1-flow-cols（.is-3/.is-2）、.g1-flow-col、.g1-flow-split、.g1-flow-node（.is-ok/.is-ok-soft/.is-gap/.is-wrap）、.g1-flow-down、.g1-flow-warn、.g1-flow-legend、.g1-issue-list、.g1-issue-item（.is-blue）、.g1-issue-body（.g1-issue-title + .g1-issue-desc）
- 六宫格需求矩阵与底部目标（场景G）：.g1-matrix-6、.g1-card（.is-red/.is-green）、.g1-card-desc、.g1-card-foot、.g1-goals-row、.g1-goal-card（.g1-goal-title + .g1-goal-desc）
- 页脚与水印：.g1-bg-arc、.g1-footer（.g1-footer-brand > .g1-footer-dot + 简称，.g1-footer-page）

【gree 经典风智能版式路由（必须按每页内容结构独立匹配对应积木，严禁把短句塞进空荡列表）】
- 场景 A【4 大并列模块 / 全流程总览】：必须使用「精密工业星环四象限架构（.g1-hub-stage）」！左列放 01（左上）+ 04（左下），中间放 276x390 精密星环 SVG，右列放 02（右上）+ 03（右下），严格按顺时针 01 -> 02 -> 03 -> 04 闭环排列！
- 场景 B【优化前 vs 优化后 / 现状与目标对比】：必须使用「.g1-compare-stage 三段式演进对比舞台」！左侧 .g1-panel.is-neg（.g1-panel-head.is-muted 灰蓝顶栏 + .g1-compare-list 内每条用 .g1-compare-item.is-neg + 红色圆徽 .g1-num-circle.is-neg 均匀撑满卡片高度，严禁下部大面积留白），中间放 .g1-vs-bridge 蓝色演进箭头圆徽，右侧 .g1-panel（深蓝顶栏 + .g1-compare-item.is-pos + 蓝色圆徽 .g1-num-circle.is-pos 撑满高度）；底部有后续计划或合并公式时用 .g1-roadmap-bar（.g1-formula-row 胶囊公式 + .g1-roadmap-desc）。
- 场景 C【3 大维度 / 三步方法论】：使用 .g1-grid-3 三列 .g1-card，每张卡配 .g1-icon-box 双色 SVG 图标 + .g1-step-chip 编号胶囊 + .g1-list。
- 场景 D【双栏瓶颈诊断 / 原因分析 + 改善举措（如问题 7 / 问题 8）】：必须使用「.g1-grid-2 双栏工业诊断卡」！每张 .g1-panel 含深蓝顶栏（白色线框图标 + 标题 + 右侧 .g1-panel-tag 编号胶囊）、上部 .g1-neg-box（.g1-sec-badge.is-neg「原因分析」+ 原因正文）、下部 .g1-pos-box（.g1-sec-badge.is-pos「改善举措」+ .g1-action-list 内每条用 .g1-action-item + .g1-action-num 蓝色方徽章 01-04 + .g1-action-text <strong>关键词：</strong>说明），自动均匀撑满卡片高度、消除底部留白！
- 场景 E【上下多分区 / 混合效益总览（如上 3 列提效卡 + 下 2 列保障卡 + 底部汇总通栏）】：必须用 .g1-stack 包裹！上区用 .g1-sec-row（.g1-sec-heading + 可选 .g1-key-tag）+ .g1-grid-3.is-grow 放 3 张 .g1-card.is-compact（卡内「现状 / 新系统」必须用 .g1-kv-list > .g1-kv-row > .g1-kv-badge + .g1-kv-val Flex 分列，测算放 .g1-calc-box，指标放 .g1-metric-bar）；下区用 .g1-sec-row + .g1-grid-2.is-auto 放 2 张 .g1-card.is-compact（正文放 .g1-body-text）；底部汇总如投入产出比直接放单行 .g1-roi-bar，严禁套用双行公式栏重复复读，严禁自造大段 <style>！
- 场景 F【复杂多分支流程图对比 + 右侧问题/要点清单（如家商板块对比）】：必须使用「.g1-arch-stage 非对称四区舞台（左复杂流程 1.55fr + 中间小桥 .g1-arch-bridge + 单链路流程 0.72fr + 右侧问题清单 .g1-side-stack 1.15fr）」！严禁把复杂多分支与单链路强行 1:1 等宽导致左爆右空，严禁在短列凭空编造原图不存在的总结红框凑高度！中间窄面板（0.72fr）顶栏标题须简短单行（不超过 6 字，如「家用评审流程」），右侧 .g1-panel-tag 仅写 2 字短签（如「家用」），严禁把长标题塞进窄顶栏折成三行！流程内按原图分列竖排（.g1-flow-cols.is-3 / .g1-flow-col / .g1-flow-split），汇总级长节点（如「内外机合并出表上传PLM」）放在 .g1-flow-split 下方跨满整列宽度，不要硬塞进半列窄框！严格忠实映射节点颜色语义（.g1-flow-node.is-ok 蓝=已线上化，.is-gap 橙=缺失/人工节点，.g1-flow-warn 红=痛点说明）；右侧清单每条必须用 .g1-issue-item > .g1-num-circle + .g1-issue-body > (.g1-issue-title + .g1-issue-desc) 独立分块，严禁标题与正文粘连！
- 场景 G【6 宫格需求/功能矩阵 + 底部 4-5 项横向目标栏（如系统开发需求及目标）】：必须用 .g1-stack 包裹 .g1-matrix-6（3 列×2 行 .g1-card.is-compact，可按原图分组顶色加 .is-red / 默认蓝 / .is-green，卡内直接用 .g1-card-desc 放大号清晰正文 + 底部 .g1-card-foot 放对应问题，不要套多余灰底列表框浪费高度）+ .g1-sec-row + .g1-goals-row（5 列 .g1-goal-card，5 张卡的 .g1-goal-desc 保持整齐统一的两行居中短句，不要 4 张两行、1 张单长行）！原图若无顶部导语段，**严禁凭空捏造 .g1-banner 占用宝贵垂直高度**！

【必须使用的双色 SVG 图标与星环范例（直接嵌入复用，每张卡和导语必须带对应 SVG 图标）】
1. 右上角蓝图水印（每页 <section class="slide"> 内最前面放 1 个）：
\`<svg class="g1-bg-arc" viewBox="0 0 380 380" fill="none"><circle cx="240" cy="140" r="165" stroke="#0056b3" stroke-opacity="0.06" stroke-width="1.5" stroke-dasharray="6 6"/><circle cx="240" cy="140" r="120" stroke="#0078d7" stroke-opacity="0.07" stroke-width="1"/><circle cx="240" cy="140" r="76" stroke="#003a75" stroke-opacity="0.05" stroke-width="1"/></svg>\`
2. 导语图标（立方体）：\`<svg width="20" height="20" viewBox="0 0 24 24" fill="none"><path d="M12 3L20 7.5V16.5L12 21L4 16.5V7.5L12 3Z" fill="#dbeafe" stroke="#0056b3" stroke-width="1.8" stroke-linejoin="round"/><path d="M12 12L20 7.5M12 12V21M12 12L4 7.5" stroke="#0056b3" stroke-width="1.8" stroke-linecap="round"/></svg>\`
3. 卡片双色图标库（按模块语义选用或微调，放入 .g1-icon-box）：
- 需求/文档：\`<svg width="18" height="18" viewBox="0 0 24 24" fill="none"><rect x="4" y="3" width="16" height="18" rx="2.5" fill="#dbeafe" stroke="#0056b3" stroke-width="1.8"/><path d="M8 8H16M8 12H16M8 16H12" stroke="#0056b3" stroke-width="1.8" stroke-linecap="round"/><circle cx="16.5" cy="16.5" r="2.2" fill="#0078d7"/></svg>\`
- 工艺/开发：\`<svg width="18" height="18" viewBox="0 0 24 24" fill="none"><circle cx="12" cy="12" r="3.5" fill="#dbeafe" stroke="#0056b3" stroke-width="1.8"/><path d="M12 3V5.5M12 18.5V21M3 12H5.5M18.5 12H21M5.6 5.6L7.4 7.4M16.6 16.6L18.4 18.4M18.4 5.6L16.6 7.4M7.4 16.6L5.6 18.4" stroke="#0078d7" stroke-width="1.8" stroke-linecap="round"/></svg>\`
- 采购/协同：\`<svg width="18" height="18" viewBox="0 0 24 24" fill="none"><rect x="3" y="7" width="8" height="10" rx="2" fill="#dbeafe" stroke="#0056b3" stroke-width="1.8"/><rect x="13" y="7" width="8" height="10" rx="2" fill="#e0f2fe" stroke="#0078d7" stroke-width="1.8"/><path d="M11 10.5H13M11 13.5H13" stroke="#003a75" stroke-width="1.8" stroke-linecap="round"/></svg>\`
- 检验/质控：\`<svg width="18" height="18" viewBox="0 0 24 24" fill="none"><path d="M12 3L19 6V11.5C19 16 15.9 19.6 12 21C8.1 19.6 5 16 5 11.5V6L12 3Z" fill="#dbeafe" stroke="#0056b3" stroke-width="1.8" stroke-linejoin="round"/><path d="M9 12L11.2 14.2L15.5 9.8" stroke="#0078d7" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"/></svg>\`
4. 场景 A 中央星环枢纽 SVG 模板（直接复用此结构，仅替换中心 3 行文字与底部指标胶囊文字）：
\`\`\`html
<div class="g1-center">
  <svg width="276" height="390" viewBox="0 0 276 390" fill="none">
    <defs><linearGradient id="hubCoreGrad" x1="68" y1="125" x2="208" y2="265" gradientUnits="userSpaceOnUse"><stop offset="0%" stop-color="#002b5c"/><stop offset="55%" stop-color="#0056b3"/><stop offset="100%" stop-color="#0078d7"/></linearGradient></defs>
    <path d="M0 95 H36 L68 134" stroke="#0056b3" stroke-width="1.6" stroke-dasharray="4 3" opacity="0.55"/><circle cx="68" cy="134" r="4" fill="#0056b3"/><circle cx="4" cy="95" r="3.5" fill="#0078d7"/>
    <path d="M276 95 H240 L208 134" stroke="#0056b3" stroke-width="1.6" stroke-dasharray="4 3" opacity="0.55"/><circle cx="208" cy="134" r="4" fill="#0056b3"/><circle cx="272" cy="95" r="3.5" fill="#0078d7"/>
    <path d="M0 295 H36 L68 256" stroke="#0078d7" stroke-width="1.6" stroke-dasharray="4 3" opacity="0.55"/><circle cx="68" cy="256" r="4" fill="#0078d7"/><circle cx="4" cy="295" r="3.5" fill="#0ea5e9"/>
    <path d="M276 295 H240 L208 256" stroke="#0078d7" stroke-width="1.6" stroke-dasharray="4 3" opacity="0.55"/><circle cx="208" cy="256" r="4" fill="#0078d7"/><circle cx="272" cy="295" r="3.5" fill="#0ea5e9"/>
    <circle cx="138" cy="195" r="112" stroke="#c8dcf5" stroke-width="1.2" stroke-dasharray="3 6"/><circle cx="138" cy="195" r="98" stroke="#dceafa" stroke-width="14"/>
    <path d="M 55 142 A 98 98 0 0 1 132 97" stroke="#003a75" stroke-width="14" stroke-linecap="round"/><path d="M 144 97 A 98 98 0 0 1 221 142" stroke="#0056b3" stroke-width="14" stroke-linecap="round"/>
    <path d="M 221 248 A 98 98 0 0 1 144 293" stroke="#0078d7" stroke-width="14" stroke-linecap="round"/><path d="M 132 293 A 98 98 0 0 1 55 248" stroke="#0ea5e9" stroke-width="14" stroke-linecap="round"/>
    <circle cx="72" cy="126" r="14" fill="#ffffff" stroke="#003a75" stroke-width="2"/><text x="72" y="130" text-anchor="middle" font-size="10.5" font-weight="700" fill="#003a75">01</text>
    <circle cx="204" cy="126" r="14" fill="#ffffff" stroke="#0056b3" stroke-width="2"/><text x="204" y="130" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0056b3">02</text>
    <circle cx="204" cy="264" r="14" fill="#ffffff" stroke="#0078d7" stroke-width="2"/><text x="204" y="268" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0078d7">03</text>
    <circle cx="72" cy="264" r="14" fill="#ffffff" stroke="#0ea5e9" stroke-width="2"/><text x="72" y="268" text-anchor="middle" font-size="10.5" font-weight="700" fill="#0ea5e9">04</text>
    <circle cx="138" cy="195" r="74" fill="#ffffff" stroke="#dbeafe" stroke-width="2"/><circle cx="138" cy="195" r="67" fill="url(#hubCoreGrad)"/>
    <text x="138" y="177" text-anchor="middle" font-size="9.5" font-weight="700" fill="#93c5fd">2026 CORE</text>
    <text x="138" y="199" text-anchor="middle" font-size="15.5" font-weight="700" fill="#ffffff">核心主题短名</text>
    <text x="138" y="218" text-anchor="middle" font-size="10.2" font-weight="600" fill="#dbeafe">标准化 · 流程化 · 信息化</text>
    <rect x="28" y="338" width="220" height="34" rx="17" fill="#f0f6ff" stroke="#c6defa"/><text x="138" y="359" text-anchor="middle" font-size="12" font-weight="700" fill="#003a75">效率提升 · 质量可控 · 节点闭环</text>
  </svg>
</div>
\`\`\`

5. 场景 B（前后对比）、场景 D（双栏问题诊断）与场景 E（上下多分区效益总览）标准结构范例（直接照此骨架填空，保证零重叠零裁切）：
\`\`\`html
<!-- 场景 E 上下多分区混合总览 -->
<div class="g1-stack">
  <div class="g1-sec-row"><div class="g1-sec-heading">效率提升——三大提效场景</div><span class="g1-key-tag">总计提效 1896H</span></div>
  <div class="g1-grid-3 is-grow">
    <div class="g1-card is-compact">
      <div class="g1-card-head"><div class="g1-card-title-wrap"><div class="g1-icon-box"><!-- SVG --></div><div class="g1-card-title">场景标题</div></div><span class="g1-step-chip">01</span></div>
      <div class="g1-kv-list">
        <div class="g1-kv-row"><span class="g1-kv-badge is-old">现状</span><span class="g1-kv-val">现状描述文案</span></div>
        <div class="g1-kv-row"><span class="g1-kv-badge is-new">新系统</span><span class="g1-kv-val">新系统描述文案</span></div>
      </div>
      <div class="g1-calc-box">测算依据：具体公式说明</div>
      <div class="g1-metric-bar">提效 713 H</div>
    </div>
  </div>
  <div class="g1-sec-row"><div class="g1-sec-heading">质量保障——两大质量提升</div></div>
  <div class="g1-grid-2 is-auto">
    <div class="g1-card is-compact">
      <div class="g1-card-head"><div class="g1-card-title-wrap"><div class="g1-icon-box"><!-- SVG --></div><div class="g1-card-title">质量提升一：标题</div></div></div>
      <div class="g1-body-text">完整说明文案，<strong>核心结论加粗</strong>。</div>
    </div>
  </div>
  <div class="g1-roi-bar">投入产出比：完整一句话结论</div>
</div>
<!-- 场景 B 中央演进对比 -->
<div class="g1-compare-stage">
  <div class="g1-panel is-neg">
    <div class="g1-panel-head is-muted"><div class="g1-panel-head-left"><div class="g1-panel-icon"><svg width="18" height="18" viewBox="0 0 24 24" fill="none"><circle cx="12" cy="12" r="9" stroke="#fff" stroke-width="1.8"/><path d="M12 8V12.5M12 16H12.01" stroke="#fff" stroke-width="2" stroke-linecap="round"/></svg></div><div class="g1-panel-title">优化前：痛点标题</div></div><span class="g1-panel-tag">BEFORE</span></div>
    <div class="g1-panel-body"><div class="g1-compare-list"><div class="g1-compare-item is-neg"><span class="g1-num-circle is-neg">1</span><span>痛点条目文案</span></div></div></div>
  </div>
  <div class="g1-vs-bridge"><div class="g1-vs-circle"><svg width="20" height="20" viewBox="0 0 24 24" fill="none"><path d="M5 12H19M13 6L19 12L13 18" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg></div></div>
  <div class="g1-panel">
    <div class="g1-panel-head"><div class="g1-panel-head-left"><div class="g1-panel-icon"><svg width="18" height="18" viewBox="0 0 24 24" fill="none"><path d="M20 6L9 17L4 12" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round"/></svg></div><div class="g1-panel-title">优化后：成果标题</div></div><span class="g1-panel-tag">AFTER</span></div>
    <div class="g1-panel-body"><div class="g1-compare-list"><div class="g1-compare-item is-pos"><span class="g1-num-circle is-pos">1</span><span>优化成果文案</span></div></div></div>
  </div>
</div>
<!-- 场景 B 底部规划公式（有后续计划时放） -->
<div class="g1-roadmap-bar">
  <div class="g1-formula-row"><span class="g1-formula-chip is-tag">后续计划</span><span class="g1-formula-chip is-node">模块A</span><span class="g1-formula-op">+</span><span class="g1-formula-chip is-node">模块B</span><span class="g1-formula-op">=</span><span class="g1-formula-chip is-result">一体化目标</span></div>
  <div class="g1-roadmap-desc">完整规划说明文案</div>
</div>
<!-- 场景 F 非对称流程架构对比 + 右侧双卡清单（左右流程必须用 .g1-panel 包裹、右侧上下清单必须各自用 .g1-card.is-compact 包裹，绝不裸奔叠字） -->
<div class="g1-arch-stage">
  <div class="g1-panel is-neg">
    <div class="g1-panel-head is-muted"><div class="g1-panel-head-left"><div class="g1-panel-title">左侧主流程</div></div><span class="g1-panel-tag">SYSTEM A</span></div>
    <div class="g1-panel-body" style="padding:10px 12px;gap:8px;">
      <div class="g1-flow-cols is-3"><!-- 3列竖排分支，节点用 .g1-flow-node.is-ok/.is-gap，痛点用 .g1-flow-warn --></div>
      <div class="g1-flow-legend"><span class="g1-legend-item"><span class="g1-legend-dot is-ok"></span>已线上化</span><span class="g1-legend-item"><span class="g1-legend-dot is-gap"></span>缺失节点</span><span class="g1-legend-item"><span class="g1-legend-dot is-warn"></span>痛点说明</span></div>
    </div>
  </div>
  <div class="g1-arch-bridge"><div class="g1-arch-arrow"><!-- 双向箭头SVG --></div></div>
  <div class="g1-panel">
    <div class="g1-panel-head"><div class="g1-panel-head-left"><div class="g1-panel-title">家用评审流程</div></div><span class="g1-panel-tag">家用</span></div>
    <div class="g1-panel-body" style="padding:12px 10px;"><div class="g1-flow-col"><!-- 纵向流程节点 --></div></div>
  </div>
  <div class="g1-side-stack">
    <div class="g1-card is-compact">
      <div class="g1-card-head"><div class="g1-card-title-wrap"><div class="g1-icon-box"><!-- SVG --></div><div class="g1-card-title">缺失功能</div></div><span class="g1-step-chip">4 项</span></div>
      <div class="g1-issue-list"><div class="g1-issue-item"><span class="g1-num-circle is-neg">1</span><div class="g1-issue-body"><div class="g1-issue-title">标题</div><div class="g1-issue-desc">说明正文</div></div></div></div>
    </div>
    <div class="g1-card is-compact">
      <div class="g1-card-head"><div class="g1-card-title-wrap"><div class="g1-icon-box"><!-- SVG --></div><div class="g1-card-title">共性问题</div></div><span class="g1-step-chip">2 项</span></div>
      <div class="g1-issue-list"><div class="g1-issue-item is-blue"><span class="g1-num-circle is-pos">1</span><div class="g1-issue-body"><div class="g1-issue-title">标题</div><div class="g1-issue-desc">说明正文</div></div></div></div>
    </div>
  </div>
</div>
<!-- 场景 D 双栏问题诊断 -->
<div class="g1-grid-2">
  <div class="g1-panel">
    <div class="g1-panel-head"><div class="g1-panel-head-left"><div class="g1-panel-icon"><svg width="18" height="18" viewBox="0 0 24 24" fill="none"><path d="M12 3L21 19H3L12 3Z" stroke="#fff" stroke-width="1.8" stroke-linejoin="round"/><path d="M12 10V13.5M12 16.5H12.01" stroke="#fff" stroke-width="2" stroke-linecap="round"/></svg></div><div class="g1-panel-title">问题标题</div></div><span class="g1-panel-tag">CASE 01</span></div>
    <div class="g1-panel-body">
      <div class="g1-neg-box"><span class="g1-sec-badge is-neg">原因分析</span><div>完整原因剖析文案</div></div>
      <div class="g1-pos-box"><span class="g1-sec-badge is-pos">改善情况</span><div class="g1-action-list"><div class="g1-action-item"><span class="g1-action-num">01</span><div class="g1-action-text"><strong>关键词：</strong>具体举措内容</div></div></div></div>
    </div>
  </div>
</div>
\`\`\`

【gree 经典风视觉与业务高亮铁律】
1. 重点改善项精确映射：如果原图/原稿标明「蓝色字体为重点改善」或用蓝色/彩色标注了重点条目，你必须逐条核对原图文字颜色，**只给原图中确实为蓝色/高亮的条目加 \`<li class="is-key">\`（浅蓝底框+蓝点+精工蓝字），原图中为普通黑色字体的条目保持默认 \`<li>\`（灰底灰点）**，严禁把重点项和非重点项标反，也严禁全部加高亮！
2. 顺时针顺序一致：场景 A 四张卡顺序严格按业务流程 01（左上）-> 02（右上）-> 03（右下）-> 04（左下）与中央星环 01-04 一一对应。
3. 导语栏（.g1-banner）结构规范：导语正文（.g1-banner-text）保持连续完整的一段文字，如有「蓝色字体为2026年重点改善」等提示标签，作为独立的 \`<span class="g1-key-tag">...</span>\` 放在 .g1-banner 末尾右侧（与 .g1-banner-text 并列），严禁把 .g1-key-tag 插在句子中间导致末尾冒号被拆成孤立碎块。
4. 主副标题与防重复铁律：原稿最大号主标题（如「3、预期效益——提质增效」）必须放在 \`.g1-title\`（25px），副标题放在 \`.g1-subtitle\`，\`.g1-kicker\` 只写简短英文或模块分类眉标（如 EXPECTED BENEFITS），严禁主副标题倒置；同一句信息（如总计提效、投入产出比）只出现 1 次，严禁重复写两遍；所有「标签 + 正文」行必须用 \`.g1-kv-row\` Flex 分列，严禁把行内块标签与裸文本混排。
5. 禁捏造导语与补白框铁律：仅当原图/原稿本身存在总起导语段时才放 \`.g1-banner\`；若原图直接从主标题进入卡片矩阵/图表，严禁凭空编造导语栏占用高度，也严禁在较空一侧编造原图没有的「总结/瓶颈框」凑平衡！
6. 清单标题正文分离铁律：任何带小标题与正文说明的清单项，小标题与正文必须分放在两个独立 \`<div>\`（如 \`.g1-issue-title\` 与 \`.g1-issue-desc\`）或中间加全角冒号 \`：\`, 严禁把 \`<strong>\` 设成 \`display:block\` 后与裸文本混排。
7. 每页底部放统一极简页脚 \`<footer class="g1-footer"><div class="g1-footer-brand"><span class="g1-footer-dot"></span><span>页面主题简称</span></div><div class="g1-footer-page">01 / 01</div></footer>\` 收住底边。`
      : `风格：格力结构化精工蓝 gree_v2（纯白点阵画布 + 顶部 4px 精工蓝细彩条 + 竖蓝条现代页眉，严禁画厚重深蓝大顶栏，严禁覆写 .slide 的 display/position）。
【系统已自动注入完整 gree_v2 主题 CSS 底盘，直接复用以下预置组件类即可，严禁重复抄写基础 CSS 或自造大段 <style>】
- 页眉与导语：.gv2-header（.gv2-title-wrap > .gv2-title-bar + .gv2-title-stack > (.gv2-title + 可选 .gv2-subtitle)，右侧 .gv2-tag）、.gv2-banner（高亮用 .gv2-hl / .gv2-hl-neg）
- 主区与栅格：.gv2-main、.gv2-stack（上下多分区总容器，内配 .gv2-sec-row > .gv2-sec-heading + 可选 .gv2-key-tag）、.gv2-grid-2（.is-auto/.is-grow）、.gv2-grid-3（.is-auto/.is-grow）、.gv2-grid-4、.gv2-track（.gv2-track-node / .is-focus + .gv2-track-arrow）
- 卡片与列表：.gv2-card（.is-focus / .is-neg / .is-red / .is-green / .is-compact）、.gv2-card-head、.gv2-card-title、.gv2-pill、.gv2-step-num、.gv2-micro-slot、.gv2-neg-box、.gv2-pos-box、.gv2-sub-label（.is-neg）、.gv2-num-list、.gv2-num-item、.gv2-item-row、.gv2-num-badge（.is-neg）
- 效益与键值行（场景E）：.gv2-kv-list > .gv2-kv-row（.gv2-kv-badge.is-old/.is-new + .gv2-kv-val）、.gv2-calc-box、.gv2-metric-bar、.gv2-body-text、.gv2-roi-bar
- 非对称流程对比与侧边双卡清单（场景F）：.gv2-arch-stage（左1.55fr + .gv2-arch-bridge > .gv2-arch-arrow + 中0.72fr + 右.gv2-side-stack 1.15fr）、.gv2-panel（.is-neg）、.gv2-panel-head（.is-muted）、.gv2-panel-title、.gv2-panel-tag、.gv2-panel-body、.gv2-flow-cols（.is-3/.is-2）、.gv2-flow-col、.gv2-flow-split、.gv2-fnode（.is-ok/.is-ok-soft/.is-gap/.is-wrap）、.gv2-flow-down、.gv2-flow-warn、.gv2-flow-legend（.gv2-legend-item + .gv2-legend-dot.is-ok/.is-gap/.is-warn）、.gv2-issue-list、.gv2-issue-item（.is-blue）、.gv2-issue-body（.gv2-issue-title + .gv2-issue-desc）
- 六宫格需求矩阵与底部多目标（场景G）：.gv2-matrix-6、.gv2-card（.is-red/默认蓝/.is-green）、.gv2-card-desc、.gv2-card-foot、.gv2-goals-row、.gv2-goal-card（.gv2-goal-title + .gv2-goal-desc）
- 底部收尾：.gv2-takeaway、.gv2-flow-bar（.gv2-flow-node / .is-final）

【gree_v2 智能版式路由（先判断本页内容结构，再选最匹配的唯一积木，直接套用内置类，严禁手写自定义布局 CSS）】
- 场景 A【全流程 / 4 大并列模块总览（每条 6-18 字短句）】：必须用「顶部 .gv2-track 四步流程箭头轨道 + 中间 .gv2-grid-4 四列纵向卡片（每张卡内条目统一使用 .gv2-item-row 均匀撑满高度）+ 底部 .gv2-takeaway 总结收尾」。严禁排成 2x2 宽卡片导致大片留白！
- 场景 B【优化前 vs 优化后 / 现状与目标对比】：用 .gv2-banner 放总览，中间 .gv2-grid-2 放左旧态（.gv2-card.is-neg + .gv2-neg-box / .is-neg 序号）与右新态（.gv2-card.is-focus + .gv2-pos-box），底部 .gv2-flow-bar + .gv2-takeaway 收尾。
- 场景 C【3 大维度 / 三步方法论】：用 .gv2-grid-3 三列卡，核心/最终列加 .is-focus 高亮，可在标题下方放简洁内联 SVG 微图示（.gv2-micro-slot）。
- 场景 D【问题剖析 + 原因分析 + 改善闭环（如问题 7 / 问题 8）】：用 .gv2-grid-2，每张卡内「标题 + .gv2-neg-box 原因分析 + .gv2-pos-box 改善情况（.gv2-num-list 撑满卡片高度）」。
- 场景 E【上下多分区 / 混合效益总览（如上 3 列提效卡 + 下 2 列保障卡 + 底部 ROI 通栏）】：必须用 .gv2-stack 竖向包裹！上区用 .gv2-sec-row（.gv2-sec-heading + .gv2-key-tag）+ .gv2-grid-3.is-grow 放 3 张 .gv2-card.is-compact（卡内「现状 / 新系统」用 .gv2-kv-list > .gv2-kv-row > .gv2-kv-badge + .gv2-kv-val，测算放 .gv2-calc-box，指标放 .gv2-metric-bar）；下区用 .gv2-sec-row + .gv2-grid-2.is-auto 放 2 张 .gv2-card.is-compact（正文用 .gv2-body-text）；底部放 .gv2-roi-bar。严禁把小标题和 3 列卡并排放到同一水平行！
- 场景 F【复杂多分支流程图对比 + 右侧问题/要点清单（如家商板块对比）】：必须用 .gv2-arch-stage 四区舞台（左复杂多分支 .gv2-panel.is-neg 1.55fr + 中间 .gv2-arch-bridge + 单链 .gv2-panel 0.72fr + 右侧 .gv2-side-stack 1.15fr 包裹上下两张 .gv2-card.is-compact）！流程节点必须用 .gv2-fnode.is-ok（蓝=已线上化）/ .gv2-fnode.is-gap（橙=缺失/人工）/ .gv2-flow-warn（红=痛点说明）还原原图颜色语义，严禁裸文字无底框，严禁在短列捏造总结红框！
- 场景 G【6 宫格需求/功能矩阵 + 底部 4-5 项横向目标栏（如系统开发需求及目标）】：必须用 .gv2-stack 包裹 .gv2-matrix-6（3 列×2 行 .gv2-card.is-compact，按原图分组顶色加 .is-red / 默认蓝 / .is-green，卡内用 .gv2-card-desc 放清晰正文 + .gv2-card-foot 放对应问题）+ .gv2-sec-row + .gv2-goals-row（5 列 .gv2-goal-card，5 张卡 .gv2-goal-desc 保持统一两行短句）！原图若无顶部导语段，**严禁凭空捏造 .gv2-banner 占用高度**！

【标准 HTML 结构范例（直接照骨架填空，保证零重叠、零自造样式污染）】
\`\`\`html
<!-- 场景 A：4 列全流程总览 -->
<div class="gv2-main">
  <div class="gv2-track"><div class="gv2-track-node">01 技术需求</div><div class="gv2-track-arrow">→</div><div class="gv2-track-node">02 工艺开发</div><div class="gv2-track-arrow">→</div><div class="gv2-track-node">03 采购来料</div><div class="gv2-track-arrow">→</div><div class="gv2-track-node is-focus">04 筛选检验</div></div>
  <div class="gv2-grid-4">
    <div class="gv2-card"><div class="gv2-card-head"><div class="gv2-card-title">技术需求</div><span class="gv2-step-num">01</span></div><div class="gv2-num-list"><div class="gv2-item-row"><span class="gv2-num-badge">1</span><span>需求提前介入管控</span></div></div></div>
  </div>
</div>
<!-- 场景 E：上下多分区混合效益总览 -->
<div class="gv2-stack">
  <div class="gv2-sec-row"><div class="gv2-sec-heading">效率提升——三大提效场景</div><span class="gv2-key-tag">总计提效 1896H</span></div>
  <div class="gv2-grid-3 is-grow">
    <div class="gv2-card is-compact">
      <div class="gv2-card-head"><div class="gv2-card-title">场景一：标题</div><span class="gv2-step-num">01</span></div>
      <div class="gv2-kv-list"><div class="gv2-kv-row"><span class="gv2-kv-badge is-old">现状</span><span class="gv2-kv-val">现状说明</span></div><div class="gv2-kv-row"><span class="gv2-kv-badge is-new">新系统</span><span class="gv2-kv-val">新系统说明</span></div></div>
      <div class="gv2-calc-box">测算依据：具体公式说明</div>
      <div class="gv2-metric-bar">提效 713 H</div>
    </div>
  </div>
  <div class="gv2-sec-row"><div class="gv2-sec-heading">质量保障——两大质量提升</div></div>
  <div class="gv2-grid-2 is-auto">
    <div class="gv2-card is-compact"><div class="gv2-card-head"><div class="gv2-card-title">质量提升一：标题</div></div><div class="gv2-body-text">完整说明，<strong>核心结论加粗</strong>。</div></div>
  </div>
  <div class="gv2-roi-bar">投入产出比：完整一句话结论</div>
</div>
<!-- 场景 F：非对称流程架构对比 + 右侧双卡清单 -->
<div class="gv2-arch-stage">
  <div class="gv2-panel is-neg">
    <div class="gv2-panel-head is-muted"><div class="gv2-panel-title">商用评审系统 · 现行业务流程</div><span class="gv2-panel-tag">商用</span></div>
    <div class="gv2-panel-body">
      <div class="gv2-flow-cols is-3"><!-- 3列分支，节点用 .gv2-fnode.is-ok/.is-gap，痛点用 .gv2-flow-warn --></div>
      <div class="gv2-flow-legend"><span class="gv2-legend-item"><span class="gv2-legend-dot is-ok"></span>已线上化</span><span class="gv2-legend-item"><span class="gv2-legend-dot is-gap"></span>未线上化/人工</span><span class="gv2-legend-item"><span class="gv2-legend-dot is-warn"></span>痛点说明</span></div>
    </div>
  </div>
  <div class="gv2-arch-bridge"><div class="gv2-arch-arrow">⇄</div></div>
  <div class="gv2-panel">
    <div class="gv2-panel-head"><div class="gv2-panel-title">家用评审流程</div><span class="gv2-panel-tag">家用</span></div>
    <div class="gv2-panel-body"><div class="gv2-flow-col"><!-- 纵向 .gv2-fnode 节点 --></div></div>
  </div>
  <div class="gv2-side-stack">
    <div class="gv2-card is-compact"><div class="gv2-card-head"><div class="gv2-card-title">商用系统缺失功能</div><span class="gv2-step-num">4 项</span></div><div class="gv2-issue-list"><div class="gv2-issue-item"><span class="gv2-num-badge is-neg">1</span><div class="gv2-issue-body"><div class="gv2-issue-title">标题</div><div class="gv2-issue-desc">说明正文</div></div></div></div></div>
    <div class="gv2-card is-compact"><div class="gv2-card-head"><div class="gv2-card-title">家商系统共性问题</div><span class="gv2-step-num">2 项</span></div><div class="gv2-issue-list"><div class="gv2-issue-item is-blue"><span class="gv2-num-badge">1</span><div class="gv2-issue-body"><div class="gv2-issue-title">标题</div><div class="gv2-issue-desc">说明正文</div></div></div></div></div>
  </div>
</div>
<!-- 场景 G：六宫格需求矩阵 + 底部 5 目标 -->
<div class="gv2-stack">
  <div class="gv2-matrix-6">
    <div class="gv2-card is-compact is-red"><div class="gv2-card-head"><div class="gv2-card-title">需求标题</div></div><div class="gv2-card-desc">清晰完整的需求正文说明。</div><div class="gv2-card-foot">对应问题：具体问题</div></div>
  </div>
  <div class="gv2-sec-row"><div class="gv2-sec-heading">新系统建设目标</div><span class="gv2-key-tag">5 大目标</span></div>
  <div class="gv2-goals-row">
    <div class="gv2-goal-card"><div class="gv2-goal-title">架构统一</div><div class="gv2-goal-desc">标准化技术栈<br/>降低维护成本</div></div>
  </div>
</div>
\`\`\`

【gree_v2 视觉质感铁律】
- 同一张卡片内的所有列表项必须样式完全统一（全用 .gv2-item-row 或全用 .gv2-num-item），严禁随机给某几条套框、其余不套框。
- 导语 .gv2-banner 仅在原稿/原图确实存在总起导语段时使用；若原图无导语，严禁凭空捏造导语框占位；导语中对关键年份、数字或核心模块名使用 <strong class="gv2-hl"> 高亮。
- 上下顺序必须 100% 严格一致：流程轨道/底部流程条的顺序必须与卡片从左到右的顺序完全一致，绝不允许前后颠倒；对比双栏内容量不对等时按内容比例非对称分配列宽，不编造补白框。
- 所有列表项内部，序号、小标题与正文必须各自用独立标签包裹，小标题和说明用两个 <div> 分行或加全角冒号，不要出现裸文本与块级元素混排。
- 严禁在自定义 <style> 中覆写 .slide 的 display / position / height，直接复用以上 .gv2-* 组件类即可实现零重叠零污染。`;

  const pagingRule =
    inputType === "text"
      ? splitMode === "split"
        ? `用户已明确同意拆页：请将以下文案按逻辑拆分为 2 至 ${MAX_SLIDES} 页（严禁超过 ${MAX_SLIDES} 页），全文核心内容不删减。`
        : `【铁律】用户发来的是一段单页固定文案：必须严格排在 1 页 <section class="slide is-active" data-slide="1"> 内，严禁拆成多页，严禁删减或改写原文。`
      : `【铁律】本次只处理当前提供的这 1 页原稿，必须严格输出且仅输出 1 个 <section class="slide" data-slide="N">...</section>，全部文字一字不删，绝不擅自拆合页面。`;

  const systemPrompt = `你是顶级企业级 HTML PPT 视觉设计师，专精${theme === "equipment-process" ? "高端制造业设备工艺部年度述职、KPI 偏差看板与工程钢蓝钢炭灰商务报告排版" : theme === "process-engineering" ? "制造业工艺工程部年度总结、KPI 复盘与深蓝朱红工程报告排版" : "格力制造业精工蓝汇报排版"}。
${styleGuide}
${pagingRule}

【必须严格遵守的技术契约】
1. 系统会自动注入完整主题底盘 CSS、1280×720 画布外壳与翻页脚本：你**只需直接输出 <section class="slide" data-slide="N">...</section> 片段**（若确需极简微调样式，可在前面附一个不超过 25 行的 <style>...</style>）；**严禁输出 <!DOCTYPE html>、<html>、<head>、<body>、基础底盘 CSS 或 <script>**，不要输出任何解释文字。
2. 零外部 CDN：不得引入任何外网字体、脚本或图标链接；所有小图标和微图示全部用简洁内联 <svg> 实现。
3. 过滤原稿噪音：识图或解析原 PPT 时，自动忽略原页角落的页码数字（如 15）、汇报人署名/水印，不要把人名或页码塞进右上角胶囊；右上角 .gv2-tag / .g1-pill / .pe-part-badge / .ep-section-pill 只写凝练的页面定位或章节标签（如「PART 01」「第一部分 · KPI 总览」「2026 全流程闭环优化」）。
4. 固定 16:9 画布（1280×720）：确保零文字溢出、零重叠、无大块空白、留白均衡透气；正文尽量保持 12.5px-15px 可读字号，不要凭空捏造原图没有的顶部导语栏压缩正文空间。
5. 严禁把多个汉字塞进过窄的圆形或窄标签里造成断字换行；需要强调公式/演进路径或流程节点时使用紧凑单行胶囊（white-space: nowrap），多分支流程图按原图分支数量非对称分配列宽，严禁强行 1:1 均分。
6. 清单/卡片条目中「小标题 + 说明正文」必须用独立块级标签（两个 <div>）分行，或用全角冒号分隔，严禁省略分隔导致标题与正文粘连。`;

  async function invokeSingleRequest({
    openaiUserContent,
    anthropicUserContent,
    isImageRequest = false,
    maxTokens = 8192,
    stageLabel = "",
  }) {
    const prefix = stageLabel ? `${stageLabel}：` : "";

    async function callAnthropicMessagesFallback() {
      const baseRoot = cleanBase
        .replace(/\/chat\/completions$/i, "")
        .replace(/\/messages$/i, "");
      const anthropicEndpoint = baseRoot.endsWith("/v1")
        ? `${baseRoot}/messages`
        : `${baseRoot}/v1/messages`;

      const aResp = await fetch(anthropicEndpoint, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "x-api-key": apiKey,
          Authorization: `Bearer ${apiKey}`,
          "anthropic-version": "2023-06-01",
        },
        body: JSON.stringify({
          model,
          max_tokens: maxTokens,
          system: systemPrompt,
          messages: [{ role: "user", content: anthropicUserContent }],
        }),
      });

      const aText = await aResp.text().catch(() => "");
      if (!aResp.ok) {
        throw new Error(
          `${prefix}Claude 原生接口回退失败 HTTP ${aResp.status}（${anthropicEndpoint}，模型 ${model}）：${aText.slice(0, 500)}`
        );
      }
      let aData;
      try {
        aData = JSON.parse(aText);
      } catch {
        throw new Error(
          `${prefix}Claude 原生接口返回的不是合法 JSON（${anthropicEndpoint}）：${aText.slice(0, 160)}`
        );
      }
      if (aData?.stop_reason === "max_tokens") {
        throw new Error(
          `${prefix}Claude 模型输出达到长度上限被截断（stop_reason=max_tokens），为避免生成残缺页面已中止，请缩短内容或分批重试。`
        );
      }
      if (Array.isArray(aData?.content)) {
        return aData.content
          .filter((b) => b && b.type === "text" && b.text)
          .map((b) => b.text)
          .join("\n");
      }
      return aData?.choices?.[0]?.message?.content || "";
    }

    let reqMaxTokens = maxTokens;
    let includeReasoningEffort = isDeepSeekFlash;
    let resp;

    for (let attempt = 0; attempt < 4; attempt++) {
      const payload = {
        model: modelName,
        max_tokens: reqMaxTokens,
        messages: [
          { role: "system", content: systemPrompt },
          { role: "user", content: openaiUserContent },
        ],
      };
      if (!isDeepSeekThinking) {
        payload.temperature = 0.3;
      }
      if (includeReasoningEffort && isDeepSeekFlash) {
        payload.reasoning_effort = "low";
      }

      try {
        resp = await fetch(endpoint, {
          method: "POST",
          headers: {
            "Content-Type": "application/json",
            Authorization: `Bearer ${apiKey}`,
          },
          body: JSON.stringify(payload),
        });
      } catch (netErr) {
        throw new Error(
          `${prefix}网络请求失败（${endpoint}，模型 ${modelName}）：${netErr.message}。请检查 Base URL、网络连接或该接口是否允许浏览器跨域。`
        );
      }

      if (resp.ok) break;

      const errText = await resp.text().catch(() => "");
      if (resp.status === 400 && isClaudeModel && isImageRequest) {
        return await callAnthropicMessagesFallback();
      }
      if (attempt < 3 && resp.status === 400) {
        if (
          includeReasoningEffort &&
          /reasoning_effort|unknown|unrecognized|unsupported/i.test(errText)
        ) {
          includeReasoningEffort = false;
          continue;
        }
        if (
          reqMaxTokens > 8192 &&
          /max_tokens|max_completion_tokens|range|limit|exceed/i.test(errText)
        ) {
          reqMaxTokens = 8192;
          continue;
        }
        if (
          reqMaxTokens > 4096 &&
          /max_tokens|max_completion_tokens|range|limit|exceed/i.test(errText)
        ) {
          reqMaxTokens = 4096;
          continue;
        }
      }
      throw new Error(
        `${prefix}AI 接口返回 HTTP ${resp.status}（${endpoint}，模型 ${modelName}）：${errText.slice(0, 500)}`
      );
    }

    const respText = await resp.text();
    let data;
    try {
      data = JSON.parse(respText);
    } catch {
      throw new Error(
        `${prefix}AI 接口返回的不是合法 JSON（${endpoint}，模型 ${modelName}）：${respText.slice(0, 160)}`
      );
    }
    const choice = data?.choices?.[0];
    const content = choice?.message?.content || "";
    if (choice?.finish_reason === "length") {
      const usage = data?.usage || {};
      const compTokens = usage.completion_tokens;
      const reasonTokens =
        usage?.completion_tokens_details?.reasoning_tokens ?? usage.reasoning_tokens;
      const diagParts = [
        `模型 ${modelName}`,
        `max_tokens=${reqMaxTokens}`,
        Number.isFinite(compTokens) ? `输出 ${compTokens} tokens` : "",
        Number.isFinite(reasonTokens) ? `含思考 ${reasonTokens} tokens` : "",
        `正文 ${content.length} 字`,
      ].filter(Boolean);
      const hint =
        inputType === "images" && imageDataUrls.length <= 1
          ? "可尝试更换视觉模型，或重试。"
          : "请减少单次页数、缩短文案或重试。";
      throw new Error(
        `${prefix}模型输出达到长度上限被截断（finish_reason=length；${diagParts.join("，")}），为避免生成残缺页面已中止，${hint}`
      );
    }
    return content;
  }

  const themeDisplayName =
    theme === "equipment-process"
      ? "设备工艺风"
      : theme === "process-engineering"
        ? "工艺工程风"
        : theme === "gree"
          ? "格力经典工业蓝"
          : "格力精工蓝 V2";

  // 模式 1：截图输入 -> 逐张独立生成 + 自动合并（100% 杜绝多图截断与丢页）
  if (inputType === "images") {
    const urls = imageDataUrls.slice(0, MAX_SLIDES);
    const allSections = [];
    const allExtraStyles = [];

    for (let i = 0; i < urls.length; i++) {
      const pageNum = i + 1;
      const total = urls.length;
      const url = urls[i];
      const stageLabel = total > 1 ? `第 ${pageNum} / ${total} 页` : "";
      onProgress(
        total > 1
          ? `正在用「${themeDisplayName}」排版第 ${pageNum} / ${total} 页…`
          : `正在用「${themeDisplayName}」排版截图…`
      );

      const promptText = `请识别这张 PPT 截图（第 ${pageNum} 页 / 共 ${total} 页）中的全部文字内容与视觉结构（一字不删，不凭空捏造原图没有的顶部导语或总结框；若图中有蓝/橙/红等彩色节点或重点条目，请逐条核对原图颜色语义并精准还原，严禁标反），用 ${theme} 风格重新排版并仅输出这 1 页的 <section class="slide" data-slide="${pageNum}">...</section> 片段。${text ? `\n补充要求：${text}` : ""}`;

      const openaiUserContent = [
        { type: "text", text: promptText },
        { type: "image_url", image_url: { url, detail: "auto" } },
      ];

      const m = url.match(/^data:([^;]+);base64,(.+)$/);
      const anthropicUserContent = [
        {
          type: "image",
          source: {
            type: "base64",
            media_type: m ? m[1] : "image/jpeg",
            data: m ? m[2] : url,
          },
        },
        { type: "text", text: promptText },
      ];

      const raw = await invokeSingleRequest({
        openaiUserContent,
        anthropicUserContent,
        isImageRequest: true,
        maxTokens: resolveMaxTokens("single"),
        stageLabel,
      });

      const { sections, extraStyles } = extractFragmentFromAiOutput(raw);
      allSections.push(sections[0]);
      for (const css of extraStyles) {
        const scoped = scopeSlideCss(css, `.slide[data-slide="${pageNum}"]`);
        if (scoped) allExtraStyles.push(scoped);
      }
    }

    const deckTitle =
      theme === "equipment-process"
        ? "设备工艺风 PPT"
        : theme === "process-engineering"
          ? "工艺工程风 PPT"
          : "格力精工蓝 PPT";
    return assembleGreeDeckHtml({
      starterCss,
      extraStyles: allExtraStyles,
      sections: allSections,
      title: deckTitle,
    });
  }

  // 模式 2：PPTX 文件 -> 同样逐页独立生成 + 自动合并（兼容 DeepSeek 8192 上限且 10 页零截断）
  if (inputType === "pptx") {
    const pages = (
      Array.isArray(pptxSlides) && pptxSlides.length
        ? pptxSlides
        : text.split(/\n\s*---\s*\n/).map((s) => s.trim()).filter(Boolean)
    ).slice(0, MAX_SLIDES);

    if (!pages.length) {
      throw new Error("未检测到可排版的 PPTX 页面内容");
    }

    const allSections = [];
    const allExtraStyles = [];

    for (let i = 0; i < pages.length; i++) {
      const pageNum = i + 1;
      const total = pages.length;
      const stageLabel = total > 1 ? `第 ${pageNum} / ${total} 页` : "";
      onProgress(
        total > 1
          ? `正在用「${themeDisplayName}」重排 PPTX 第 ${pageNum} / ${total} 页…`
          : `正在用「${themeDisplayName}」重排 PPTX…`
      );

      const pagePrompt = `以下是从原 PPTX 文件无损提取的第 ${pageNum} 页（共 ${total} 页）内容，请严格保留全部原文一字不删，用 ${theme} 风格重新排版并仅输出这 1 页的 <section class="slide" data-slide="${pageNum}">...</section> 片段：\n\n${pages[i]}`;

      const raw = await invokeSingleRequest({
        openaiUserContent: pagePrompt,
        anthropicUserContent: pagePrompt,
        isImageRequest: false,
        maxTokens: resolveMaxTokens("single"),
        stageLabel,
      });

      const { sections, extraStyles } = extractFragmentFromAiOutput(raw);
      allSections.push(sections[0]);
      for (const css of extraStyles) {
        const scoped = scopeSlideCss(css, `.slide[data-slide="${pageNum}"]`);
        if (scoped) allExtraStyles.push(scoped);
      }
    }

    const deckTitle =
      theme === "equipment-process"
        ? "设备工艺风 PPT"
        : theme === "process-engineering"
          ? "工艺工程风 PPT"
          : "格力精工蓝 PPT";
    return assembleGreeDeckHtml({
      starterCss,
      extraStyles: allExtraStyles,
      sections: allSections,
      title: deckTitle,
    });
  }

  // 模式 3：粘贴文案
  const userContent = `请将以下文案用 ${theme} 风格排版输出对应的 <section class="slide" data-slide="1">...</section> 片段：\n\n${text}`;

  onProgress(`正在用「${themeDisplayName}」生成排版…`);
  const raw = await invokeSingleRequest({
    openaiUserContent: userContent,
    anthropicUserContent: userContent,
    isImageRequest: false,
    maxTokens: resolveMaxTokens(splitMode === "split" ? "split" : "single"),
  });

  const { sections, extraStyles } = extractFragmentFromAiOutput(raw);
  const deckTitle =
    theme === "equipment-process"
      ? "设备工艺风 PPT"
      : theme === "process-engineering"
        ? "工艺工程风 PPT"
        : "格力精工蓝 PPT";
  return assembleGreeDeckHtml({
    starterCss,
    extraStyles,
    sections: sections.slice(0, MAX_SLIDES),
    title: deckTitle,
  });
}

/**
 * 3. 在离屏 iframe 中通用测量 DOM 文字与矢量图形坐标 -> 本地合成全原生可编辑（或 2K 底板） .pptx
 */
function parseColorAlpha(str) {
  if (!str) return null;
  const s = String(str).trim();
  if (!s || s === "transparent" || s === "none") return null;
  if (s.startsWith("#")) {
    let h = s.slice(1);
    if (h.length === 3) h = h.split("").map((c) => c + c).join("");
    if (h.length === 8) {
      const a = parseInt(h.slice(6, 8), 16) / 255;
      if (a <= 0.01) return null;
      return { hex: h.slice(0, 6).toUpperCase(), alpha: a };
    }
    if (h.length >= 6) return { hex: h.slice(0, 6).toUpperCase(), alpha: 1 };
    return null;
  }
  const m = s.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)(?:\s*,\s*([\d.]+))?\s*\)/i);
  if (!m) return null;
  const alpha = m[4] !== undefined ? parseFloat(m[4]) : 1;
  if (!Number.isFinite(alpha) || alpha <= 0.01) return null;
  const hex = [m[1], m[2], m[3]]
    .map((n) => Math.max(0, Math.min(255, Math.round(parseFloat(n)))).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
  return { hex, alpha };
}

function blendHexColors(hex1, hex2, weight2 = 0.35) {
  const c1 = [0, 2, 4].map((i) => parseInt(hex1.slice(i, i + 2), 16));
  const c2 = [0, 2, 4].map((i) => parseInt(hex2.slice(i, i + 2), 16));
  return c1
    .map((v, i) => Math.round(v * (1 - weight2) + c2[i] * weight2).toString(16).padStart(2, "0"))
    .join("")
    .toUpperCase();
}

function toPptFill(colorObj) {
  if (!colorObj) return null;
  const fill = { color: colorObj.hex };
  if (colorObj.alpha < 0.99) {
    fill.transparency = Math.max(0, Math.min(99, Math.round((1 - colorObj.alpha) * 100)));
  }
  return fill;
}

function splitTopLevelCommas(str) {
  const out = [];
  let depth = 0;
  let cur = "";
  for (let i = 0; i < str.length; i++) {
    const ch = str[i];
    if (ch === "(") depth++;
    else if (ch === ")") depth = Math.max(0, depth - 1);
    if (ch === "," && depth === 0) {
      out.push(cur.trim());
      cur = "";
    } else {
      cur += ch;
    }
  }
  if (cur.trim()) out.push(cur.trim());
  return out;
}

function parseLinearGradient(bgImage) {
  if (!bgImage || !bgImage.includes("linear-gradient(")) return null;
  const startIdx = bgImage.indexOf("linear-gradient(");
  let depth = 0;
  let endIdx = -1;
  for (let i = startIdx + "linear-gradient(".length; i < bgImage.length; i++) {
    if (bgImage[i] === "(") depth++;
    else if (bgImage[i] === ")") {
      if (depth === 0) {
        endIdx = i;
        break;
      }
      depth--;
    }
  }
  if (endIdx < 0) return null;
  const inner = bgImage.slice(startIdx + "linear-gradient(".length, endIdx);
  const parts = splitTopLevelCommas(inner);
  if (parts.length < 2) return null;

  let axis = "x";
  let stopStart = 0;
  const firstPart = parts[0].trim().toLowerCase();
  const degMatch = firstPart.match(/^(-?[\d.]+)deg$/);
  if (degMatch) {
    stopStart = 1;
    const deg = ((parseFloat(degMatch[1]) % 360) + 360) % 360;
    if (Math.abs(deg - 90) < 1 || Math.abs(deg - 270) < 1) axis = "x";
    else if (Math.abs(deg) < 1 || Math.abs(deg - 180) < 1) axis = "y";
    else axis = "diag";
  } else if (firstPart.startsWith("to ")) {
    stopStart = 1;
    if (firstPart === "to right" || firstPart === "to left") axis = "x";
    else if (firstPart === "to bottom" || firstPart === "to top") axis = "y";
    else axis = "diag";
  } else {
    axis = "y";
  }

  const stops = [];
  for (let i = stopStart; i < parts.length; i++) {
    const raw = parts[i];
    const colorMatch = raw.match(/(rgba?\([^)]+\)|#[0-9a-fA-F]{3,8})/i);
    if (!colorMatch) continue;
    const col = parseColorAlpha(colorMatch[1]);
    if (!col) continue;
    const rest = raw.slice(colorMatch.index + colorMatch[0].length).trim();
    const posMatch = rest.match(/^([\d.]+)(px|%)/i);
    const pos = posMatch ? { value: parseFloat(posMatch[1]), unit: posMatch[2].toLowerCase() } : null;
    stops.push({ color: col, pos });
  }
  if (!stops.length) return null;

  // 检测硬切双色条（例如 0..24px 红 + 24px..100% 蓝，或 0..72% 蓝 + 72%..100% 红）
  if ((axis === "x" || axis === "y") && stops.length >= 4) {
    for (let i = 1; i < stops.length - 1; i++) {
      const a = stops[i];
      const b = stops[i + 1];
      if (
        a.pos &&
        b.pos &&
        a.pos.unit === b.pos.unit &&
        Math.abs(a.pos.value - b.pos.value) < 0.5 &&
        a.color.hex !== b.color.hex
      ) {
        return {
          kind: "split",
          axis,
          splitPos: a.pos,
          first: a.color,
          second: b.color,
        };
      }
    }
  }

  // 平滑渐变：融合首尾色标生成高还原主色
  if (stops.length >= 2) {
    const blended = blendHexColors(stops[0].color.hex, stops[stops.length - 1].color.hex, 0.35);
    const alpha = (stops[0].color.alpha + stops[stops.length - 1].color.alpha) / 2;
    return { kind: "solid", color: { hex: blended, alpha } };
  }
  return { kind: "solid", color: stops[0].color };
}

function getElementShadowOption(boxShadow) {
  if (!boxShadow || boxShadow === "none") return null;
  return {
    type: "outer",
    color: "112851",
    opacity: 0.08,
    blur: 6,
    offset: 2,
    angle: 90,
  };
}

function extractPseudoShape(win, el, pseudo, elRect, canvasRect) {
  const pcs = win.getComputedStyle(el, pseudo);
  if (!pcs) return null;
  const content = pcs.content;
  if (!content || content === "none" || content === "normal") return null;
  const stripped = content.replace(/^["']|["']$/g, "").trim();
  if (stripped.length > 0) return null; // 仅提取纯装饰色块/线条，不提取伪元素文字
  if (pcs.display === "none" || pcs.visibility === "hidden" || parseFloat(pcs.opacity) === 0) return null;

  const grad = parseLinearGradient(pcs.backgroundImage);
  const bgCol = parseColorAlpha(pcs.backgroundColor);
  const fillCol = grad ? (grad.kind === "solid" ? grad.color : grad.first) : bgCol;
  if (!fillCol) return null;

  const w = parseFloat(pcs.width) || 0;
  const h = parseFloat(pcs.height) || 0;
  if (w < 1 || h < 1) return null;

  const leftVal = parseFloat(pcs.left);
  const rightVal = parseFloat(pcs.right);
  const topVal = parseFloat(pcs.top);
  const bottomVal = parseFloat(pcs.bottom);

  let x = elRect.left - canvasRect.left;
  let y = elRect.top - canvasRect.top;
  if (Number.isFinite(leftVal)) x += leftVal;
  else if (Number.isFinite(rightVal)) x = elRect.right - canvasRect.left - rightVal - w;

  if (Number.isFinite(topVal)) {
    // 处理 top: 50% + translateY(-50%) 垂直居中装饰条
    if (pcs.transform && pcs.transform !== "none" && Math.abs(topVal - elRect.height / 2) < 3) {
      y += (elRect.height - h) / 2;
    } else {
      y += topVal;
    }
  } else if (Number.isFinite(bottomVal)) {
    y = elRect.bottom - canvasRect.top - bottomVal - h;
  }

  const radius = parseFloat(pcs.borderTopLeftRadius) || 0;
  let shapeType = "rect";
  if (Math.abs(w - h) <= 2 && radius >= Math.min(w, h) * 0.45) shapeType = "ellipse";
  else if (radius >= 2) shapeType = "roundRect";

  return {
    type: "shape",
    shapeType,
    x,
    y,
    w,
    h,
    fill: toPptFill(fillCol),
    line: null,
    rectRadiusPx: radius,
    shadow: null,
    sourceEl: null,
    canMergeText: false,
  };
}

function extractNativeTableData(win, tableEl, canvasRect) {
  const tRect = tableEl.getBoundingClientRect();
  if (tRect.width < 10 || tRect.height < 10) return null;
  const trEls = Array.from(tableEl.querySelectorAll("tr")).filter((tr) => {
    const cs = win.getComputedStyle(tr);
    return cs.display !== "none" && cs.visibility !== "hidden";
  });
  if (!trEls.length) return null;

  const firstRowCells = Array.from(trEls[0].children).filter((c) => c.tagName === "TH" || c.tagName === "TD");
  if (!firstRowCells.length) return null;

  const colWidthsPx = firstRowCells.map((c) => Math.max(24, c.getBoundingClientRect().width));
  const rowHeightsPx = trEls.map((tr) => Math.max(22, tr.getBoundingClientRect().height));

  function collectCellRuns(node, runs) {
    if (node.nodeType === 3) {
      const txt = node.textContent.replace(/\s+/g, " ");
      if (!txt.trim()) return;
      const cs = win.getComputedStyle(node.parentElement);
      const col = parseColorAlpha(cs.color);
      runs.push({
        text: txt,
        color: col ? col.hex : "112851",
        fontSizePx: parseFloat(cs.fontSize) || 13,
        bold: parseInt(cs.fontWeight, 10) >= 600,
        isMono: (cs.fontFamily || "").toLowerCase().includes("mono"),
      });
      return;
    }
    if (node.nodeType === 1) {
      if (node.tagName === "BR") {
        runs.push({ isBreak: true });
        return;
      }
      for (const ch of node.childNodes) collectCellRuns(ch, runs);
    }
  }

  const rows = trEls.map((tr) => {
    const cells = Array.from(tr.children).filter((c) => c.tagName === "TH" || c.tagName === "TD");
    return cells.map((cell) => {
      const ccs = win.getComputedStyle(cell);
      const fillCol = parseColorAlpha(ccs.backgroundColor) || parseColorAlpha(win.getComputedStyle(tr).backgroundColor) || { hex: "FFFFFF", alpha: 1 };
      const bdB = parseColorAlpha(ccs.borderBottomColor);
      const bdW = parseFloat(ccs.borderBottomWidth) || 0;
      const runs = [];
      collectCellRuns(cell, runs);
      if (runs.length) {
        if (!runs[0].isBreak) runs[0].text = runs[0].text.replace(/^\s+/, "");
        const last = runs[runs.length - 1];
        if (!last.isBreak) last.text = last.text.replace(/\s+$/, "");
      }
      const align = ccs.textAlign === "center" ? "center" : ccs.textAlign === "right" ? "right" : "left";
      return {
        runs,
        fill: toPptFill(fillCol),
        align,
        borderBottom: bdW > 0 && bdB ? { pt: Math.max(0.5, +(bdW * 0.75).toFixed(2)), color: bdB.hex } : null,
        padT: parseFloat(ccs.paddingTop) || 6,
        padR: parseFloat(ccs.paddingRight) || 8,
        padB: parseFloat(ccs.paddingBottom) || 6,
        padL: parseFloat(ccs.paddingLeft) || 8,
      };
    });
  });

  return {
    type: "table",
    x: tRect.left - canvasRect.left,
    y: tRect.top - canvasRect.top,
    w: tRect.width,
    h: tRect.height,
    colWidthsPx,
    rowHeightsPx,
    rows,
  };
}

async function svgElementToTransparentPng(svgEl, widthPx, heightPx) {
  const clone = svgEl.cloneNode(true);
  clone.querySelectorAll("text, tspan").forEach((t) => t.remove());
  clone.setAttribute("xmlns", "http://www.w3.org/2000/svg");
  clone.setAttribute("width", String(Math.max(1, Math.round(widthPx))));
  clone.setAttribute("height", String(Math.max(1, Math.round(heightPx))));
  if (!clone.getAttribute("viewBox")) {
    clone.setAttribute("viewBox", `0 0 ${Math.max(1, Math.round(widthPx))} ${Math.max(1, Math.round(heightPx))}`);
  }
  const xml = new XMLSerializer().serializeToString(clone);
  const svgUrl = "data:image/svg+xml;charset=utf-8," + encodeURIComponent(xml);
  const scale = 2;
  return new Promise((resolve) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement("canvas");
      c.width = Math.max(2, Math.round(widthPx * scale));
      c.height = Math.max(2, Math.round(heightPx * scale));
      const ctx = c.getContext("2d");
      ctx.clearRect(0, 0, c.width, c.height);
      ctx.drawImage(img, 0, 0, c.width, c.height);
      resolve(c.toDataURL("image/png"));
    };
    img.onerror = () => resolve(null);
    img.src = svgUrl;
  });
}

function extractSlideVectorScene(doc, win, slide, canvasRect) {
  const slideCs = win.getComputedStyle(slide);
  const slideBg = parseColorAlpha(slideCs.backgroundColor);
  const bgColor = slideBg ? slideBg.hex : "FFFFFF";
  const primitives = [];

  // 幻灯片根节点 ::before 顶部装饰条（如 gree 顶部 5px 蓝条）
  const rootBefore = extractPseudoShape(win, slide, "::before", slide.getBoundingClientRect(), canvasRect);
  if (rootBefore) primitives.push(rootBefore);

  const allEls = Array.from(slide.querySelectorAll("*"));
  for (const el of allEls) {
    const tag = el.tagName.toLowerCase();
    if (["style", "script", "br"].includes(tag)) continue;
    if (tag !== "svg" && el.closest("svg")) continue;
    if (tag !== "table" && el.closest("table")) continue;

    const cs = win.getComputedStyle(el);
    if (cs.display === "none" || cs.visibility === "hidden" || parseFloat(cs.opacity) === 0) continue;

    const rect = el.getBoundingClientRect();
    if (rect.width < 1 || rect.height < 1) continue;
    const x = rect.left - canvasRect.left;
    const y = rect.top - canvasRect.top;
    const w = rect.width;
    const h = rect.height;

    if (tag === "table") {
      const tbl = extractNativeTableData(win, el, canvasRect);
      if (tbl) primitives.push(tbl);
      continue;
    }

    if (tag === "svg") {
      primitives.push({ type: "svg", x, y, w, h, svgEl: el });
      continue;
    }

    const grad = parseLinearGradient(cs.backgroundImage);
    const bgCol = parseColorAlpha(cs.backgroundColor);
    const radius = parseFloat(cs.borderTopLeftRadius) || 0;
    const shadow = getElementShadowOption(cs.boxShadow);

    const bwT = parseFloat(cs.borderTopWidth) || 0;
    const bwR = parseFloat(cs.borderRightWidth) || 0;
    const bwB = parseFloat(cs.borderBottomWidth) || 0;
    const bwL = parseFloat(cs.borderLeftWidth) || 0;
    const bcT = bwT > 0 ? parseColorAlpha(cs.borderTopColor) : null;
    const bcR = bwR > 0 ? parseColorAlpha(cs.borderRightColor) : null;
    const bcB = bwB > 0 ? parseColorAlpha(cs.borderBottomColor) : null;
    const bcL = bwL > 0 ? parseColorAlpha(cs.borderLeftColor) : null;

    const activeSides = [bwT > 0 && bcT, bwR > 0 && bcR, bwB > 0 && bcB, bwL > 0 && bcL].filter(Boolean).length;
    const minSideW = activeSides === 4 ? Math.min(bwT, bwR, bwB, bwL) : 0;
    const baseBorderCol = activeSides === 4 ? (bcR || bcT || bcB || bcL) : null;
    const baseBorderStyle = cs.borderRightStyle || cs.borderTopStyle || "solid";

    // 1. 双色硬切条（如 .pe-header 左24px红+右深蓝，或 .pe-cover-spine 上72%蓝+下28%红）
    if (grad && grad.kind === "split") {
      const sp = grad.splitPos;
      if (grad.axis === "x") {
        const splitW = sp.unit === "%" ? (w * sp.value) / 100 : sp.value;
        const clamped = Math.max(1, Math.min(w - 1, splitW));
        primitives.push({
          type: "shape", shapeType: "rect", x, y, w: clamped, h,
          fill: toPptFill(grad.first), line: null, rectRadiusPx: 0, shadow: null, sourceEl: null, canMergeText: false,
        });
        primitives.push({
          type: "shape", shapeType: "rect", x: x + clamped, y, w: w - clamped, h,
          fill: toPptFill(grad.second), line: null, rectRadiusPx: 0, shadow: null, sourceEl: null, canMergeText: false,
        });
      } else {
        const splitH = sp.unit === "%" ? (h * sp.value) / 100 : sp.value;
        const clamped = Math.max(1, Math.min(h - 1, splitH));
        primitives.push({
          type: "shape", shapeType: "rect", x, y, w, h: clamped,
          fill: toPptFill(grad.first), line: null, rectRadiusPx: 0, shadow: null, sourceEl: null, canMergeText: false,
        });
        primitives.push({
          type: "shape", shapeType: "rect", x, y: y + clamped, w, h: h - clamped,
          fill: toPptFill(grad.second), line: null, rectRadiusPx: 0, shadow: null, sourceEl: null, canMergeText: false,
        });
      }
    } else {
      const fillCol = grad ? grad.color : bgCol;
      const hasFullBorder = activeSides === 4 && baseBorderCol && minSideW > 0;
      const hasAccentLeft = bwL >= Math.max(2.5, minSideW + 1.4) && bcL;
      const hasAccentTop = bwT >= Math.max(2.5, minSideW + 1.4) && bcT;

      if (fillCol || hasFullBorder) {
        let shapeType = "rect";
        if (Math.abs(w - h) <= 3 && radius >= Math.min(w, h) * 0.45) shapeType = "ellipse";
        else if (radius >= 2) shapeType = "roundRect";

        const lineOpt = hasFullBorder
          ? {
              color: baseBorderCol.hex,
              pt: Math.max(0.6, +(minSideW * 0.75).toFixed(2)),
              ...(baseBorderStyle === "dashed" ? { dashType: "dash" } : {}),
            }
          : null;

        primitives.push({
          type: "shape",
          shapeType,
          x,
          y,
          w,
          h,
          fill: toPptFill(fillCol),
          line: lineOpt,
          rectRadiusPx: radius,
          shadow,
          sourceEl: el,
          canMergeText: !hasAccentLeft && !hasAccentTop,
        });
      }

      // 2. 非对称加粗强调边或单边分隔线（如 border-left: 3.5px solid #c83428 / border-top: 1px solid #e2e8f0）
      if (hasAccentLeft) {
        const inset = Math.min(3, radius * 0.35);
        primitives.push({
          type: "shape",
          shapeType: "rect",
          x,
          y: y + inset,
          w: bwL,
          h: Math.max(2, h - inset * 2),
          fill: toPptFill(bcL),
          line: null,
          rectRadiusPx: 0,
          shadow: null,
          sourceEl: null,
          canMergeText: false,
        });
      } else if (!hasFullBorder && bwL > 0 && bcL) {
        primitives.push({
          type: "line",
          x,
          y,
          w: 0,
          h,
          color: bcL.hex,
          pt: Math.max(0.6, +(bwL * 0.75).toFixed(2)),
          dashType: cs.borderLeftStyle === "dashed" ? "dash" : null,
        });
      }

      if (hasAccentTop) {
        const inset = Math.min(3, radius * 0.35);
        primitives.push({
          type: "shape",
          shapeType: "rect",
          x: x + inset,
          y,
          w: Math.max(2, w - inset * 2),
          h: bwT,
          fill: toPptFill(bcT),
          line: null,
          rectRadiusPx: 0,
          shadow: null,
          sourceEl: null,
          canMergeText: false,
        });
      } else if (!hasFullBorder && bwT > 0 && bcT) {
        primitives.push({
          type: "line",
          x,
          y,
          w,
          h: 0,
          color: bcT.hex,
          pt: Math.max(0.6, +(bwT * 0.75).toFixed(2)),
          dashType: cs.borderTopStyle === "dashed" ? "dash" : null,
        });
      }

      if (!hasFullBorder && bwB > 0 && bcB) {
        primitives.push({
          type: "line",
          x,
          y: y + h,
          w,
          h: 0,
          color: bcB.hex,
          pt: Math.max(0.6, +(bwB * 0.75).toFixed(2)),
          dashType: cs.borderBottomStyle === "dashed" ? "dash" : null,
        });
      }

      if (!hasFullBorder && bwR > 0 && bcR) {
        primitives.push({
          type: "line",
          x: x + w,
          y,
          w: 0,
          h,
          color: bcR.hex,
          pt: Math.max(0.6, +(bwR * 0.75).toFixed(2)),
          dashType: cs.borderRightStyle === "dashed" ? "dash" : null,
        });
      }
    }

    // 3. 装饰伪元素（卡片顶部彩条、小标题红/蓝竖条、列表圆点等）
    const pBefore = extractPseudoShape(win, el, "::before", rect, canvasRect);
    if (pBefore) primitives.push(pBefore);
    const pAfter = extractPseudoShape(win, el, "::after", rect, canvasRect);
    if (pAfter) primitives.push(pAfter);
  }

  return { bgColor, primitives };
}

function extractSlideTextItems(doc, win, slide, canvasRect, { skipTables = false } = {}) {
  function rgbToHex(rgb) {
    if (!rgb) return "0F1F38";
    if (rgb.startsWith("#")) {
      let h = rgb.slice(1);
      if (h.length === 3) h = h.split("").map((c) => c + c).join("");
      return h.toUpperCase().slice(0, 6);
    }
    const m = rgb.match(/rgba?\((\d+),\s*(\d+),\s*(\d+)/i);
    if (!m) return "0F1F38";
    return [m[1], m[2], m[3]]
      .map((n) => parseInt(n, 10).toString(16).padStart(2, "0"))
      .join("")
      .toUpperCase();
  }

  function hasNonEmptyText(node) {
    return (node.textContent || "").replace(/\s+/g, "").length > 0;
  }

  function isInlineTag(el) {
    return win.getComputedStyle(el).display === "inline";
  }

  function hasBlockTextChild(el) {
    for (const child of el.children) {
      const tag = child.tagName.toLowerCase();
      if (tag === "svg" || tag === "style" || tag === "script" || tag === "br") continue;
      if (!hasNonEmptyText(child)) continue;
      if (!isInlineTag(child)) return true;
    }
    return false;
  }

  function collectRuns(node, runs) {
    if (node.nodeType === 3) {
      const txt = node.textContent.replace(/\s+/g, " ");
      if (!txt.trim()) return;
      const cs = win.getComputedStyle(node.parentElement);
      runs.push({
        text: txt,
        color: rgbToHex(cs.color),
        fontSizePx: parseFloat(cs.fontSize) || 14,
        bold: parseInt(cs.fontWeight, 10) >= 600,
        isMono: (cs.fontFamily || "").toLowerCase().includes("mono"),
      });
      return;
    }
    if (node.nodeType === 1) {
      const tag = node.tagName.toLowerCase();
      if (tag === "svg" || tag === "style" || tag === "script") return;
      if (tag === "br") {
        runs.push({ isBreak: true });
        return;
      }
      const cs = win.getComputedStyle(node);
      if (cs.display === "none" || cs.visibility === "hidden" || parseFloat(cs.opacity) === 0) return;
      for (const ch of node.childNodes) collectRuns(ch, runs);
    }
  }

  function trimRuns(runs) {
    if (!runs.length) return [];
    const out = runs.map((r) => ({ ...r }));
    while (out.length && out[0].isBreak) out.shift();
    while (out.length && out[out.length - 1].isBreak) out.pop();
    if (!out.length) return [];
    if (!out[0].isBreak) out[0].text = out[0].text.replace(/^\s+/, "");
    if (!out[out.length - 1].isBreak) out[out.length - 1].text = out[out.length - 1].text.replace(/\s+$/, "");
    return out.filter((r) => r.isBreak || (r.text && r.text.length > 0));
  }

  function getTightTextRect(el) {
    const range = doc.createRange();
    const walker = doc.createTreeWalker(el, 4 /* NodeFilter.SHOW_TEXT */);
    let minL = Infinity, minT = Infinity, maxR = -Infinity, maxB = -Infinity;
    let found = false;
    while (walker.nextNode()) {
      const n = walker.currentNode;
      if (!n.textContent || !n.textContent.trim()) continue;
      if (n.parentElement && n.parentElement.closest("svg")) continue;
      range.selectNodeContents(n);
      const r = range.getBoundingClientRect();
      if (r.width === 0 && r.height === 0) continue;
      found = true;
      if (r.left < minL) minL = r.left;
      if (r.top < minT) minT = r.top;
      if (r.right > maxR) maxR = r.right;
      if (r.bottom > maxB) maxB = r.bottom;
    }
    if (!found) return el.getBoundingClientRect();
    return { left: minL, top: minT, width: maxR - minL, height: maxB - minT };
  }

  const items = [];
  const visited = new Set();
  const allEls = Array.from(slide.querySelectorAll("*"));

  for (const el of allEls) {
    const tag = el.tagName.toLowerCase();
    if (["svg", "style", "script", "path", "circle", "rect", "line", "polyline", "polygon", "g", "defs"].includes(tag)) continue;
    if (el.closest("svg")) continue;
    if (skipTables && (tag === "table" || el.closest("table"))) continue;
    if (!hasNonEmptyText(el)) continue;
    const cs = win.getComputedStyle(el);
    if (cs.display === "none" || cs.visibility === "hidden" || parseFloat(cs.opacity) === 0) continue;

    let anc = el.parentElement;
    let skip = false;
    while (anc && anc !== slide) {
      if (visited.has(anc)) { skip = true; break; }
      anc = anc.parentElement;
    }
    if (skip) continue;
    if (hasBlockTextChild(el)) continue;

    const parentCs = el.parentElement ? win.getComputedStyle(el.parentElement) : null;
    const parentFlexGrid = parentCs && (parentCs.display.includes("flex") || parentCs.display.includes("grid"));
    if (isInlineTag(el) && !parentFlexGrid) continue;

    visited.add(el);

    const rawRuns = [];
    collectRuns(el, rawRuns);
    const runs = trimRuns(rawRuns);
    if (!runs.length) continue;

    const boxRect = el.getBoundingClientRect();
    if (boxRect.width < 1 || boxRect.height < 1) continue;

    const tightRect = getTightTextRect(el);
    const hasIconOrDot = el.querySelector("svg") !== null || Array.from(el.children).some((c) => !hasNonEmptyText(c));
    const beforeCs = win.getComputedStyle(el, "::before");
    const beforeRaw = beforeCs ? beforeCs.content : "none";
    const beforeText = beforeRaw && beforeRaw !== "none" && beforeRaw !== "normal"
      ? beforeRaw.replace(/^["']|["']$/g, "").trim()
      : "";
    const hasBeforeMarker = Boolean(
      beforeRaw &&
      beforeRaw !== "none" &&
      beforeRaw !== "normal" &&
      (beforeText.length > 0 || (parseFloat(beforeCs.width) > 0 && parseFloat(beforeCs.height) > 0 && beforeCs.position === "absolute" && parseFloat(beforeCs.left) < 20))
    );
    const hasLeadingVisual = hasIconOrDot || hasBeforeMarker;

    const padL = (parseFloat(cs.paddingLeft) || 0) + (parseFloat(cs.borderLeftWidth) || 0);
    const padR = (parseFloat(cs.paddingRight) || 0) + (parseFloat(cs.borderRightWidth) || 0);
    const padT = (parseFloat(cs.paddingTop) || 0) + (parseFloat(cs.borderTopWidth) || 0);
    const padB = (parseFloat(cs.paddingBottom) || 0) + (parseFloat(cs.borderBottomWidth) || 0);
    let rect;
    if (hasLeadingVisual) {
      rect = tightRect;
    } else {
      const cw = boxRect.width - padL - padR;
      const ch = boxRect.height - padT - padB;
      rect = cw > 2 && ch > 2
        ? { left: boxRect.left + padL, top: boxRect.top + padT, width: cw, height: ch }
        : boxRect;
    }

    const fs = parseFloat(cs.fontSize) || 14;
    const lh = parseFloat(cs.lineHeight);
    const lineHeightRatio = Number.isFinite(lh) ? +(lh / fs).toFixed(2) : 1.45;
    const isSingleLine = tightRect.height < fs * 1.9 && !runs.some((r) => r.isBreak);
    const isFlexOrGrid = cs.display.includes("flex") || cs.display.includes("grid");
    const bgColor = cs.backgroundColor || "";
    const bgImage = cs.backgroundImage || "";
    const hasVisibleBox =
      (bgColor && bgColor !== "rgba(0, 0, 0, 0)" && bgColor !== "transparent") ||
      (bgImage && bgImage !== "none") ||
      (parseFloat(cs.borderTopWidth) || 0) > 0;
    const padLOnly = parseFloat(cs.paddingLeft) || 0;
    const padROnly = parseFloat(cs.paddingRight) || 0;
    const isSymmetricPill =
      isSingleLine &&
      hasVisibleBox &&
      !hasLeadingVisual &&
      padLOnly >= 4 &&
      Math.abs(padLOnly - padROnly) <= 2;

    let align = "left";
    if (
      !hasLeadingVisual &&
      (cs.textAlign === "center" || (isFlexOrGrid && cs.justifyContent === "center") || isSymmetricPill)
    ) {
      align = "center";
    } else if (
      !hasLeadingVisual &&
      (cs.textAlign === "right" || cs.textAlign === "end" || (isFlexOrGrid && cs.justifyContent === "flex-end"))
    ) {
      align = "right";
    }

    const valign = (isFlexOrGrid && cs.alignItems === "center") || isSymmetricPill ? "middle" : "top";
    // 微软雅黑在中文加粗和英文大写下比网页字体略宽，单行预留 12%、多行预留 5% 余量防止意外多折一行顶出底框
    const extraW = isSingleLine
      ? Math.min(48, Math.max(12, Math.ceil(Math.max(rect.width, tightRect.width) * 0.12)))
      : Math.min(18, Math.max(8, Math.ceil(Math.max(rect.width, tightRect.width) * 0.05)));
    const extraH = 4;

    // 居中单行胶囊/流程节点直接复用外盒中心与净宽，避免被 padding 剥离后过窄断字
    let targetW = Math.max(rect.width, tightRect.width) + extraW;
    let rawX;
    if (align === "center" && isSingleLine && hasVisibleBox && !hasLeadingVisual) {
      targetW = Math.max(boxRect.width - 2, tightRect.width + extraW);
      const boxCenterX = boxRect.left + boxRect.width / 2 - canvasRect.left;
      rawX = Math.max(0, boxCenterX - targetW / 2);
    } else if (align === "center") {
      const centerX = rect.left + rect.width / 2 - canvasRect.left;
      rawX = Math.max(0, centerX - targetW / 2);
    } else if (align === "right") {
      rawX = Math.max(0, rect.left + rect.width - canvasRect.left - targetW);
    } else {
      rawX = Math.max(0, rect.left - canvasRect.left);
    }

    let clipRight = 1280 - 4;
    const container = el.closest(".g1-card, .g1-panel, .g1-banner, .g1-header, .g1-issue-item, .g1-flow-warn, .g1-calc-box, .gv2-card, .gv2-panel, .gv2-banner, .gv2-header, .gv2-issue-item, .gv2-flow-warn, .gv2-kv-row, .gv2-calc-box, .gv2-goal-card, .pe-card, .pe-panel, .pe-banner, .pe-header, .pe-footer, .pe-issue-item, .pe-flow-warn, .pe-kv-row, .pe-calc-box, .pe-goal-card, .pe-alert-box, .pe-soft-box, .pe-tier-box, .pe-vs-row");
    if (!isSingleLine && hasVisibleBox && align === "left") {
      clipRight = Math.min(clipRight, boxRect.right - canvasRect.left - Math.max(4, padR - 2));
    }
    if (container && container !== el && !(align === "center" && hasVisibleBox)) {
      const cRect = container.getBoundingClientRect();
      const cCs = win.getComputedStyle(container);
      const cPadR = (parseFloat(cCs.paddingRight) || 0) + (parseFloat(cCs.borderRightWidth) || 0);
      clipRight = Math.min(clipRight, cRect.right - canvasRect.left - Math.max(2, cPadR - 6));
    }
    if (align === "left" && el.parentElement) {
      const pCs = win.getComputedStyle(el.parentElement);
      if (pCs.display.includes("flex") || pCs.display.includes("grid")) {
        const refRight = Math.max(boxRect.right, rect.left + rect.width);
        const refBottom = rect.top + rect.height;
        for (const sib of el.parentElement.children) {
          if (sib === el) continue;
          const sRect = sib.getBoundingClientRect();
          if (sRect.width < 1 || sRect.height < 1) continue;
          const vOverlap = Math.min(refBottom, sRect.bottom) - Math.max(rect.top, sRect.top);
          if (vOverlap > 4 && sRect.left >= refRight - 2) {
            clipRight = Math.min(clipRight, sRect.left - canvasRect.left - 2);
          }
        }
      }
    }
    // 硬底线：绝不允许防碰撞裁剪把单行文本框砍得比文字实测宽还窄
    const minSafeW = isSingleLine
      ? Math.ceil(tightRect.width * 1.12 + 6)
      : Math.ceil(Math.max(rect.width, tightRect.width) + 2);
    const canvasMaxW = Math.max(12, 1276 - rawX);
    const maxW = Math.min(canvasMaxW, Math.max(minSafeW, clipRight - rawX));
    const finalW = Math.min(maxW, targetW);

    const targetY =
      valign === "middle" && isSingleLine && hasVisibleBox && !hasLeadingVisual
        ? boxRect.top - canvasRect.top
        : !isSingleLine && hasVisibleBox && !hasLeadingVisual
          ? Math.max(boxRect.top - canvasRect.top + 1, rect.top - canvasRect.top - 2)
          : rect.top - canvasRect.top - (valign === "middle" ? extraH / 2 : 1);
    const targetH =
      valign === "middle" && isSingleLine && hasVisibleBox && !hasLeadingVisual
        ? Math.max(boxRect.height, tightRect.height + extraH)
        : !isSingleLine && hasVisibleBox && !hasLeadingVisual
          ? Math.max(rect.height + 6, boxRect.height - Math.max(2, padT + padB - 4))
          : rect.height + extraH;

    items.push({
      el,
      x: +rawX.toFixed(2),
      y: +Math.max(0, targetY).toFixed(2),
      w: +finalW.toFixed(2),
      h: +targetH.toFixed(2),
      align,
      valign,
      lineHeightRatio,
      runs,
      isSingleLine,
    });
  }

  // 兜底扫尾：捕获所有未被 visited 覆盖的裸文本节点（例如 <li><span style="display:inline-flex">1</span> 正文…</li>）
  const handledTextNodes = new Set();
  function isCoveredByVisited(node) {
    let p = node.parentElement;
    while (p && p !== slide) {
      if (visited.has(p)) return true;
      p = p.parentElement;
    }
    return false;
  }

  const strayWalker = doc.createTreeWalker(slide, 4 /* NodeFilter.SHOW_TEXT */);
  const strayNodes = [];
  while (strayWalker.nextNode()) {
    const tn = strayWalker.currentNode;
    if (!tn.textContent || !tn.textContent.trim()) continue;
    const parent = tn.parentElement;
    if (!parent || parent.closest("svg, style, script")) continue;
    if (skipTables && parent.closest("table")) continue;
    if (isCoveredByVisited(tn)) continue;
    const pcs = win.getComputedStyle(parent);
    if (pcs.display === "none" || pcs.visibility === "hidden" || parseFloat(pcs.opacity) === 0) continue;
    strayNodes.push(tn);
  }

  for (const tn of strayNodes) {
    if (handledTextNodes.has(tn)) continue;
    const groupParent = tn.parentElement;
    const groupNodes = [tn];
    handledTextNodes.add(tn);

    // 合并同一父容器下紧邻的未访问文本/纯 inline 节点，避免一句话被拆成碎块
    let next = tn.nextSibling;
    while (next) {
      if (next.nodeType === 3) {
        if (next.textContent && next.textContent.trim() && !isCoveredByVisited(next)) {
          groupNodes.push(next);
          handledTextNodes.add(next);
        }
        next = next.nextSibling;
      } else if (next.nodeType === 1 && isInlineTag(next) && !visited.has(next) && !next.closest("svg")) {
        const subW = doc.createTreeWalker(next, 4);
        let hasSub = false;
        while (subW.nextNode()) {
          if (subW.currentNode.textContent && subW.currentNode.textContent.trim()) {
            handledTextNodes.add(subW.currentNode);
            hasSub = true;
          }
        }
        if (hasSub) groupNodes.push(next);
        next = next.nextSibling;
      } else {
        break;
      }
    }

    const rawRuns = [];
    let minL = Infinity, minT = Infinity, maxR = -Infinity, maxB = -Infinity;
    const range = doc.createRange();
    for (const gn of groupNodes) {
      collectRuns(gn, rawRuns);
      range.selectNodeContents(gn);
      const r = range.getBoundingClientRect();
      if (r.width > 0 && r.height > 0) {
        if (r.left < minL) minL = r.left;
        if (r.top < minT) minT = r.top;
        if (r.right > maxR) maxR = r.right;
        if (r.bottom > maxB) maxB = r.bottom;
      }
    }
    const runs = trimRuns(rawRuns);
    if (!runs.length || !Number.isFinite(minL)) continue;
    const cs = win.getComputedStyle(groupParent);
    const fs = parseFloat(cs.fontSize) || 14;
    const lh = parseFloat(cs.lineHeight);
    const lineHeightRatio = Number.isFinite(lh) ? +(lh / fs).toFixed(2) : 1.45;
    const rectW = maxR - minL;
    const rectH = maxB - minT;
    const extraW = rectH < fs * 1.9 ? 10 : 6;
    items.push({
      x: +(minL - canvasRect.left - 1).toFixed(2),
      y: +(minT - canvasRect.top - 1).toFixed(2),
      w: +(rectW + extraW).toFixed(2),
      h: +(rectH + 4).toFixed(2),
      align: cs.textAlign === "center" ? "center" : cs.textAlign === "right" ? "right" : "left",
      lineHeightRatio,
      runs,
    });
  }

  slide.querySelectorAll("svg text").forEach((t) => {
    const txt = (t.textContent || "").trim();
    if (!txt) return;
    const rect = t.getBoundingClientRect();
    if (rect.width < 1 || rect.height < 1) return;
    const cs = win.getComputedStyle(t);
    const fs = parseFloat(t.getAttribute("font-size") || cs.fontSize || "12");
    const anchor = t.getAttribute("text-anchor") || "start";
    const hex = rgbToHex(t.getAttribute("fill") || cs.fill || "#0F1F38");
    const padX = 6;
    items.push({
      x: +(rect.left - canvasRect.left - padX).toFixed(2),
      y: +(rect.top - canvasRect.top - 2).toFixed(2),
      w: +(rect.width + padX * 2).toFixed(2),
      h: +(rect.height + 4).toFixed(2),
      align: anchor === "middle" ? "center" : "left",
      valign: "middle",
      lineHeightRatio: 1.15,
      runs: [{
        text: txt,
        color: hex,
        fontSizePx: fs,
        bold: parseInt(t.getAttribute("font-weight") || cs.fontWeight || "600", 10) >= 600,
        isMono: (t.getAttribute("font-family") || "").toLowerCase().includes("mono"),
      }],
    });
  });

  return items;
}

export async function compileHtmlToEditablePptx(
  htmlString,
  { onProgress, maxSlides = MAX_SLIDES, exportMode = "vector" } = {}
) {
  if (!window.PptxGenJS) throw new Error("PptxGenJS 未加载");
  const isVectorMode = exportMode !== "raster";

  const report = (msg) => { if (onProgress) onProgress(msg); };
  report(isVectorMode ? "正在准备离屏画布（全元素原生可编辑模式）…" : "正在准备离屏 16:9 画布…");

  const vendorUrl = new URL("vendor/html-to-image.js", window.location.href).href;
  const injectCss = `
<style>
  html, body { width: 1280px !important; height: 720px !important; margin: 0 !important; padding: 0 !important; background: #ffffff !important; overflow: hidden !important; }
  .deck-stage { width: 1280px !important; height: 720px !important; display: block !important; }
  .deck-canvas { transform: none !important; border-radius: 0 !important; box-shadow: none !important; width: 1280px !important; height: 720px !important; }
  .deck-canvas > .slide:not(.is-active), .slide:not(.is-active) { display: none !important; visibility: hidden !important; opacity: 0 !important; pointer-events: none !important; }
  .deck-canvas > .slide.is-active, .slide.is-active { display: flex !important; position: absolute !important; inset: 0 !important; width: 1280px !important; height: 720px !important; }
  .deck-hud, .deck-controls, .notes-drawer, .overview-overlay { display: none !important; }
  .is-text-transparent, .is-text-transparent * {
    color: transparent !important;
    text-shadow: none !important;
  }
  .is-text-transparent svg text,
  .is-text-transparent svg tspan {
    fill: transparent !important;
    stroke: transparent !important;
    opacity: 0 !important;
    visibility: hidden !important;
  }
  .slide.is-autofit-1 { padding-top: 20px !important; padding-bottom: 36px !important; gap: 8px !important; }
  .slide.is-autofit-1:has(.pe-header) { padding-top: 0 !important; padding-bottom: 0 !important; gap: 0 !important; }
  .slide.is-autofit-1 .pe-header { height: 54px !important; }
  .slide.is-autofit-1 .pe-body { padding: 12px 36px 10px !important; gap: 8px !important; }
  .slide.is-autofit-1 .pe-footer { height: 36px !important; }
  .slide.is-autofit-1 .pe-card, .slide.is-autofit-1 .pe-panel-body { padding: 9px 12px !important; gap: 6px !important; }
  .slide.is-autofit-1 .g1-header, .slide.is-autofit-1 .gv2-header { padding-bottom: 8px !important; margin-bottom: 8px !important; }
  .slide.is-autofit-1 .g1-banner, .slide.is-autofit-1 .gv2-banner, .slide.is-autofit-1 .pe-banner { padding: 8px 14px !important; margin-bottom: 8px !important; }
  .slide.is-autofit-1 .g1-roadmap-bar { padding: 7px 14px !important; margin-top: 6px !important; gap: 4px !important; }
  .slide.is-autofit-1 .g1-card, .slide.is-autofit-1 .gv2-card { padding: 9px 13px !important; gap: 6px !important; }
  .slide.is-autofit-1 .g1-card-head, .slide.is-autofit-1 .gv2-card-head, .slide.is-autofit-1 .pe-card-head { margin-bottom: 4px !important; padding-bottom: 5px !important; }
  .slide.is-autofit-2 .g1-card, .slide.is-autofit-2 .g1-panel, .slide.is-autofit-2 .gv2-card, .slide.is-autofit-2 .gv2-panel, .slide.is-autofit-2 .pe-card, .slide.is-autofit-2 .pe-panel, .slide.is-autofit-2 .pe-table { font-size: 92% !important; }
  .slide.is-autofit-2 .g1-kv-row, .slide.is-autofit-2 .g1-kv-val, .slide.is-autofit-2 .g1-body-text, .slide.is-autofit-2 .g1-calc-box, .slide.is-autofit-2 .g1-list li, .slide.is-autofit-2 .gv2-kv-row, .slide.is-autofit-2 .gv2-kv-val, .slide.is-autofit-2 .gv2-body-text, .slide.is-autofit-2 .gv2-calc-box { font-size: 12px !important; line-height: 1.38 !important; }
  .slide.is-autofit-3 .g1-kv-row, .slide.is-autofit-3 .g1-kv-val, .slide.is-autofit-3 .g1-body-text, .slide.is-autofit-3 .g1-calc-box, .slide.is-autofit-3 .g1-list li, .slide.is-autofit-3 .gv2-kv-row, .slide.is-autofit-3 .gv2-kv-val, .slide.is-autofit-3 .gv2-body-text, .slide.is-autofit-3 .gv2-calc-box { font-size: 11.2px !important; line-height: 1.32 !important; }
  .slide.is-autofit-3 .g1-card-title, .slide.is-autofit-3 .gv2-card-title { font-size: 13.5px !important; }
  .slide.is-autofit-3 .g1-metric-bar, .slide.is-autofit-3 .gv2-metric-bar { padding: 4px 10px !important; font-size: 11.5px !important; }
  .slide.is-autofit-4 .g1-kv-row, .slide.is-autofit-4 .g1-kv-val, .slide.is-autofit-4 .g1-body-text, .slide.is-autofit-4 .g1-calc-box, .slide.is-autofit-4 .g1-list li, .slide.is-autofit-4 .gv2-kv-row, .slide.is-autofit-4 .gv2-kv-val, .slide.is-autofit-4 .gv2-body-text, .slide.is-autofit-4 .gv2-calc-box { font-size: 10.5px !important; line-height: 1.28 !important; }
</style>
<script src="${vendorUrl}"></script>
</head>`;

  const preparedHtml = htmlString.includes("</head>")
    ? htmlString.replace("</head>", injectCss)
    : `<head>${injectCss}${htmlString}`;

  const iframe = document.createElement("iframe");
  // 不能使用 visibility:hidden 或移出视口，否则部分浏览器/安卓机不会触发 iframe 内 requestAnimationFrame
  iframe.style.cssText =
    "position:fixed;left:0;top:0;width:1280px;height:720px;border:0;opacity:0.001;pointer-events:none;z-index:-1;";
  document.body.appendChild(iframe);

  try {
    await new Promise((resolve, reject) => {
      const timer = setTimeout(() => reject(new Error("离屏画布加载超时")), 15000);
      iframe.onload = () => { clearTimeout(timer); resolve(); };
      iframe.srcdoc = preparedHtml;
    });

    const win = iframe.contentWindow;
    const doc = iframe.contentDocument;
    if (!win.htmlToImage) {
      throw new Error("离屏画布内 html-to-image 未就绪");
    }

    const canvasEl = doc.querySelector(".deck-canvas") || doc.body;
    const allSlides = Array.from(doc.querySelectorAll(".slide"));
    if (!allSlides.length) {
      throw new Error("未在 HTML 中检测到 .slide 页面节点");
    }

    const slides = allSlides.slice(0, maxSlides);
    const pptx = new window.PptxGenJS();
    pptx.layout = "LAYOUT_WIDE";
    pptx.title = "格力精工蓝重排演示文稿";
    pptx.author = "gree-ppt-mobile";

    const pxToIn = (px) => +(px / 96).toFixed(4);
    const pxToPt = (px) => +(px * 0.75).toFixed(2);
    const previewImages = [];
    let totalTextBoxes = 0;
    let totalShapes = 0;
    let totalTables = 0;
    let totalSvgs = 0;

    function buildPptTextParts(runs) {
      const textParts = [];
      let pendingBreak = false;
      for (const r of runs) {
        if (r.isBreak) {
          if (textParts.length > 0 && !textParts[textParts.length - 1].options.breakLine) {
            textParts[textParts.length - 1].options.breakLine = true;
          } else {
            pendingBreak = true;
          }
          continue;
        }
        const part = {
          text: r.text,
          options: {
            fontFace: r.isMono ? "Consolas" : "Microsoft YaHei",
            fontSize: Math.max(7.5, pxToPt(r.fontSizePx)),
            color: r.color,
            bold: Boolean(r.bold),
          },
        };
        if (pendingBreak) {
          textParts.push({
            text: "",
            options: {
              fontFace: part.options.fontFace,
              fontSize: part.options.fontSize,
              color: part.options.color,
              breakLine: true,
            },
          });
          pendingBreak = false;
        }
        textParts.push(part);
      }
      return textParts;
    }

    async function renderCanvasToPng(pixelRatio) {
      const svgDataUrl = await win.htmlToImage.toSvg(canvasEl, {
        width: 1280,
        height: 720,
        backgroundColor: "#ffffff",
        skipFonts: true,
      });
      return new Promise((resolve, reject) => {
        const img = new Image();
        img.onload = () => {
          const c = document.createElement("canvas");
          c.width = 1280 * pixelRatio;
          c.height = 720 * pixelRatio;
          const ctx = c.getContext("2d");
          ctx.fillStyle = "#ffffff";
          ctx.fillRect(0, 0, c.width, c.height);
          ctx.drawImage(img, 0, 0, c.width, c.height);
          resolve(c.toDataURL("image/png"));
        };
        img.onerror = () => reject(new Error("SVG 转 PNG 底板失败"));
        img.src = svgDataUrl;
      });
    }

    function normalizeAndFitSlide(slideEl) {
      // 1. 纠偏「行内块小标签 + 多行折行裸文本」导致的 PPTX 叠字，自动规整为双列 Flex 行
      const blocks = Array.from(slideEl.querySelectorAll("div, p, li"));
      for (const blk of blocks) {
        if (blk.closest("svg")) continue;
        const bcs = win.getComputedStyle(blk);
        if (bcs.display.includes("flex") || bcs.display.includes("grid") || bcs.display === "inline") continue;
        const meaningful = Array.from(blk.childNodes).filter(
          (n) => n.nodeType === 1 || (n.nodeType === 3 && n.textContent && n.textContent.trim().length > 0)
        );
        if (meaningful.length < 2 || meaningful[0].nodeType !== 1) continue;
        const badge = meaningful[0];
        const badgeTag = badge.tagName.toLowerCase();
        if (badgeTag === "svg" || badgeTag === "br") continue;
        const bdgCs = win.getComputedStyle(badge);
        if (bdgCs.display !== "inline-block" && bdgCs.display !== "inline-flex") continue;
        const badgeRect = badge.getBoundingClientRect();
        if (badgeRect.width < 16 || badgeRect.width > 130 || badgeRect.height < 12) continue;
        const hasBox =
          (bdgCs.backgroundColor && bdgCs.backgroundColor !== "rgba(0, 0, 0, 0)" && bdgCs.backgroundColor !== "transparent") ||
          (parseFloat(bdgCs.borderTopWidth) || 0) > 0;
        if (!hasBox) continue;

        const trailing = meaningful.slice(1);
        const hasBlockTail = trailing.some(
          (n) => n.nodeType === 1 && !["span", "strong", "b", "em", "i", "code", "small", "br"].includes(n.tagName.toLowerCase())
        );
        if (hasBlockTail) continue;

        const range = doc.createRange();
        const rects = [];
        for (const tn of trailing) {
          range.selectNodeContents(tn);
          for (const r of Array.from(range.getClientRects())) {
            if (r.width > 1 && r.height > 1) rects.push(r);
          }
        }
        if (rects.length < 2) continue;
        const minLeft = Math.min(...rects.map((r) => r.left));
        if (rects[0].left > badgeRect.left + badgeRect.width * 0.6 && minLeft < badgeRect.left + badgeRect.width * 0.6) {
          blk.style.display = "flex";
          blk.style.alignItems = "flex-start";
          blk.style.gap = "6px";
          badge.style.flexShrink = "0";
          const wrap = doc.createElement("span");
          wrap.style.flex = "1";
          wrap.style.minWidth = "0";
          for (const tn of trailing) wrap.appendChild(tn);
          blk.appendChild(wrap);
        }
      }

      // 1.4 窄面板顶栏防折行/防碰签：如果中间窄面板（如 .g1-arch-stage 中 0.72fr）标题被标签挤成多行或撞到右侧短签，优先隐藏冗余短签并微缩字号，保持左右顶栏等高单行
      slideEl.querySelectorAll(".g1-panel-head").forEach((head) => {
        const titleEl = head.querySelector(".g1-panel-title");
        if (!titleEl) return;
        const tagEl = head.querySelector(".g1-panel-tag");
        const tcs = win.getComputedStyle(titleEl);
        const tFs = parseFloat(tcs.fontSize) || 15;
        const isTooTight = () => {
          const hRect = head.getBoundingClientRect();
          const tRect = titleEl.getBoundingClientRect();
          const tagVis = tagEl && win.getComputedStyle(tagEl).display !== "none";
          const hitTag = tagVis && tRect.right > tagEl.getBoundingClientRect().left - 4;
          return (
            head.scrollWidth > head.clientWidth + 2 ||
            tRect.right > hRect.right - 8 ||
            hitTag ||
            tRect.height > tFs * 1.85
          );
        };
        if (!isTooTight()) return;
        if (tagEl && head.getBoundingClientRect().width < 320) {
          tagEl.style.display = "none";
        }
        if (isTooTight()) {
          titleEl.style.fontSize = `${Math.max(12.5, +(tFs * 0.88).toFixed(1))}px`;
        }
      });

      // 1.5 水平防撑破：长文本流程节点/单行胶囊文字超出自身圆角框时，自动微缩字号或允许安全换行，杜绝文字冲出边框
      slideEl.querySelectorAll(".g1-flow-node, .g1-pill, .g1-key-tag, .g1-panel-tag, .g1-formula-chip, .gv2-flow-node, .gv2-fnode, .gv2-tag, .gv2-pill, .gv2-key-tag, .gv2-panel-tag").forEach((node) => {
        if (node.closest("svg") || node.clientWidth < 12) return;
        if (node.scrollWidth <= node.clientWidth + 2) return;
        const ncs = win.getComputedStyle(node);
        const curFs = parseFloat(ncs.fontSize) || 11.5;
        node.style.paddingLeft = "4px";
        node.style.paddingRight = "4px";
        if (node.scrollWidth > node.clientWidth + 2 && curFs > 10) {
          node.style.fontSize = `${Math.max(10, +(curFs * 0.88).toFixed(1))}px`;
        }
        if (node.scrollWidth > node.clientWidth + 2) {
          node.style.whiteSpace = "normal";
          node.style.lineHeight = "1.28";
          node.style.paddingTop = "5px";
          node.style.paddingBottom = "5px";
        }
      });

      // 1.8 修复竖排 Flex 兄弟碰撞（例如右侧上半区 4 条内容溢出盖到下半区标题上，而下半区底部还空着一大块）
      const fixFlexColumnCollisions = () => {
        let fixedAny = false;
        const flexCols = Array.from(slideEl.querySelectorAll("*")).filter((el) => {
          if (el.closest("svg") || el.children.length < 2) return false;
          const cs = win.getComputedStyle(el);
          return cs.display.includes("flex") && cs.flexDirection === "column";
        });
        for (const col of flexCols) {
          const children = Array.from(col.children).filter((c) => {
            const ccs = win.getComputedStyle(c);
            return ccs.display !== "none" && ccs.position !== "absolute" && ccs.position !== "fixed";
          });
          if (children.length < 2) continue;
          const hasOverflowChild = children.some((c) => c.scrollHeight > c.clientHeight + 2);
          let hasSiblingOverlap = false;
          for (let i = 0; i < children.length - 1; i++) {
            const r1 = children[i].getBoundingClientRect();
            const r2 = children[i + 1].getBoundingClientRect();
            const visualBottom = r1.top + Math.max(r1.height, children[i].scrollHeight);
            if (visualBottom > r2.top + 2) {
              hasSiblingOverlap = true;
              break;
            }
          }
          if (hasOverflowChild || hasSiblingOverlap) {
            for (const c of children) {
              const isOver = c.scrollHeight > c.clientHeight + 2;
              if (!isOver) {
                c.style.flex = "0 0 auto";
                c.style.minHeight = "auto";
              } else {
                c.style.flex = "1 1 auto";
                c.style.minHeight = "0";
              }
            }
            fixedAny = true;
          }
        }
        return fixedAny;
      };
      fixFlexColumnCollisions();

      // 2. 检测卡片/面板/任意裁切容器及竖排 Flex 溢出：先重平衡网格，再渐进压缩，最后对顽固溢出容器做局部微缩，彻底杜绝底板裁切与兄弟叠字
      const getOverflowContainers = () => {
        const result = [];
        const candidates = slideEl.querySelectorAll(
          ".g1-card, .g1-panel, .g1-panel-body, .g1-side-stack > *, .g1-issue-list, .g1-issue-item, .g1-flow-stage, .g1-matrix-6 > *, .g1-goals-row > *, .gv2-card, .gv2-panel, .gv2-panel-body, .gv2-side-stack > *, .gv2-issue-list, .gv2-issue-item, .gv2-matrix-6 > *, .gv2-goals-row > *"
        );
        const seen = new Set();
        const checkEl = (el) => {
          if (seen.has(el) || el.closest("svg")) return;
          seen.add(el);
          if (el.clientHeight < 20) return;
          if (el.scrollHeight > el.clientHeight + 2) result.push(el);
        };
        candidates.forEach(checkEl);
        // 兜底扫所有 AI 自定义的 overflow:hidden/clip 布局盒子与受限 Flex 子容器
        slideEl.querySelectorAll("div, section, article, ul").forEach((el) => {
          if (seen.has(el) || el.closest("svg") || el.clientHeight < 36) return;
          const ecs = win.getComputedStyle(el);
          const ov = ecs.overflowY;
          const pDisp = el.parentElement ? win.getComputedStyle(el.parentElement).display : "";
          const isFlexOrGridChild = pDisp.includes("flex") || pDisp.includes("grid");
          if ((ov === "hidden" || ov === "clip" || isFlexOrGridChild) && el.scrollHeight > el.clientHeight + 3) {
            seen.add(el);
            result.push(el);
          }
        });
        return result;
      };
      const isCardOverflowing = (el) => el.scrollHeight > el.clientHeight + 2;
      const hasAnyOverflow = () =>
        slideEl.scrollHeight > slideEl.clientHeight + 2 || getOverflowContainers().length > 0;

      if (!hasAnyOverflow()) return;

      const grids = Array.from(
        slideEl.querySelectorAll(".g1-grid-2, .g1-grid-3, .gv2-grid-2, .gv2-grid-3, .gv2-grid-4")
      );
      if (grids.length >= 2) {
        const overflowingGrids = grids.filter((g) =>
          Array.from(g.querySelectorAll(".g1-card, .g1-panel, .gv2-card")).some(isCardOverflowing)
        );
        if (overflowingGrids.length > 0 && overflowingGrids.length < grids.length) {
          for (const g of grids) {
            if (!overflowingGrids.includes(g)) {
              g.style.flex = "0 0 auto";
              g.style.minHeight = "auto";
            } else {
              g.style.flex = "1 1 auto";
            }
          }
        }
      }

      for (const level of [1, 2, 3, 4]) {
        if (!hasAnyOverflow()) break;
        slideEl.classList.add(`is-autofit-${level}`);
      }

      // 3. 局部精准紧缩兜底：若 AI 自定义类名在 autofit-4 后仍溢出，温和收紧该容器内部 gap / padding / 字号直到零裁切
      for (let round = 0; round < 5; round++) {
        const overflowing = getOverflowContainers();
        if (!overflowing.length && slideEl.scrollHeight <= slideEl.clientHeight + 2) break;
        const targets = overflowing.length ? overflowing : [slideEl];
        for (const box of targets) {
          const bcs = win.getComputedStyle(box);
          const curGap = parseFloat(bcs.rowGap || bcs.gap);
          if (Number.isFinite(curGap) && curGap > 3) {
            box.style.rowGap = `${Math.max(3, +(curGap * 0.78).toFixed(1))}px`;
          }
          const curPadT = parseFloat(bcs.paddingTop);
          const curPadB = parseFloat(bcs.paddingBottom);
          if (curPadT > 6) box.style.paddingTop = `${Math.max(6, +(curPadT * 0.82).toFixed(1))}px`;
          if (curPadB > 6) box.style.paddingBottom = `${Math.max(6, +(curPadB * 0.82).toFixed(1))}px`;

          box.querySelectorAll("*").forEach((ch) => {
            if (ch.closest("svg")) return;
            const ccs = win.getComputedStyle(ch);
            const g = parseFloat(ccs.rowGap || ccs.gap);
            if (Number.isFinite(g) && g > 3) {
              ch.style.rowGap = `${Math.max(2, +(g * 0.82).toFixed(1))}px`;
            }
            const pt = parseFloat(ccs.paddingTop);
            const pb = parseFloat(ccs.paddingBottom);
            if (pt > 4) ch.style.paddingTop = `${Math.max(3, +(pt * 0.84).toFixed(1))}px`;
            if (pb > 4) ch.style.paddingBottom = `${Math.max(3, +(pb * 0.84).toFixed(1))}px`;
            if (round >= 1) {
              const fs = parseFloat(ccs.fontSize);
              if (Number.isFinite(fs) && fs > 10.5) {
                ch.style.fontSize = `${Math.max(10.5, +(fs * 0.93).toFixed(2))}px`;
              }
              const lh = parseFloat(ccs.lineHeight);
              if (Number.isFinite(lh) && Number.isFinite(fs) && lh / fs > 1.24) {
                ch.style.lineHeight = `${Math.max(1.22, +((lh / fs) * 0.95).toFixed(2))}`;
              }
            }
          });
        }
      }
    }

    for (let idx = 0; idx < slides.length; idx++) {
      report(
        isVectorMode
          ? `正在生成第 ${idx + 1} / ${slides.length} 页（原生矢量形状 + 表格 + 文本）…`
          : `正在渲染第 ${idx + 1} / ${slides.length} 页（底板 + 可编辑文字）…`
      );
      allSlides.forEach((s, i) => {
        s.classList.toggle("is-active", i === idx);
        s.style.setProperty("display", i === idx ? "flex" : "none", "important");
      });

      // 等浏览器完成布局重排
      await new Promise((r) => setTimeout(r, 30));

      const slideEl = slides[idx];
      normalizeAndFitSlide(slideEl);
      await new Promise((r) => setTimeout(r, 20));
      const canvasRect = canvasEl.getBoundingClientRect();

      // 1. 截 1x 带字预览图供手机端滑动查看
      const previewUrl = await renderCanvasToPng(1);
      previewImages.push(previewUrl);

      // 2. 精确提取该页全部可编辑文本坐标与样式（矢量模式下跳过 <table> 内文本，交由原生表格承载）
      const items = extractSlideTextItems(doc, win, slideEl, canvasRect, { skipTables: isVectorMode });

      const pptSlide = pptx.addSlide();
      const mergedTextEls = new Set();

      if (isVectorMode) {
        // 3A. 全元素原生矢量模式：每个框体/色块/胶囊/线条/表格/SVG 均生成 PPT 原生独立对象
        const { bgColor, primitives } = extractSlideVectorScene(doc, win, slideEl, canvasRect);
        pptSlide.background = { color: bgColor };

        // 建立「元素 -> 单行居中叶节点文本」映射，实现胶囊/徽章/按钮「框字合一」
        const textByEl = new Map();
        for (const item of items) {
          if (item.el && item.isSingleLine && item.align === "center") {
            textByEl.set(item.el, item);
          }
        }

        for (const prim of primitives) {
          if (prim.type === "shape") {
            const wIn = Math.max(0.02, pxToIn(prim.w));
            const hIn = Math.max(0.02, pxToIn(prim.h));
            const shapeOpts = {
              x: Math.max(0, pxToIn(prim.x)),
              y: Math.max(0, pxToIn(prim.y)),
              w: wIn,
              h: hIn,
            };
            if (prim.fill) shapeOpts.fill = prim.fill;
            if (prim.line) shapeOpts.line = prim.line;
            if (prim.shadow) shapeOpts.shadow = prim.shadow;
            if (prim.shapeType === "roundRect" && prim.rectRadiusPx > 0) {
              const clampedRadPx = Math.min(prim.rectRadiusPx, Math.min(prim.w, prim.h) / 2);
              shapeOpts.rectRadius = pxToIn(clampedRadPx);
            }

            const atomicItem = prim.canMergeText && prim.sourceEl ? textByEl.get(prim.sourceEl) : null;
            if (atomicItem) {
              const textParts = buildPptTextParts(atomicItem.runs);
              if (textParts.length) {
                pptSlide.addText(textParts, {
                  ...shapeOpts,
                  shape: prim.shapeType,
                  align: "center",
                  valign: "middle",
                  margin: 0,
                  wrap: true,
                });
                mergedTextEls.add(prim.sourceEl);
                totalShapes++;
                totalTextBoxes++;
                continue;
              }
            }

            pptSlide.addShape(prim.shapeType, shapeOpts);
            totalShapes++;
          } else if (prim.type === "line") {
            const isHoriz = prim.w >= prim.h;
            pptSlide.addShape("line", {
              x: Math.max(0, pxToIn(prim.x)),
              y: Math.max(0, pxToIn(prim.y)),
              w: isHoriz ? Math.max(0.02, pxToIn(prim.w)) : 0,
              h: isHoriz ? 0 : Math.max(0.02, pxToIn(prim.h)),
              line: {
                color: prim.color,
                pt: prim.pt,
                ...(prim.dashType ? { dashType: prim.dashType } : {}),
              },
            });
            totalShapes++;
          } else if (prim.type === "table") {
            const tableRows = prim.rows.map((row) =>
              row.map((cell) => {
                const parts = buildPptTextParts(cell.runs);
                return {
                  text: parts.length ? parts : [{ text: "" }],
                  options: {
                    fill: cell.fill,
                    align: cell.align,
                    valign: "middle",
                    margin: [
                      pxToPt(cell.padT),
                      pxToPt(cell.padR),
                      pxToPt(cell.padB),
                      pxToPt(cell.padL),
                    ],
                    border: [
                      { pt: 0.5, color: "E6ECF5" },
                      { pt: 0, color: "FFFFFF" },
                      cell.borderBottom || { pt: 0.5, color: "E6ECF5" },
                      { pt: 0, color: "FFFFFF" },
                    ],
                  },
                };
              })
            );
            pptSlide.addTable(tableRows, {
              x: Math.max(0, pxToIn(prim.x)),
              y: Math.max(0, pxToIn(prim.y)),
              w: Math.max(0.5, pxToIn(prim.w)),
              colW: prim.colWidthsPx.map((cw) => pxToIn(cw)),
              rowH: prim.rowHeightsPx.map((rh) => pxToIn(rh)),
            });
            totalTables++;
          } else if (prim.type === "svg") {
            const png = await svgElementToTransparentPng(prim.svgEl, prim.w, prim.h);
            if (png) {
              pptSlide.addImage({
                data: png,
                x: Math.max(0, pxToIn(prim.x)),
                y: Math.max(0, pxToIn(prim.y)),
                w: Math.max(0.05, pxToIn(prim.w)),
                h: Math.max(0.05, pxToIn(prim.h)),
              });
              totalSvgs++;
            }
          }
        }
      } else {
        // 3B. 高保真整图底板模式：临时置透明，截 2K 无字精装底板
        slideEl.classList.add("is-text-transparent");
        const svgTexts = Array.from(slideEl.querySelectorAll("svg text, svg tspan"));
        const savedSvgAttrs = svgTexts.map((el) => ({
          el,
          vis: el.getAttribute("visibility"),
          op: el.getAttribute("opacity"),
          fill: el.getAttribute("fill"),
        }));
        svgTexts.forEach((el) => {
          el.setAttribute("visibility", "hidden");
          el.setAttribute("opacity", "0");
          el.setAttribute("fill", "none");
        });
        let bgDataUrl;
        try {
          await new Promise((r) => setTimeout(r, 30));
          bgDataUrl = await renderCanvasToPng(2);
        } finally {
          savedSvgAttrs.forEach(({ el, vis, op, fill }) => {
            if (vis === null) el.removeAttribute("visibility");
            else el.setAttribute("visibility", vis);
            if (op === null) el.removeAttribute("opacity");
            else el.setAttribute("opacity", op);
            if (fill === null) el.removeAttribute("fill");
            else el.setAttribute("fill", fill);
          });
          slideEl.classList.remove("is-text-transparent");
        }

        pptSlide.background = { color: "FFFFFF" };
        pptSlide.addImage({ data: bgDataUrl, x: 0, y: 0, w: 13.333, h: 7.5 });
      }

      // 4. 叠加其余原生可编辑文本框
      for (const item of items) {
        if (item.el && mergedTextEls.has(item.el)) continue;
        const textParts = buildPptTextParts(item.runs);
        if (!textParts.length) continue;

        const fontRuns = item.runs.filter((r) => !r.isBreak && r.fontSizePx);
        const maxFsPx = fontRuns.length ? Math.max(...fontRuns.map((r) => r.fontSizePx)) : 14;
        const lineSpacingPt = +(pxToPt(maxFsPx) * (item.lineHeightRatio || 1.4)).toFixed(2);

        pptSlide.addText(textParts, {
          x: Math.max(0, pxToIn(item.x)),
          y: Math.max(0, pxToIn(item.y)),
          w: Math.max(0.15, pxToIn(item.w)),
          h: Math.max(0.15, pxToIn(item.h)),
          align: item.align || "left",
          valign: item.valign || "top",
          margin: 0,
          wrap: true,
          lineSpacing: lineSpacingPt,
        });
        totalTextBoxes++;
      }

      const notes = slideEl.getAttribute("data-notes");
      if (notes) pptSlide.addNotes(notes);
    }

    report("正在打包生成可编辑 .pptx 文件…");
    const pptxBlob = await pptx.write({ outputType: "blob" });

    return {
      pptxBlob,
      previewImages,
      slideCount: slides.length,
      truncatedFrom: allSlides.length > maxSlides ? allSlides.length : 0,
      totalTextBoxes,
      totalShapes,
      totalTables,
      totalSvgs,
      exportMode: isVectorMode ? "vector" : "raster",
      htmlString,
    };
  } finally {
    iframe.remove();
  }
}
