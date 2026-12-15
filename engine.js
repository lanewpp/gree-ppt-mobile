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

    // 同步修正 gree 经典风页脚页码（例如 01 / 01 -> 01 / 03）
    out = out.replace(
      /(<div\s+class=["'][^"']*g1-footer-page[^"']*["'][^>]*>)[\s\S]*?(<\/div>)/i,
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

  const starterCss = theme === "gree" ? greeV1StarterCss : greeV2StarterCss;

  const styleGuide =
    theme === "gree"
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

  const systemPrompt = `你是顶级企业级 HTML PPT 视觉设计师，专精格力制造业精工蓝汇报排版。
${styleGuide}
${pagingRule}

【必须严格遵守的技术契约】
1. 系统会自动注入完整主题底盘 CSS、1280×720 画布外壳与翻页脚本：你**只需直接输出 <section class="slide" data-slide="N">...</section> 片段**（若确需极简微调样式，可在前面附一个不超过 25 行的 <style>...</style>）；**严禁输出 <!DOCTYPE html>、<html>、<head>、<body>、基础底盘 CSS 或 <script>**，不要输出任何解释文字。
2. 零外部 CDN：不得引入任何外网字体、脚本或图标链接；所有小图标和微图示全部用简洁内联 <svg> 实现。
3. 过滤原稿噪音：识图或解析原 PPT 时，自动忽略原页角落的页码数字（如 15）、汇报人署名/水印，不要把人名或页码塞进右上角胶囊；右上角 .gv2-tag / .g1-pill 只写凝练的页面定位标签（如「2026 全流程闭环优化」）。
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
          ? `正在用 ${theme} 风格排版第 ${pageNum} / ${total} 页…`
          : `正在用 ${theme} 风格排版截图…`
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

    return assembleGreeDeckHtml({
      starterCss,
      extraStyles: allExtraStyles,
      sections: allSections,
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
          ? `正在用 ${theme} 风格重排 PPTX 第 ${pageNum} / ${total} 页…`
          : `正在用 ${theme} 风格重排 PPTX…`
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

    return assembleGreeDeckHtml({
      starterCss,
      extraStyles: allExtraStyles,
      sections: allSections,
    });
  }

  // 模式 3：粘贴文案
  const userContent = `请将以下文案用 ${theme} 风格排版输出对应的 <section class="slide" data-slide="1">...</section> 片段：\n\n${text}`;

  onProgress(`正在用 ${theme} 风格生成排版…`);
  const raw = await invokeSingleRequest({
    openaiUserContent: userContent,
    anthropicUserContent: userContent,
    isImageRequest: false,
    maxTokens: resolveMaxTokens(splitMode === "split" ? "split" : "single"),
  });

  const { sections, extraStyles } = extractFragmentFromAiOutput(raw);
  return assembleGreeDeckHtml({
    starterCss,
    extraStyles,
    sections: sections.slice(0, MAX_SLIDES),
  });
}

/**
 * 3. 在离屏 iframe 中通用测量 DOM 文字坐标 + html-to-image 截 2K 无字底板 + PptxGenJS 本地合成可编辑 .pptx
 */
function extractSlideTextItems(doc, win, slide, canvasRect) {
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
    const container = el.closest(".g1-card, .g1-panel, .g1-banner, .g1-header, .g1-issue-item, .g1-flow-warn, .g1-calc-box, .gv2-card, .gv2-panel, .gv2-banner, .gv2-header, .gv2-issue-item, .gv2-flow-warn, .gv2-kv-row, .gv2-calc-box, .gv2-goal-card");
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
      x: +rawX.toFixed(2),
      y: +Math.max(0, targetY).toFixed(2),
      w: +finalW.toFixed(2),
      h: +targetH.toFixed(2),
      align,
      valign,
      lineHeightRatio,
      runs,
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

export async function compileHtmlToEditablePptx(htmlString, { onProgress, maxSlides = MAX_SLIDES } = {}) {
  if (!window.PptxGenJS) throw new Error("PptxGenJS 未加载");

  const report = (msg) => { if (onProgress) onProgress(msg); };
  report("正在准备离屏 16:9 画布…");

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
  .slide.is-autofit-1 .g1-header, .slide.is-autofit-1 .gv2-header { padding-bottom: 8px !important; margin-bottom: 8px !important; }
  .slide.is-autofit-1 .g1-banner, .slide.is-autofit-1 .gv2-banner { padding: 8px 14px !important; margin-bottom: 8px !important; }
  .slide.is-autofit-1 .g1-roadmap-bar { padding: 7px 14px !important; margin-top: 6px !important; gap: 4px !important; }
  .slide.is-autofit-1 .g1-card, .slide.is-autofit-1 .gv2-card { padding: 9px 13px !important; gap: 6px !important; }
  .slide.is-autofit-1 .g1-card-head, .slide.is-autofit-1 .gv2-card-head { margin-bottom: 4px !important; padding-bottom: 5px !important; }
  .slide.is-autofit-2 .g1-card, .slide.is-autofit-2 .g1-panel, .slide.is-autofit-2 .gv2-card, .slide.is-autofit-2 .gv2-panel { font-size: 92% !important; }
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
      report(`正在渲染第 ${idx + 1} / ${slides.length} 页（底板 + 可编辑文字）…`);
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

      // 2. 精确提取该页全部可编辑文本坐标与样式
      const items = extractSlideTextItems(doc, win, slideEl, canvasRect);

      // 3. 临时置透明，截 2K 无字精装底板（同时显式隐藏 SVG <text>/<tspan>，防止 html-to-image 序列化残留重影）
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

      // 4. 合成原生可编辑 PPTX 页
      const pptSlide = pptx.addSlide();
      pptSlide.background = { color: "FFFFFF" };
      pptSlide.addImage({ data: bgDataUrl, x: 0, y: 0, w: 13.333, h: 7.5 });

      for (const item of items) {
        const textParts = [];
        let pendingBreak = false;
        for (const r of item.runs) {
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
      htmlString,
    };
  } finally {
    iframe.remove();
  }
}
