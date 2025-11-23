import Resolver from "@forge/resolver";
import api, { route } from "@forge/api";
import PptxGenJS from "pptxgenjs";

const resolver = new Resolver();

/* ── Theme & Layout ── */
const PRIMARY_COLOR = "#07182d";
const CARD_BG = "#f9f9f9";
const CARD_BORDER = "#dddddd";
const TEXT_COLOR = "#333333";
const FONT_HEAD = "Calibri Light";
const FONT_BODY = "Calibri";

/* Banner */
const BANNER_X = 0.5,
  BANNER_Y = 0.3,
  BANNER_W = 9.0,
  BANNER_H = 0.6;
/* Card aligned to banner */
const CARD_X = 0.5,
  CARD_Y = 1.0,
  CARD_W = 9.0,
  CARD_H = 4.6;
const CARD_PAD_X = 0.3,
  CARD_PAD_Y = 0.3,
  CARD_RAD = 0.15;
const CONTENT_X = CARD_X + CARD_PAD_X;
const CONTENT_Y_TOP = CARD_Y + CARD_PAD_Y + 0.8;
const CONTENT_W = CARD_W - CARD_PAD_X * 2;
const CONTENT_Y_BOTTOM = CARD_Y + CARD_H - CARD_PAD_Y;

/* Pagination / spacing */
const LINE_SPACING_FACTOR = 1.5; // reverted to 1.5
const AVG_CHAR_WIDTH_FACTOR = 0.6;

/* Sizing controls */
const BASE_CONTENT_SCALE = 0.7;
const CONTENT_SCALE = BASE_CONTENT_SCALE * 1.1; // +10% on all content (except title & header)
const HEADER_SCALE = 0.85; // header area (Program + Health) −15%

/* Spacing tuning */
const BULLET_GAP_FACTOR = 0.4; // tighter bullets from previous version
const HEADING_REDUCE_GAP = 0.7; // 30% reduced top gap before headings

/* Extra padding for exec white box so it fully covers wrapped text */
const EXEC_PAD_TOP = 0.1;
const EXEC_PAD_BOTTOM = 0.12;

/* ── Fetch Page ── */
async function fetchPage(pageId) {
  try {
    const v2 = await api
      .asUser()
      .requestConfluence(
        route`/wiki/api/v2/pages/${pageId}?body-format=atlas_doc_format`
      );
    if (v2.ok) return await v2.json();
  } catch {}
  const v1 = await api
    .asUser()
    .requestConfluence(
      route`/wiki/rest/api/content/${pageId}?expand=body.storage,body.atlas_doc_format`
    );
  if (!v1.ok) throw new Error(`Confluence fetch failed: ${v1.status}`);
  return await v1.json();
}

/* ── Parsing ── */
function extractADFText(n) {
  if (!n) return "";
  if (n.type === "text") {
    let t = n.text || "";
    if (n.marks)
      for (const m of n.marks) {
        if (m.type === "strong") t = `**${t}**`;
        if (m.type === "em") t = `*${t}*`;
      }
    return t;
  }
  if (n.content) return n.content.map(extractADFText).join("");
  return "";
}
function parseADF(adf) {
  if (!adf?.content) return [];
  const out = [];
  for (const n of adf.content) {
    if (n.type === "heading")
      out.push({
        type: "heading",
        level: n.attrs?.level || 3,
        text: extractADFText(n),
      });
    else if (n.type === "paragraph") {
      const t = extractADFText(n);
      if (t.trim()) out.push({ type: "paragraph", text: t });
    } else if (n.type === "bulletList") {
      for (const li of n.content || [])
        out.push({ type: "bullet", text: extractADFText(li) });
    } else if (n.type === "orderedList") {
      let i = 1;
      for (const li of n.content || [])
        out.push({ type: "number", text: extractADFText(li), index: i++ });
    } else {
      const t = extractADFText(n);
      if (t.trim()) out.push({ type: "paragraph", text: t });
    }
  }
  return out;
}
function parseHTMLBody(h) {
  const c = h
    .replace(/<\/?(p|div|br)[^>]*>/gi, "\n")
    .replace(/<li[^>]*>/gi, "\n• ")
    .replace(/<\/li>/gi, "")
    .replace(/<h2[^>]*>/gi, "\n## ")
    .replace(/<h3[^>]*>/gi, "\n### ")
    .replace(/<[^>]+>/g, "")
    .replace(/\n{3,}/g, "\n\n");
  return c
    .split("\n")
    .map((l) => l.trim())
    .filter(Boolean)
    .map((t) => {
      if (t.startsWith("## "))
        return { type: "heading", level: 2, text: t.slice(3) };
      if (t.startsWith("### "))
        return { type: "heading", level: 3, text: t.slice(4) };
      if (t.startsWith("• ")) return { type: "bullet", text: t.slice(2) };
      if (/^\d+\.\s+/.test(t))
        return { type: "number", text: t.replace(/^\d+\.\s+/, ""), index: 1 };
      return { type: "paragraph", text: t };
    });
}

/* ── Matchers ── */
function stripMarks(s) {
  return (s || "")
    .replace(/^\s*[•\-–—]\s*/, "")
    .replace(/\*\*|__|\*|_/g, "")
    .trim();
}
function matchSummaryLine(s) {
  const m = stripMarks(s).match(/^summary\s*[:\-–—]\s*(.*)$/i);
  return m ? m[1].trim() : null;
}
function isSummaryLine(s) {
  return /^summary\s*[:\-–—]?/i.test(stripMarks(s));
}
function matchHealthLine(s) {
  const t = stripMarks(s);
  const hm = t.match(/^health\s*status\s*[:\-–—]?\s*(.*)$/i);
  if (hm && hm[1]) {
    const em = hm[1].match(/(🔴|🟡|🟢|⚪)\s*(Red|Yellow|Green|White)/i);
    if (em) return `${em[1]} ${em[2]}`;
  }
  return null;
}
function scanEmojiHealth(s) {
  const em = stripMarks(s).match(/(🔴|🟡|🟢|⚪)\s*(Red|Yellow|Green|White)/i);
  return em ? `${em[1]} ${em[2]}` : null;
}

/* ── Derive Program/Health ── */
function findProgramNameAndHealth(blocks) {
  let program = "Program Name",
    health = "⚪ White";
  for (const b of blocks) {
    const s = b.text || "";
    const p = matchSummaryLine(s);
    if (p && program === "Program Name") program = p;
    const h1 = matchHealthLine(s);
    if (h1 && health === "⚪ White") health = h1;
    if (health === "⚪ White") {
      const h2 = scanEmojiHealth(s);
      if (h2) health = h2;
    }
  }
  return { program, health };
}
function filterPrintableBlocks(blocks) {
  return blocks.filter((b) => {
    const s = b.text || "";
    if (isSummaryLine(s)) return false;
    if (/^health\s*status\s*[:\-–—]?/i.test(stripMarks(s))) return false;
    return true;
  });
}

/* ── Exec heading detection ── */
function isExecHeading(b) {
  return (
    b.type === "heading" &&
    /^(executive\s+summary\s+overview)\s*:?\s*$/i.test(stripMarks(b.text))
  );
}

/* ── Text/height utils ── */
function toSegs(t) {
  const segs = [],
    pattern = /(\*\*[^*]+\*\*)|(\*[^*]+\*)/g;
  let last = 0;
  for (const m of t.matchAll(pattern)) {
    if (m.index > last) segs.push({ text: t.slice(last, m.index) });
    const chunk = m[0],
      bold = chunk.startsWith("**"),
      italic = chunk.startsWith("*") && !bold;
    segs.push({ text: chunk.replace(/\*/g, ""), options: { bold, italic } });
    last = m.index + chunk.length;
  }
  if (last < t.length) segs.push({ text: t.slice(last) });
  return segs;
}
function estimateLines(t, f, w) {
  const cpl = Math.max(10, Math.floor((w * 72) / (AVG_CHAR_WIDTH_FACTOR * f)));
  return t
    .split(/\n+/)
    .map((p) => p.trim())
    .filter(Boolean)
    .reduce((a, p) => a + Math.max(1, Math.ceil(p.length / cpl)), 0);
}
const lineH = (fs) => (fs * LINE_SPACING_FACTOR) / 72.0;

/* Height estimation with your tuning */
function estBlockH(b, w) {
  let f = 12 * CONTENT_SCALE,
    top = 0.12; // paragraph baseline
  if (b.type === "heading") {
    f = (b.level === 2 ? 18 : 16) * CONTENT_SCALE;
    top = 0.22 * HEADING_REDUCE_GAP;
  }
  if (b.type === "execBox") {
    f = 12 * CONTENT_SCALE;
    top = 0.16;
  }
  if (b.type === "bullet" || b.type === "number") {
    top = 0.05 * BULLET_GAP_FACTOR;
  } // tighter bullets
  const lines = estimateLines(b.text, f, w);
  const height = lines * lineH(f) + top + (b.type === "execBox" ? 0.12 : 0);
  return { height, fontSize: f, addTop: top };
}

/* ── Shapes ── */
function banner(slide, headerText, contd = false) {
  slide.addShape("rect", {
    x: BANNER_X,
    y: BANNER_Y,
    w: BANNER_W,
    h: BANNER_H,
    fill: { color: PRIMARY_COLOR },
    line: { type: "none" },
  });
  slide.addText(contd ? `${headerText} (cont’d)` : headerText, {
    x: BANNER_X,
    y: BANNER_Y + 0.05,
    w: BANNER_W,
    h: BANNER_H - 0.1,
    fontFace: FONT_HEAD,
    fontSize: 20,
    color: "FFFFFF",
    align: "center",
  });
}
function card(slide) {
  slide.addShape("roundRect", {
    x: CARD_X,
    y: CARD_Y,
    w: CARD_W,
    h: CARD_H,
    fill: { color: CARD_BG },
    line: { color: CARD_BORDER, width: 1 },
    rectRadius: CARD_RAD,
    shadow: { type: "outer", color: "000000", blur: 2, offset: 1 },
  });
}
function cardHeader(slide, program, health) {
  // Divider reverted to original position
  slide.addShape("line", {
    x: CARD_X + CARD_PAD_X,
    y: CARD_Y + CARD_PAD_Y + 0.55, // original spacing restored
    w: CARD_W - CARD_PAD_X * 2,
    h: 0,
    line: { color: PRIMARY_COLOR, width: 2 },
  });
  slide.addText(program || "Program Name", {
    x: CARD_X + CARD_PAD_X,
    y: CARD_Y + CARD_PAD_Y,
    w: CARD_W * 0.65,
    h: 0.5,
    fontFace: FONT_HEAD,
    fontSize: 18 * HEADER_SCALE,
    color: PRIMARY_COLOR,
    bold: true,
  });
  slide.addText("Health Status", {
    x: CARD_X + CARD_W - CARD_PAD_X - 2.0,
    y: CARD_Y + CARD_PAD_Y - 0.1,
    w: 2.0,
    h: 0.25,
    fontFace: FONT_BODY,
    fontSize: 12 * HEADER_SCALE,
    color: PRIMARY_COLOR,
    bold: true,
    align: "right",
  });
  slide.addShape("roundRect", {
    x: CARD_X + CARD_W - CARD_PAD_X - 1.5,
    y: CARD_Y + CARD_PAD_Y + 0.15,
    w: 1.5,
    h: 0.28,
    fill: { color: "#EDEDED" },
    line: { type: "none" },
    rectRadius: 0.1,
  });
  slide.addText(health || "⚪ White", {
    x: CARD_X + CARD_W - CARD_PAD_X - 1.5,
    y: CARD_Y + CARD_PAD_Y + 0.15,
    w: 1.5,
    h: 0.28,
    fontFace: FONT_BODY,
    fontSize: 12 * HEADER_SCALE,
    color: PRIMARY_COLOR,
    bold: true,
    align: "center",
  });
}
function titleSlide(pptx, t) {
  const s = pptx.addSlide();
  s.addText(t, {
    x: 0.7,
    y: 3.1,
    w: 6.5,
    h: 1.6,
    fontFace: "CiscoSansTT Medium",
    fontSize: 36,
    color: PRIMARY_COLOR,
  });
  s.addText(
    new Date().toLocaleDateString("en-US", {
      day: "numeric",
      month: "long",
      year: "numeric",
    }),
    {
      x: 0.5,
      y: 5.25,
      w: 6.0,
      h: 0.3,
      fontFace: "CiscoSansTT",
      fontSize: 14,
      color: PRIMARY_COLOR,
    }
  );
}

/* ── Rendering (pagination unchanged) ── */
function renderBlocksToCardSlides(pptx, headerText, program, health, blocks) {
  let slide = pptx.addSlide();
  banner(slide, headerText, false);
  card(slide);
  cardHeader(slide, program, health);
  let y = CONTENT_Y_TOP;
  const newSlide = () => {
    slide = pptx.addSlide();
    banner(slide, headerText, true);
    card(slide);
    cardHeader(slide, program, health);
    y = CONTENT_Y_TOP;
  };

  let execAwaitNext = false; // after seeing the Exec heading, apply box to the next printable block

  for (let i = 0; i < blocks.length; i++) {
    const raw = blocks[i];

    // If current is the Exec heading: render it (do NOT skip), and arm the flag for the next content block
    const isExecHead = isExecHeading(raw);
    if (isExecHead) {
      // fall through to render the heading normally this iteration
    }

    // Decide the block to render (may be boxed if it's the first content after Exec heading)
    let block = raw;
    if (execAwaitNext) {
      const text = (block.text || "").trim();
      if (block.type === "heading" || text.length === 0) {
        // keep looking for the first printable content; skip this one
        if (isExecHead) {
          // if this branch is hit on the same iteration (shouldn't be, due to isExecHead short-circuit below),
          // we still want to render the exec heading; but since we handle rendering below, we won't skip here.
        } else {
          continue;
        }
      } else {
        block = { ...block, type: "execBox" };
        execAwaitNext = false;
      }
    }

    // If this iteration was the Exec heading, arm the flag for NEXT block after rendering
    if (isExecHead) {
      execAwaitNext = true;
    }

    const { height, fontSize, addTop } = estBlockH(block, CONTENT_W);
    if (
      y +
        height +
        (block.type === "execBox" ? EXEC_PAD_TOP + EXEC_PAD_BOTTOM : 0) >
      CONTENT_Y_BOTTOM
    )
      newSlide();

    y += addTop;

    const segs = toSegs(block.text);
    const opt = {
      x: CONTENT_X + (["bullet", "number"].includes(block.type) ? 0.2 : 0),
      y,
      w: CONTENT_W - (["bullet", "number"].includes(block.type) ? 0.2 : 0),
      h: Math.max(0.3, height - addTop),
      fontFace: block.type === "heading" ? FONT_HEAD : FONT_BODY,
      fontSize,
      color: block.type === "heading" ? PRIMARY_COLOR : TEXT_COLOR,
      valign: "top",
      wrap: true,
      lineSpacingMultiple: LINE_SPACING_FACTOR,
      shrinkText: false,
    };

    if (block.type === "execBox") {
      const boxY = y - EXEC_PAD_TOP;
      const boxH = Math.max(
        0.25,
        height - addTop + EXEC_PAD_TOP + EXEC_PAD_BOTTOM
      );
      slide.addShape("roundRect", {
        x: CONTENT_X,
        y: boxY,
        w: CONTENT_W,
        h: boxH,
        fill: { color: "#FFFFFF" },
        line: { color: CARD_BORDER, width: 0.75 },
        rectRadius: 0.08,
      });
      slide.addText(segs.length ? segs : block.text, {
        ...opt,
        color: PRIMARY_COLOR,
        bold: true,
      });
      y = boxY + boxH;
      continue;
    }

    if (block.type === "bullet") {
      slide.addText(segs.length ? segs : block.text, { ...opt, bullet: true });
    } else if (block.type === "number") {
      const n = [{ text: `${block.index}. `, options: { bold: true } }].concat(
        segs
      );
      slide.addText(n, opt);
    } else {
      slide.addText(segs.length ? segs : block.text, {
        ...opt,
        bold: block.type === "heading",
      });
    }

    y += Math.max(0.3, height - addTop);
  }
}

/* ── Resolver ── */
resolver.define("generate", async (ctx) => {
  const id =
    ctx.extension?.content?.id ||
    ctx?.payload?.pageId ||
    ctx?.context?.contentId;
  if (!id) throw new Error("Missing pageId");

  const pj = await fetchPage(id);
  const rawTitle = pj.title || "Weekly Summary";
  const cleanedTitle = rawTitle.replace(/\s*20\d{2}.*/g, "").trim(); // remove trailing date starting with 20

  let blocks = [];
  if (pj.body?.atlas_doc_format?.value) {
    const adf = JSON.parse(pj.body.atlas_doc_format.value);
    blocks = parseADF(adf);
  } else if (pj.body?.storage?.value) {
    blocks = parseHTMLBody(pj.body.storage.value);
  } else {
    blocks = [{ type: "paragraph", text: "No readable content found." }];
  }

  const { program, health } = findProgramNameAndHealth(blocks);
  const printable = filterPrintableBlocks(blocks);

  const pptx = new PptxGenJS();
  pptx.layout = "LAYOUT_16x9";
  titleSlide(pptx, cleanedTitle);
  renderBlocksToCardSlides(pptx, cleanedTitle, program, health, printable);

  const base64 = await pptx.write("base64");
  return {
    filename: `${cleanedTitle}.pptx`,
    base64,
    mime: "application/vnd.openxmlformats-officedocument.presentationml.presentation",
  };
});

export const handler = resolver.getDefinitions();
