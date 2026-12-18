// Builds the "RAG: what, why, when and six types" deck in GWC DATA.AI brand colours.
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const React = require("react");
const { renderToStaticMarkup } = require("react-dom/server");
const fa = require("react-icons/fa");
const path = require("path");
const { applyTheme } = require(process.env.APPLY_THEME);

const OUT = process.argv[2] || "deck.pptx";
const THEME = {
  name: "GWC DATA.AI",
  headFontFace: "Century Gothic",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F1530", lt1: "FFFFFF", dk2: "6E2B8B", lt2: "F5F0FA",
    accent1: "6E2B8B", accent2: "F16B66", accent3: "F89E61",
    accent4: "5762AF", accent5: "4296D1", accent6: "FDC25E",
    hlink: "4296D1", folHlink: "6E2B8B",
  },
};
const MUTED = "5E5670";       // secondary text on white
const LINE = "DCCFE8";        // connectors, empty rating dots
const CORAL_TINT = "FDEFEE";  // disadvantages card
const W = 13.333;

const GRAD = {
  warm: ["F16B66", "FDC25E"],
  cool: ["5762AF", "4296D1"],
  brand: ["6E2B8B", "5762AF"],
  coral: ["E2504B", "F89E61"],
};

// ---------- images ----------
const png = async (svg, w, h) => "image/png;base64," +
  (await sharp(Buffer.from(svg)).resize(w, h).png().toBuffer()).toString("base64");

function gradDef(id, [a, b]) {
  return `<linearGradient id="${id}" x1="0" y1="1" x2="1" y2="0">
    <stop offset="0" stop-color="#${a}"/><stop offset="1" stop-color="#${b}"/></linearGradient>`;
}

async function node(grad, Icon) {  // gradient circle (the logo's "node"), optional white icon
  const icon = Icon ? renderToStaticMarkup(React.createElement(Icon, { color: "#FFFFFF", size: 112 }))
    .replace("<svg ", '<svg x="72" y="72" ') : "";
  return png(`<svg xmlns="http://www.w3.org/2000/svg" width="256" height="256">
    <defs>${gradDef("g", GRAD[grad])}</defs><circle cx="128" cy="128" r="126" fill="url(#g)"/>${icon}</svg>`, 256, 256);
}

async function darkBackground(big) {  // deep purple gradient + the logo's network motif on the right
  const s = big ? 1 : 0.8;
  const nodes = [[1500, 300, 120, "w"], [1760, 140, 56, "w"], [1270, 620, 70, "c"], [1700, 760, 95, "c"], [1880, 470, 40, "w"]];
  const edges = [[0, 1], [0, 2], [0, 3], [3, 4], [1, 4], [2, 3]];
  const xy = n => [1920 - (1920 - n[0]) * s, n[1] * s + (1 - s) * 540];
  return png(`<svg xmlns="http://www.w3.org/2000/svg" width="1920" height="1080">
    <defs>
      <linearGradient id="bg" x1="0" y1="0" x2="1" y2="1">
        <stop offset="0" stop-color="#1B0A2C"/><stop offset=".55" stop-color="#3A1257"/><stop offset="1" stop-color="#27306E"/></linearGradient>
      ${gradDef("w", GRAD.warm)}${gradDef("c", GRAD.cool)}
    </defs>
    <rect width="1920" height="1080" fill="url(#bg)"/>
    ${edges.map(([a, b]) => { const [x1, y1] = xy(nodes[a]), [x2, y2] = xy(nodes[b]);
      return `<line x1="${x1}" y1="${y1}" x2="${x2}" y2="${y2}" stroke="#8B7BD8" stroke-opacity=".55" stroke-width="10"/>`; }).join("")}
    ${nodes.map(n => { const [x, y] = xy(n);
      return `<circle cx="${x}" cy="${y}" r="${n[2] * s + 14}" fill="#5762AF" fill-opacity=".9"/>
              <circle cx="${x}" cy="${y}" r="${n[2] * s}" fill="url(#${n[3]})"/>`; }).join("")}
  </svg>`, 1920, 1080);
}

// ---------- deck ----------
(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.author = "GWC DATA.AI";
  pres.company = "GWC DATA.AI";
  pres.title = "Retrieval-Augmented Generation: what, why, when and six types";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;

  const logo = path.join(__dirname, "logo.png");             // colour logo, 1600x429
  const logoWhite = path.join(__dirname, "brand", "Footer.png");  // white logo, 952x256
  const bgTitle = await darkBackground(true);

  pres.defineSlideMaster({
    title: "GWC Dark",
    background: { data: bgTitle },
    objects: [
      { image: { path: logoWhite, x: 0.8, y: 0.6, w: 2.6, h: 0.7, altText: "GWC DATA.AI logo" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.35, w: 7.6, h: 1.9, fontSize: 44, bold: true,
          color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.45, w: 7.2, h: 1.2, fontSize: 20,
          color: "E9DDF5", valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "GWC Content",
    background: { color: "FFFFFF" },
    margin: [0.5, 0.6, 0.5, 0.6],
    objects: [
      { image: { path: logo, x: 11.33, y: 0.42, w: 1.4, h: 0.375, altText: "GWC DATA.AI logo" } },
      { placeholder: { options: { name: "kicker", type: "body", x: 0.6, y: 0.36, w: 9, h: 0.3, fontSize: 12, bold: true,
          color: C.accent2, charSpacing: 2, margin: 0 }, text: "" } },
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.66, w: 10.4, h: 0.72, fontSize: 34, bold: true,
          color: C.text1, valign: "middle", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "tagline", type: "body", x: 0.6, y: 1.38, w: 11.5, h: 0.45, fontSize: 16,
          color: MUTED, margin: 0 }, text: "" } },
    ],
    slideNumber: { x: 12.33, y: 7.0, w: 0.4, h: 0.3, fontSize: 10, color: MUTED, align: "right" },
  });

  const content = (section, kicker, title, tagline) => {
    const s = pres.addSlide({ masterName: "GWC Content", sectionTitle: section });
    s.addText(kicker, { placeholder: "kicker" });
    s.addText(title, { placeholder: "title" });
    if (tagline) s.addText(tagline, { placeholder: "tagline" });
    return s;
  };
  const txt = (s, text, o) => s.addText(text, { isTextBox: true, margin: 0, fontFace: THEME.bodyFontFace, ...o });
  const card = (s, x, y, w, h, color, name) => s.addShape(pres.shapes.ROUNDED_RECTANGLE,
    { x, y, w, h, rectRadius: 0.14, fill: { color }, line: { type: "none" }, objectName: name });

  // ---------- 1. title ----------
  pres.addSection({ title: "Introduction" });
  let s = pres.addSlide({ masterName: "GWC Dark", sectionTitle: "Introduction" });
  s.addText("Retrieval-Augmented Generation", { placeholder: "title" });
  s.addText("What it is, why it matters, when to use it, and six RAG architectures compared", { placeholder: "body" });
  txt(s, "Enterprise AI Agents & Data Solutions", { x: 0.8, y: 6.55, w: 6, h: 0.35, fontSize: 12, color: "C9B8E0", charSpacing: 1 });
  s.addNotes("Welcome. Today: what Retrieval-Augmented Generation is, why it matters for enterprise AI, when to use it, and a tour of six RAG architectures, each with how it works, its strengths and its weaknesses.");

  // ---------- 2. what is RAG ----------
  s = content("Introduction", "FOUNDATIONS", "What is RAG?",
    "Retrieval-Augmented Generation: look up the facts first, then let the LLM answer from them");
  const flows = [
    { label: "Prepare once", sub: "Indexing", grad: "cool", y: 2.2, steps: [
      [fa.FaFileAlt, "Documents", "PDF, Word, web pages, tickets"],
      [fa.FaCut, "Chunk", "Split into small passages"],
      [fa.FaProjectDiagram, "Embed", "Turn each chunk into a vector"],
      [fa.FaDatabase, "Vector store", "Index for fast similarity search"]] },
    { label: "Every question", sub: "Answering", grad: "warm", y: 4.35, steps: [
      [fa.FaUserAlt, "Question", "A user asks in plain language"],
      [fa.FaSearch, "Retrieve", "Find the most relevant chunks"],
      [fa.FaLayerGroup, "Augment", "Add them to the LLM's prompt"],
      [fa.FaRobot, "Generate", "LLM answers, citing its sources"]] },
  ];
  const colX = [3.35, 5.75, 8.15, 10.55];
  for (const f of flows) {
    txt(s, f.label, { x: 0.6, y: f.y + 0.12, w: 2.3, h: 0.4, fontSize: 18, bold: true, color: C.text1, fontFace: THEME.headFontFace });
    txt(s, f.sub.toUpperCase(), { x: 0.6, y: f.y + 0.52, w: 2.3, h: 0.3, fontSize: 11, bold: true, color: f.grad === "warm" ? C.accent2 : C.accent4, charSpacing: 2 });
    for (let i = 0; i < 3; i++) s.addShape(pres.shapes.LINE, { x: colX[i] + 0.98, y: f.y + 0.42, w: 1.25, h: 0,
      line: { color: LINE, width: 2, endArrowType: "triangle" }, objectName: `${f.sub} arrow ${i + 1}` });
    for (const [i, [Icon, name, desc]] of f.steps.entries()) {
      s.addImage({ data: await node(f.grad, Icon), x: colX[i] + 0.04, y: f.y, w: 0.84, h: 0.84, altText: `${name} icon` });
      txt(s, name, { x: colX[i] - 0.48, y: f.y + 0.95, w: 1.9, h: 0.32, fontSize: 15, bold: true, color: C.text1, align: "center" });
      txt(s, desc, { x: colX[i] - 0.48, y: f.y + 1.27, w: 1.9, h: 0.5, fontSize: 12, color: MUTED, align: "center", valign: "top" });
    }
  }
  card(s, 0.6, 6.4, 12.13, 0.6, C.background2, "Key idea");
  txt(s, [{ text: "Key idea  ", options: { bold: true, color: C.accent1 } },
           { text: "The model stays the same; only what it reads changes. Update the documents, not the model.", options: { color: C.text1 } }],
    { x: 0.85, y: 6.4, w: 11.7, h: 0.6, fontSize: 15, valign: "middle" });
  s.addNotes("RAG has two halves. Once, we prepare the knowledge: split documents into chunks, embed them as vectors, and index them. Then for every question we retrieve the most relevant chunks, add them to the prompt, and the LLM generates an answer grounded in them.");

  // ---------- 3. why RAG ----------
  s = content("Introduction", "FOUNDATIONS", "Why RAG?",
    "LLMs are fluent but forgetful; RAG gives them your facts at the moment they answer");
  const why = [
    [fa.FaCalendarTimes, "Frozen knowledge", "Training data stops at a cutoff date", fa.FaSyncAlt, "Always current", "Update documents any time; no retraining"],
    [fa.FaGhost, "Confident hallucinations", "Invents plausible but false answers", fa.FaAnchor, "Grounded answers", "Responses are built from retrieved facts"],
    [fa.FaLock, "Blind to private data", "Never saw your policies, contracts or tickets", fa.FaBuilding, "Your data, your access", "Uses internal knowledge with your permissions"],
    [fa.FaQuestionCircle, "No sources", "Nothing to check the answer against", fa.FaQuoteRight, "Verifiable citations", "Every answer points to its source passage"],
  ];
  card(s, 0.6, 2.05, 5.6, 4.55, CORAL_TINT, "LLM alone card");
  card(s, 7.13, 2.05, 5.6, 4.55, C.background2, "LLM with RAG card");
  txt(s, "LLM on its own", { x: 0.95, y: 2.25, w: 5, h: 0.4, fontSize: 18, bold: true, color: "B23A36", fontFace: THEME.headFontFace });
  txt(s, "LLM + RAG", { x: 7.48, y: 2.25, w: 5, h: 0.4, fontSize: 18, bold: true, color: C.accent1, fontFace: THEME.headFontFace });
  s.addImage({ data: await node("warm", fa.FaArrowRight), x: 6.31, y: 3.97, w: 0.71, h: 0.71, altText: "arrow" });
  for (const [i, [I1, h1, d1, I2, h2, d2]] of why.entries()) {
    const y = 2.85 + i * 0.93;
    s.addImage({ data: await node("coral", I1), x: 0.95, y, w: 0.56, h: 0.56, altText: `${h1} icon` });
    txt(s, h1, { x: 1.68, y: y - 0.04, w: 4.3, h: 0.32, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d1, { x: 1.68, y: y + 0.27, w: 4.3, h: 0.32, fontSize: 13, color: MUTED });
    s.addImage({ data: await node("brand", I2), x: 7.48, y, w: 0.56, h: 0.56, altText: `${h2} icon` });
    txt(s, h2, { x: 8.21, y: y - 0.04, w: 4.3, h: 0.32, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d2, { x: 8.21, y: y + 0.27, w: 4.3, h: 0.32, fontSize: 13, color: MUTED });
  }
  txt(s, [{ text: "Bonus: ", options: { bold: true, color: C.accent1 } },
           { text: "far cheaper and faster to keep current than fine-tuning a model.", options: { color: MUTED } }],
    { x: 0.6, y: 6.72, w: 11, h: 0.32, fontSize: 14 });
  s.addNotes("Plain LLMs have four problems for enterprise use: frozen knowledge, hallucinations, no access to private data and no sources. RAG addresses each by retrieving facts at question time.");

  // ---------- 4. when to use RAG ----------
  s = content("Introduction", "FOUNDATIONS", "When should you use RAG?",
    "RAG shines when answers depend on knowledge the model doesn't have, or that keeps changing");
  card(s, 0.6, 2.05, 5.75, 4.9, C.background2, "Use RAG card");
  s.addImage({ data: await node("brand", fa.FaCheck), x: 0.9, y: 2.3, w: 0.5, h: 0.5, altText: "check icon" });
  txt(s, "Use RAG when…", { x: 1.55, y: 2.33, w: 4.5, h: 0.45, fontSize: 18, bold: true, color: C.text1, fontFace: THEME.headFontFace });
  const useWhen = [
    ["Answers must come from your own documents", "Policies, contracts, manuals, tickets"],
    ["Information changes often", "Prices, procedures, product specs"],
    ["People need to verify the answer", "Citations back to the source passage"],
    ["The knowledge is too big for one prompt", "Thousands of pages, many files"],
    ["Access must follow permissions", "Retrieve only what each user may see"],
  ];
  for (const [i, [h, d]] of useWhen.entries()) {
    const y = 3.05 + i * 0.76;
    s.addShape(pres.shapes.OVAL, { x: 0.98, y: y + 0.08, w: 0.16, h: 0.16, fill: { color: C.accent2 }, line: { type: "none" }, objectName: `dot ${i + 1}` });
    txt(s, h, { x: 1.35, y, w: 4.8, h: 0.32, fontSize: 15, bold: true, color: C.text1 });
    txt(s, d, { x: 1.35, y: y + 0.3, w: 4.8, h: 0.3, fontSize: 13, color: MUTED });
  }
  txt(s, "Consider something else when…", { x: 6.85, y: 2.08, w: 5.9, h: 0.45, fontSize: 18, bold: true, color: C.text1, fontFace: THEME.headFontFace });
  const instead = [
    [fa.FaPalette, "You need a new tone, format or skill", "Fine-tuning"],
    [fa.FaFileAlt, "A few short documents fit in the prompt", "Long-context prompting"],
    [fa.FaTable, "Questions over tables and databases", "Text-to-SQL / analytics"],
    [fa.FaFeatherAlt, "General knowledge or creative writing", "A plain LLM"],
  ];
  for (const [i, [Icon, sit, alt]] of instead.entries()) {
    const y = 2.75 + i * 1.05;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 6.85, y, w: 5.88, h: 0.86, rectRadius: 0.14, fill: { color: "FFFFFF" },
      line: { color: LINE, width: 1 }, objectName: `alternative ${i + 1} outline` });
    s.addImage({ data: await node("cool", Icon), x: 7.08, y: y + 0.18, w: 0.5, h: 0.5, altText: `${alt} icon` });
    txt(s, sit, { x: 7.78, y: y + 0.1, w: 4.8, h: 0.33, fontSize: 14, color: C.text1 });
    txt(s, [{ text: "→  ", options: { color: C.accent2, bold: true } }, { text: alt, options: { color: C.accent4, bold: true } }],
      { x: 7.78, y: y + 0.44, w: 4.8, h: 0.32, fontSize: 14 });
  }
  s.addNotes("Use RAG when the answer depends on your own, changing or permissioned knowledge and people need to check it. If you need a new style, fine-tune; if the material is tiny, just put it in the prompt; for databases use text-to-SQL.");

  // ---------- 5. types overview ----------
  pres.addSection({ title: "Types of RAG" });
  s = content("Types of RAG", "TYPES OF RAG", "Six RAG architectures",
    "From a simple baseline to self-checking and vectorless retrieval");
  const TYPES = [
    { n: "01", name: "Naive RAG", icon: fa.FaSearch, grad: "cool", color: "5762AF", calls: "1 LLM call",
      one: "Vector search, then answer. The simple baseline." },
    { n: "02", name: "Hybrid + Rerank", icon: fa.FaLayerGroup, grad: "cool", color: "4296D1", calls: "1 LLM call",
      one: "Keyword + vector search, reranked for precision." },
    { n: "03", name: "HyDE", icon: fa.FaLightbulb, grad: "brand", color: "6E2B8B", calls: "2 LLM calls",
      one: "Searches with a hypothetical answer, not the question." },
    { n: "04", name: "Corrective RAG", icon: fa.FaFilter, grad: "warm", color: "D9534F", calls: "2–4 LLM calls + web",
      one: "Grades what it found; falls back to web search." },
    { n: "05", name: "Self-RAG", icon: fa.FaSyncAlt, grad: "warm", color: "C8651B", calls: "3–10 LLM calls",
      one: "Checks relevance, grounding and usefulness, then retries." },
    { n: "06", name: "PageIndex", icon: fa.FaSitemap, grad: "brand", color: "A3337A", calls: "Multi-step agent",
      one: "Vectorless: an agent navigates a table-of-contents tree." },
  ];
  for (const [i, t] of TYPES.entries()) {
    const x = 0.6 + (i % 3) * 4.14, y = 2.05 + Math.floor(i / 3) * 2.45;
    card(s, x, y, 3.85, 2.2, C.background2, `${t.name} card`);
    s.addImage({ data: await node(t.grad, t.icon), x: x + 0.3, y: y + 0.3, w: 0.66, h: 0.66, altText: `${t.name} icon` });
    txt(s, t.n, { x: x + 2.7, y: y + 0.3, w: 0.85, h: 0.5, fontSize: 26, bold: true, color: LINE, align: "right", fontFace: THEME.headFontFace });
    txt(s, t.name, { x: x + 0.3, y: y + 1.05, w: 3.3, h: 0.36, fontSize: 17, bold: true, color: t.color, fontFace: THEME.headFontFace });
    txt(s, t.one, { x: x + 0.3, y: y + 1.42, w: 3.3, h: 0.5, fontSize: 13, color: C.text1, valign: "top" });
    txt(s, t.calls, { x: x + 0.3, y: y + 1.86, w: 3.3, h: 0.26, fontSize: 11, bold: true, color: MUTED });
  }
  s.addNotes("Six architectures, ordered roughly by sophistication. Each trades speed and cost for accuracy or flexibility. The next six slides cover how each works, its advantages and its disadvantages.");

  // ---------- 6-11. one slide per type ----------
  const DETAIL = {
    "Naive RAG": {
      tag: "Embed, search, answer: the baseline every RAG system builds on",
      steps: [["Chunk & embed", "Split documents into ~800-character chunks and embed each one"],
              ["Store", "Save the vectors in a vector store"],
              ["Retrieve top-k", "Embed the question and fetch the 4 nearest chunks"],
              ["Generate", "The LLM answers from those chunks in a single call"]],
      pros: ["Simplest and fastest: one LLM call, lowest cost", "Easy to build, explain and debug", "A baseline to measure every other method against"],
      cons: ["Always returns top-k chunks, even irrelevant ones, and answers from them", "Misses exact terms such as IDs, codes and names", "Nothing checks that the answer is correct"],
      best: "Prototypes, small clean knowledge bases, FAQs" },
    "Hybrid + Rerank": {
      tag: "Two searches beat one, and a reranker picks the winners",
      steps: [["Keyword search", "BM25 finds chunks that share the exact words (top 10)"],
              ["Semantic search", "Vector search finds chunks with the same meaning (top 10)"],
              ["Fuse", "Reciprocal Rank Fusion merges the two ranked lists"],
              ["Rerank", "A cross-encoder re-scores each chunk; keep the best 4"],
              ["Generate", "The LLM answers from the reranked chunks"]],
      pros: ["Catches exact terms and paraphrases alike", "Reranking noticeably lifts precision", "Still one LLM call: a strong production default"],
      cons: ["Two indexes to build and keep in sync", "The reranker adds latency and compute per query", "Still no check that the final answer is grounded"],
      best: "Production search over policies, product docs and manuals" },
    "HyDE": {
      tag: "Search with what a good answer would look like, not with the question",
      steps: [["Imagine", "The LLM writes a short hypothetical answer to the question"],
              ["Embed the guess", "Embed that passage instead of the short question"],
              ["Search", "Find the 10 chunks closest to the hypothetical answer"],
              ["Rerank", "Rerank against the real question to drop misleading matches"],
              ["Generate", "The LLM answers from the top chunks"]],
      pros: ["Bridges the gap between short questions and long documents", "Helps with vague or very brief queries", "Needs no training or labelled data"],
      cons: ["An extra LLM call makes it slower and costlier", "A wrong guess pulls retrieval off-track in niche or private domains", "Adds little for exact look-ups such as IDs or numbers"],
      best: "Conceptual and short questions in domains the LLM broadly knows" },
    "Corrective RAG": {
      tag: "Grade the retrieval, and correct it when it falls short",
      steps: [["Retrieve", "Hybrid search returns candidate chunks"],
              ["Grade", "The LLM marks each chunk as relevant or not"],
              ["Decide", "Correct: all relevant · Ambiguous: some · Incorrect: none"],
              ["Fill the gaps", "If not correct: rewrite the query and add web search results"],
              ["Generate", "The LLM answers from the filtered, corrected context"]],
      pros: ["Drops irrelevant chunks before they reach the LLM", "Falls back to the web when the knowledge base has no answer", "Reports the action it took, so behaviour is explainable"],
      cons: ["2–4 LLM calls plus web search: noticeably slower", "Web results are unvetted and may contradict your documents", "Queries leave your environment: risky for private or regulated data"],
      best: "Open-domain assistants and knowledge bases with gaps" },
    "Self-RAG": {
      tag: "The model reflects on every step before it answers",
      steps: [["Retrieve?", "Decide whether the question needs the documents at all"],
              ["Relevant?", "Retrieve, then keep only the chunks graded relevant"],
              ["Grounded?", "Generate, then check every claim is supported; regenerate if not"],
              ["Useful?", "Check the answer resolves the question; else rewrite and retry"],
              ["Return", "The best grounded answer after up to 3 rounds, with a trace"]],
      pros: ["Self-checks sharply reduce hallucinations", "Skips retrieval for greetings and general questions", "A full trace of every decision builds trust"],
      cons: ["Up to ~10 LLM calls: the highest latency and cost", "LLM judges can be wrong or inconsistent", "More prompts and loops to tune and debug"],
      best: "High-stakes answers: legal, finance, healthcare, compliance" },
    "PageIndex": {
      tag: "Vectorless retrieval: navigate the document like an expert instead of searching it",
      steps: [["Build the tree", "Each document becomes a tree of its sections and pages"],
              ["Read the structure", "An LLM agent scans the tree like a human scans a contents page"],
              ["Reason & navigate", "It decides which sections hold the answer and opens them"],
              ["Read the pages", "Fetches the full text of just those pages"],
              ["Answer", "Responds with page-level references"]],
      pros: ["No chunking or embeddings: document structure stays intact", "Reasoning-based retrieval excels on long, structured documents", "Answers trace back to exact pages"],
      cons: ["A multi-step agent: around 10 seconds per answer", "Managed cloud service: documents leave your environment, per-use cost", "PDF, Word and PowerPoint only; weaker for many small, messy files"],
      best: "Annual reports, contracts, regulatory filings, technical manuals" },
  };
  const NOTES = {
    "Naive RAG": "Naive RAG is the baseline: embed, retrieve the top-k chunks, answer. Fast and cheap, but it always uses its top-k chunks, relevant or not, so off-topic questions still get confident answers built from the wrong context.",
    "Hybrid + Rerank": "Hybrid search runs keyword (BM25) and vector search together and fuses them, then a cross-encoder reranks the candidates. It is the best single upgrade for production search, at the cost of extra infrastructure and some latency.",
    "HyDE": "HyDE asks the LLM to imagine an answer first, then searches with that imagined passage, because it looks more like the documents than a short question does. If the guess is wrong, the search drifts.",
    "Corrective RAG": "Corrective RAG grades retrieved chunks and chooses an action: answer from documents, or supplement with web search. Great for coverage gaps, but slower, and answers may come from outside your documents.",
    "Self-RAG": "Self-RAG adds reflection: should I retrieve, are these chunks relevant, is my answer grounded, is it useful. It is the most trustworthy and the most expensive.",
    "PageIndex": "PageIndex skips vectors entirely. It builds a table-of-contents tree per document, and an agent reasons over that tree to open the right pages, much like an analyst reading a report. Excellent on long structured documents; slower and cloud-hosted.",
  };
  for (const [i, t] of TYPES.entries()) {
    const d = DETAIL[t.name];
    s = content("Types of RAG", `TYPE ${t.n}  ·  ${t.calls.toUpperCase()}`, t.name, d.tag);
    // how it works: connected nodes, like the logo
    txt(s, "How it works", { x: 0.6, y: 2.0, w: 5, h: 0.4, fontSize: 18, bold: true, color: C.text1, fontFace: THEME.headFontFace });
    const y0 = 2.55, pitch = d.steps.length === 4 ? 0.98 : 0.8;  // 5 steps end at 6.37, clear of "Best for"
    s.addShape(pres.shapes.LINE, { x: 0.91, y: y0 + 0.3, w: 0, h: pitch * (d.steps.length - 1),
      line: { color: LINE, width: 2.5 }, objectName: "steps connector" });
    const nodeImg = await node(t.grad);
    for (const [k, [h, desc]] of d.steps.entries()) {
      const y = y0 + k * pitch;
      s.addImage({ data: nodeImg, x: 0.6, y, w: 0.62, h: 0.62, altText: `step ${k + 1}` });
      txt(s, String(k + 1), { x: 0.6, y, w: 0.62, h: 0.62, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle" });
      txt(s, h, { x: 1.45, y: y - 0.02, w: 5.2, h: 0.3, fontSize: 15, bold: true, color: C.text1 });
      txt(s, desc, { x: 1.45, y: y + 0.28, w: 5.2, h: 0.5, fontSize: 13, color: MUTED, valign: "top" });
    }
    // best for
    card(s, 0.6, 6.5, 6.15, 0.5, C.background2, "Best for");
    txt(s, [{ text: "Best for  ", options: { bold: true, color: C.accent1 } }, { text: d.best, options: { color: C.text1 } }],
      { x: 0.85, y: 6.5, w: 5.8, h: 0.5, fontSize: 14, valign: "middle" });
    // advantages / disadvantages
    const boxes = [["Advantages", d.pros, C.background2, "brand", fa.FaThumbsUp, C.accent1, 2.0],
                   ["Disadvantages", d.cons, CORAL_TINT, "coral", fa.FaThumbsDown, "B23A36", 4.55]];
    for (const [title, items, fill, grad, Icon, color, y] of boxes) {
      card(s, 7.1, y, 5.63, 2.4, fill, `${title} card`);
      s.addImage({ data: await node(grad, Icon), x: 7.38, y: y + 0.24, w: 0.48, h: 0.48, altText: `${title} icon` });
      txt(s, title, { x: 8.02, y: y + 0.26, w: 4, h: 0.42, fontSize: 18, bold: true, color, fontFace: THEME.headFontFace, valign: "middle" });
      txt(s, items.map((it, j) => ({ text: it, options: { bullet: { indent: 16 }, breakLine: j < items.length - 1 } })),
        { x: 7.38, y: y + 0.86, w: 5.1, h: 1.42, fontSize: 14, color: C.text1, paraSpaceAfter: 6, valign: "top" });
    }
    s.addNotes(NOTES[t.name]);
  }

  // ---------- 12. comparison ----------
  pres.addSection({ title: "Choosing" });
  s = content("Choosing", "SIDE BY SIDE", "How the six compare",
    "Every step up in accuracy is paid for in latency, cost or complexity");
  const dots = (n, color) => [{ text: "●".repeat(n), options: { color } }, { text: "●".repeat(5 - n), options: { color: LINE } }];
  const ROWS = [ // speed, accuracy, simplicity (higher = simpler)
    ["Naive RAG", "1", 5, 2, 5, "Prototypes, FAQs"],
    ["Hybrid + Rerank", "1", 4, 4, 4, "Production search"],
    ["HyDE", "2", 3, 3, 4, "Short or vague questions"],
    ["Corrective RAG", "2–4 + web", 2, 4, 3, "Knowledge bases with gaps"],
    ["Self-RAG", "3–10", 1, 5, 2, "High-stakes answers"],
    ["PageIndex", "Agent", 2, 4, 4, "Long structured documents"],
  ];
  const head = ["RAG type", "LLM calls", "Speed", "Accuracy", "Simplicity", "Best for"].map(h => ({
    text: h, options: { bold: true, color: C.background1, fill: { color: C.accent1 }, fontSize: 14 } }));
  const body = ROWS.map(([name, calls, sp, acc, simp, best], r) => {
    const fill = { color: r % 2 ? "FFFFFF" : "F5F0FA" };
    const o = { fill, fontSize: 14, color: C.text1 };
    return [
      { text: name, options: { ...o, bold: true, color: TYPES[r].color } },
      { text: calls, options: o },
      { text: dots(sp, "4296D1"), options: { ...o, fontSize: 16 } },
      { text: dots(acc, "6E2B8B"), options: { ...o, fontSize: 16 } },
      { text: dots(simp, "F16B66"), options: { ...o, fontSize: 16 } },
      { text: best, options: o },
    ];
  });
  s.addTable([head, ...body], { x: 0.6, y: 2.05, w: 12.13, colW: [2.35, 1.6, 1.7, 1.7, 1.7, 3.08], rowH: 0.6,
    fontFace: THEME.bodyFontFace, valign: "middle", margin: [0, 0.15, 0, 0.15], border: { type: "none" } });
  txt(s, "More dots = better (faster, more accurate, simpler to run). Ratings are relative, based on our working implementation of all six.",
    { x: 0.6, y: 6.45, w: 12, h: 0.3, fontSize: 12, color: MUTED, italic: true });
  s.addNotes("Speed, accuracy and simplicity pull against each other. Hybrid + Rerank is the best all-rounder; Self-RAG wins on accuracy at the highest cost; PageIndex wins on long structured documents.");

  // ---------- 13. decision guide ----------
  s = content("Choosing", "DECISION GUIDE", "Which RAG should you use?", "Start from what you need; the architecture follows");
  const need = [
    ["a fast, simple baseline to start from", 0],
    ["reliable production search over mixed documents", 1],
    ["better results for short or vague questions", 2],
    ["answers even when my documents don't cover it", 3],
    ["maximum accuracy where mistakes are costly", 4],
    ["deep answers from long, structured documents", 5],
  ];
  for (const [i, [want, k]] of need.entries()) {
    const y = 2.05 + i * 0.78, t = TYPES[k];
    card(s, 0.6, y, 7.3, 0.62, C.background2, `need ${i + 1}`);
    txt(s, [{ text: "I need  ", options: { color: MUTED } }, { text: want, options: { color: C.text1, bold: true } }],
      { x: 0.85, y, w: 7, h: 0.62, fontSize: 15, valign: "middle" });
    s.addShape(pres.shapes.LINE, { x: 8.05, y: y + 0.31, w: 0.9, h: 0, line: { color: LINE, width: 2, endArrowType: "triangle" }, objectName: `arrow ${i + 1}` });
    s.addImage({ data: await node(t.grad, t.icon), x: 9.1, y: y + 0.03, w: 0.56, h: 0.56, altText: `${t.name} icon` });
    txt(s, t.name, { x: 9.85, y, w: 2.9, h: 0.62, fontSize: 17, bold: true, color: t.color, fontFace: THEME.headFontFace, valign: "middle" });
  }
  s.addNotes("A practical rule: start with Hybrid + Rerank for production, measure, and only add HyDE, correction, self-reflection or PageIndex where the measurements show a specific gap.");

  // ---------- 14. close ----------
  s = pres.addSlide({ masterName: "GWC Dark", sectionTitle: "Choosing" });
  s.addText("Thank you", { placeholder: "title" });
  s.addText("Questions and discussion", { placeholder: "body" });
  txt(s, "gwcdata.ai", { x: 0.8, y: 6.5, w: 4, h: 0.4, fontSize: 16, bold: true, color: "FDC25E", hyperlink: { url: "https://www.gwcdata.ai/" } });
  s.addNotes("Thank you. Happy to take questions, or to demo the six systems live side by side.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch(e => { console.error(e); process.exit(1); });
