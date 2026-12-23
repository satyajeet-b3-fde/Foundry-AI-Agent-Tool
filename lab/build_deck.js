// Builds "AI Agent" deck: intro, business use case, architecture, Foundry lab screenshots, takeaways, Q&A
const pptxgen = require("pptxgenjs");
const sharp = require("sharp");
const React = require("react");
const RDS = require("react-dom/server");
const fa = require("react-icons/fa");
const path = require("path");
const { applyTheme } = require(process.env.PPTX_APPLY_THEME || "./apply_theme.js"); // apply_theme.js from the pptx skill

const LAB = __dirname;
const SHOT = (f) => `${LAB}/screenshots/${f}`;
const OUT = path.join(__dirname, "..", "AI-Agent.pptx");

const HEX = {
  ink: "1A1446", indigo: "2B2170", purple: "6B3FD8", violet: "A98BF5",
  teal: "12B5CB", mint: "2BD4A4", amber: "F5A524", light: "F3F0FC", white: "FFFFFF", gray: "5B5875",
};
const THEME = {
  name: "AI Agent Indigo",
  headFontFace: "Arial",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E1B33", lt1: "FFFFFF", dk2: HEX.ink, lt2: HEX.light,
    accent1: HEX.purple, accent2: HEX.teal, accent3: HEX.mint, accent4: HEX.amber,
    accent5: HEX.violet, accent6: HEX.indigo, hlink: HEX.purple, folHlink: HEX.indigo,
  },
};

async function icon(Comp, color, size = 256) {
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: String(size) }));
  const buf = await sharp(Buffer.from(svg)).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

async function backgrounds() {
  // dark gradient with a subtle agent-network motif
  const nodes = [[980, 140], [1150, 260], [1060, 420], [1240, 470], [890, 330], [1180, 620], [1010, 600], [1290, 160]];
  const edges = [[0, 1], [1, 2], [2, 3], [2, 4], [0, 4], [3, 5], [5, 6], [2, 6], [1, 7], [1, 3]];
  const net = edges.map(([a, b]) => `<line x1="${nodes[a][0]}" y1="${nodes[a][1]}" x2="${nodes[b][0]}" y2="${nodes[b][1]}" stroke="#A98BF5" stroke-opacity="0.35" stroke-width="2"/>`).join("")
    + nodes.map(([x, y], i) => `<circle cx="${x}" cy="${y}" r="${i % 3 === 0 ? 12 : 7}" fill="${i % 2 ? "#12B5CB" : "#A98BF5"}" fill-opacity="0.85"/>`).join("");
  const mk = (withNet) => `<svg xmlns="http://www.w3.org/2000/svg" width="1333" height="750">
    <defs><linearGradient id="g" x1="0" y1="0" x2="1" y2="1">
      <stop offset="0" stop-color="#140F38"/><stop offset="0.6" stop-color="#2B2170"/><stop offset="1" stop-color="#4A2BA8"/></linearGradient>
    <radialGradient id="r" cx="0.85" cy="0.2" r="0.6"><stop offset="0" stop-color="#12B5CB" stop-opacity="0.28"/><stop offset="1" stop-color="#12B5CB" stop-opacity="0"/></radialGradient></defs>
    <rect width="1333" height="750" fill="url(#g)"/><rect width="1333" height="750" fill="url(#r)"/>${withNet ? net : ""}</svg>`;
  const a = await sharp(Buffer.from(mk(true))).png().toBuffer();
  const b = await sharp(Buffer.from(mk(false))).png().toBuffer();
  return { title: "image/png;base64," + a.toString("base64"), plain: "image/png;base64," + b.toString("base64") };
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.title = "AI Agent";
  pres.author = "AI Agent Lab";
  pres.subject = "AI Agents with Microsoft Foundry - Code Interpreter and Web Search";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  const C = pres.SchemeColor;
  const bg = await backgrounds();
  const W = 13.333;

  // ---------- Layouts ----------
  pres.defineSlideMaster({
    title: "TITLE_DARK", background: { data: bg.title },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 2.2, w: 7.6, h: 1.5, fontSize: 66, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.7, y: 3.85, w: 7.6, h: 1.4, fontSize: 22, color: C.accent5, valign: "top", align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "SECTION_DARK", background: { data: bg.plain },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.7, y: 2.6, w: 8.5, h: 1.2, fontSize: 44, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.7, y: 3.95, w: 8.5, h: 1.0, fontSize: 20, color: C.accent5, valign: "top", align: "left", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "CONTENT", background: { color: C.background1 },
    margin: [0.5, 0.6, 0.6, 0.6],
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.35, w: 12.1, h: 0.85, fontSize: 36, bold: true, color: C.text2, valign: "middle", align: "left", margin: 0 }, text: "" } },
      { text: { text: "AI Agent  |  Microsoft Foundry Lab", options: { x: 0.6, y: 7.05, w: 6, h: 0.3, fontSize: 10, color: "8C89A6", margin: 0 } } },
    ],
    slideNumber: { x: 12.2, y: 7.05, w: 0.5, h: 0.3, fontSize: 10, color: "8C89A6", align: "right" },
  });

  const content = (section, title) => {
    const s = pres.addSlide({ masterName: "CONTENT", sectionTitle: section });
    s.addText(title, { placeholder: "title" });
    return s;
  };
  // screenshot inside a soft white card with shadow
  const shot = (s, file, x, y, w, name, caption) => {
    const h = w * 900 / 1600;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: x - 0.08, y: y - 0.08, w: w + 0.16, h: h + 0.16, rectRadius: 0.08,
      fill: { color: C.background1 }, line: { color: "DAD5EE", width: 1 },
      shadow: { type: "outer", color: "1A1446", opacity: 0.18, blur: 8, offset: 3, angle: 90 }, objectName: name + " frame" });
    s.addImage({ path: file, x, y, w, h, altText: caption || name, objectName: name });
    if (caption) s.addText(caption, { x, y: y + h + 0.15, w, h: 0.35, fontSize: 12, italic: true, color: C.text1, margin: 0, isTextBox: true, objectName: name + " caption" });
  };
  const iconCircle = async (s, Comp, x, y, d, fill, name) => {
    s.addShape(pres.shapes.OVAL, { x, y, w: d, h: d, fill: { color: fill }, line: { type: "none" }, objectName: name + " circle" });
    s.addImage({ data: await icon(Comp, "FFFFFF"), x: x + d * 0.25, y: y + d * 0.25, w: d * 0.5, h: d * 0.5, altText: name, objectName: name + " icon" });
  };
  const callout = (s, text, x, y, w, h, name) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: C.background2 }, line: { type: "none" }, objectName: name + " box" });
    s.addText(text, { x: x + 0.2, y: y + 0.1, w: w - 0.4, h: h - 0.2, fontSize: 15, color: C.text1, valign: "top", margin: 0, isTextBox: true, paraSpaceAfter: 6, objectName: name });
  };

  // ---------- 1. Title ----------
  pres.addSection({ title: "Opening" });
  let s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Opening" });
  s.addText("AI Agent", { placeholder: "title" });
  s.addText("From chat to action: building a Retail Insights Agent in Microsoft Foundry with Code Interpreter and Web Search", { placeholder: "body" });
  s.addText("December 2026", { x: 0.7, y: 6.4, w: 6, h: 0.4, fontSize: 14, color: C.background1, margin: 0, isTextBox: true, objectName: "Presenter" });
  s.addNotes("Welcome. Today we look at what an AI agent is, apply it to a real business problem, walk the architecture, and then do a live lab in Microsoft Foundry using two built-in tools: Code Interpreter and Web Search.");

  // ---------- 2. Agenda ----------
  s = content("Opening", "Agenda");
  const agenda = [
    ["AI Agent introduction", "What an agent is and how it differs from a chatbot", fa.FaRobot],
    ["Business use case", "Contoso Retail: sales insights on demand", fa.FaStore],
    ["Architecture diagram", "Foundry Agent Service, model and built-in tools", fa.FaProjectDiagram],
    ["Lab: screenshots", "Build and test the agent in Microsoft Foundry", fa.FaFlask],
    ["Takeaways", "What to remember and where to go next", fa.FaLightbulb],
    ["Any questions", "Open discussion", fa.FaComments],
  ];
  for (let i = 0; i < agenda.length; i++) {
    const col = i % 2, row = Math.floor(i / 2);
    const x = 0.6 + col * 6.2, y = 1.55 + row * 1.7;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 5.9, h: 1.4, rectRadius: 0.12, fill: { color: C.background2 }, line: { type: "none" }, objectName: `Agenda ${i + 1} card` });
    await iconCircle(s, agenda[i][2], x + 0.25, y + 0.3, 0.8, i === 3 ? C.accent2 : C.accent1, `Agenda ${i + 1}`);
    s.addText([
      { text: `${String(i + 1).padStart(2, "0")}  ${agenda[i][0]}`, options: { fontSize: 20, bold: true, color: C.text2, breakLine: true } },
      { text: agenda[i][1], options: { fontSize: 14, color: C.text1 } },
    ], { x: x + 1.3, y: y + 0.2, w: 4.4, h: 1.0, valign: "middle", margin: 0, isTextBox: true, objectName: `Agenda ${i + 1} text` });
  }
  s.addNotes("Six parts. The lab is the longest part: every screenshot comes from a real agent built for this session.");

  // ---------- 3. Section: Intro ----------
  pres.addSection({ title: "AI Agent introduction" });
  s = pres.addSlide({ masterName: "SECTION_DARK", sectionTitle: "AI Agent introduction" });
  s.addText("AI Agent introduction", { placeholder: "title" });
  s.addText("An AI agent is a model that can reason, decide and act with tools to reach a goal", { placeholder: "body" });
  s.addNotes("Simple definition: an agent is an LLM plus instructions plus tools, running in a loop until the goal is reached.");

  // ---------- 4. Building blocks ----------
  s = content("AI Agent introduction", "Four building blocks of an AI agent");
  const blocks = [
    ["Model", "The brain. Reasons about the goal and picks the next step (here: gpt-5.4-mini).", fa.FaBrain, C.accent1],
    ["Instructions", "The job description: role, rules, tone and what a good answer looks like.", fa.FaClipboardList, C.accent6],
    ["Tools", "The hands. Run code, search the web, call APIs, read files and databases.", fa.FaTools, C.accent2],
    ["Memory", "Conversation state, uploaded files and enterprise data the agent can use.", fa.FaDatabase, C.accent3],
  ];
  for (let i = 0; i < 4; i++) {
    const x = 0.6 + i * 3.08;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.6, w: 2.85, h: 3.2, rectRadius: 0.12, fill: { color: C.background2 }, line: { type: "none" }, objectName: `Block ${blocks[i][0]} card` });
    await iconCircle(s, blocks[i][2], x + 0.25, 1.85, 0.9, blocks[i][3], `Block ${blocks[i][0]}`);
    s.addText(blocks[i][0], { x: x + 0.25, y: 2.9, w: 2.4, h: 0.45, fontSize: 20, bold: true, color: C.text2, margin: 0, isTextBox: true, objectName: `Block ${blocks[i][0]} title` });
    s.addText(blocks[i][1], { x: x + 0.25, y: 3.4, w: 2.4, h: 1.3, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true, objectName: `Block ${blocks[i][0]} text` });
  }
  // agent loop
  const loop = ["Understand the goal", "Plan the next step", "Call a tool", "Observe the result", "Answer or repeat"];
  s.addText("The agent loop", { x: 0.6, y: 5.15, w: 4, h: 0.4, fontSize: 16, bold: true, color: C.text2, margin: 0, isTextBox: true, objectName: "Loop label" });
  for (let i = 0; i < loop.length; i++) {
    const x = 0.6 + i * 2.48;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 5.65, w: 2.1, h: 0.75, rectRadius: 0.1, fill: { color: i === 2 ? C.accent2 : C.accent1 }, line: { type: "none" }, objectName: `Loop step ${i + 1}` });
    s.addText(loop[i], { x, y: 5.65, w: 2.1, h: 0.75, fontSize: 14, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0.05, isTextBox: true, objectName: `Loop step ${i + 1} text` });
    if (i < loop.length - 1) s.addShape(pres.shapes.RIGHT_ARROW, { x: x + 2.15, y: 5.88, w: 0.28, h: 0.3, fill: { color: C.accent5 }, line: { type: "none" }, objectName: `Loop arrow ${i + 1}` });
  }
  s.addNotes("Model, instructions, tools, memory. The loop is what makes it an agent: it decides which tool to call, looks at the result, and keeps going until it can answer.");

  // ---------- 5. Chatbot vs agent ----------
  s = content("AI Agent introduction", "Chatbot vs AI agent");
  const cmp = [
    ["Chatbot", fa.FaCommentDots, C.text1, ["Answers from what the model already knows", "Knowledge stops at training cutoff", "Cannot compute reliably on your data", "You do the follow-up work"]],
    ["AI agent", fa.FaRobot, C.accent1, ["Works toward a goal in several steps", "Searches the live web and cites sources", "Writes and runs Python on your files", "Returns results you can act on: tables, charts, actions"]],
  ];
  for (let i = 0; i < 2; i++) {
    const x = 0.6 + i * 6.2;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.6, w: 5.9, h: 4.9, rectRadius: 0.12, fill: { color: i ? C.background2 : "F6F6F8" }, line: { color: i ? C.accent5 : "DDDDE3", width: 1 }, objectName: `${cmp[i][0]} card` });
    await iconCircle(s, cmp[i][1], x + 0.35, 1.9, 0.85, cmp[i][2], cmp[i][0]);
    s.addText(cmp[i][0], { x: x + 1.4, y: 1.95, w: 4, h: 0.75, fontSize: 26, bold: true, color: i ? C.accent1 : C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: `${cmp[i][0]} title` });
    s.addText(cmp[i][3].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3 } })),
      { x: x + 0.35, y: 3.0, w: 5.2, h: 3.2, fontSize: 17, color: C.text1, valign: "top", paraSpaceAfter: 14, margin: 0, isTextBox: true, objectName: `${cmp[i][0]} list` });
  }
  s.addNotes("The key difference is action. A chatbot talks; an agent uses tools to do the work and shows its sources.");

  // ---------- 6. Business use case ----------
  pres.addSection({ title: "Business use case" });
  s = content("Business use case", "Use case: Contoso Retail Insights Agent");
  s.addText("Retail managers wait days for analysts to turn sales exports into answers, and market context lives in news sites nobody has time to read.",
    { x: 0.6, y: 1.35, w: 12.1, h: 0.7, fontSize: 18, italic: true, color: C.accent1, margin: 0, isTextBox: true, objectName: "Use case hook" });
  const uc = [
    ["Problem", fa.FaExclamationTriangle, C.accent4, ["Monthly sales data sits in CSV exports", "Manual analysis in spreadsheets takes days", "Market trends are checked ad hoc, if at all", "Plans are made on stale information"]],
    ["Agent solution", fa.FaRobot, C.accent1, ["Manager asks a question in plain English", "Code Interpreter analyses sales_data.csv and draws charts", "Web Search pulls the latest market forecasts with citations", "Agent combines both into recommendations"]],
    ["Business value", fa.FaChartLine, C.accent3, ["Answers in seconds instead of days", "Numbers computed by code, not guessed", "Every market claim has a source link", "Same pattern fits finance, supply chain, HR"]],
  ];
  for (let i = 0; i < 3; i++) {
    const x = 0.6 + i * 4.1;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 2.3, w: 3.85, h: 4.4, rectRadius: 0.12, fill: { color: C.background2 }, line: { type: "none" }, objectName: `${uc[i][0]} card` });
    await iconCircle(s, uc[i][1], x + 0.3, 2.55, 0.8, uc[i][2], uc[i][0]);
    s.addText(uc[i][0], { x: x + 1.25, y: 2.55, w: 2.5, h: 0.8, fontSize: 21, bold: true, color: C.text2, valign: "middle", margin: 0, isTextBox: true, objectName: `${uc[i][0]} title` });
    s.addText(uc[i][3].map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < 3 } })),
      { x: x + 0.3, y: 3.55, w: 3.3, h: 3.0, fontSize: 15, color: C.text1, valign: "top", paraSpaceAfter: 10, margin: 0, isTextBox: true, objectName: `${uc[i][0]} list` });
  }
  s.addNotes("Contoso Retail is a fictional retailer. Five months of sales by region and category are in sales_data.csv. The manager wants totals, growth, a chart, and what the holiday market outlook means for the Q1 plan.");

  // ---------- 7. Architecture ----------
  pres.addSection({ title: "Architecture" });
  s = content("Architecture", "Architecture: AI agent on Microsoft Foundry");
  const box = (x, y, w, h, fill, title, sub, name, dark = true, line) => {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w, h, rectRadius: 0.1, fill: { color: fill }, line: line ? { color: line, width: 1.5, dashType: "dash" } : { type: "none" }, objectName: name });
    s.addText([
      { text: title, options: { fontSize: 15, bold: true, color: dark ? C.background1 : C.text2, breakLine: !!sub } },
      ...(sub ? [{ text: sub, options: { fontSize: 12, color: dark ? C.background2 : C.text1 } }] : []),
    ], { x: x + 0.1, y, w: w - 0.2, h, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: name + " text" });
  };
  const arrow = (x1, y1, x2, y2, name, label, lx, ly) => {
    s.addShape(pres.shapes.LINE, { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1) || 0.001, h: Math.abs(y2 - y1) || 0.001,
      flipH: x2 < x1, flipV: y2 < y1, line: { color: C.accent6, width: 2, endArrowType: "triangle" }, objectName: name });
    if (label) s.addText(label, { x: lx, y: ly, w: 1.6, h: 0.3, fontSize: 11, color: C.text1, align: "center", margin: 0, isTextBox: true, objectName: name + " label" });
  };
  // users
  await iconCircle(s, fa.FaUserTie, 0.75, 2.75, 0.9, C.accent6, "Retail manager");
  s.addText("Retail manager", { x: 0.4, y: 3.7, w: 1.6, h: 0.3, fontSize: 13, bold: true, color: C.text2, align: "center", margin: 0, isTextBox: true, objectName: "User label" });
  box(0.45, 4.35, 1.5, 0.95, C.background2, "Client", "Foundry playground or Python SDK", "Client box", false);
  arrow(2.0, 3.2, 3.05, 3.2, "Arrow user to agent", "Question", 1.75, 2.85);
  arrow(3.05, 3.85, 2.0, 3.85, "Arrow agent to user", "Answer + chart", 1.75, 3.9);
  // Foundry boundary
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 3.1, y: 1.4, w: 9.6, h: 5.4, rectRadius: 0.12, fill: { color: "F8F6FE" }, line: { color: C.accent5, width: 1.5, dashType: "dash" }, objectName: "Foundry boundary" });
  s.addText("Microsoft Foundry  |  project ai-agent-project  |  Sweden Central", { x: 3.35, y: 1.5, w: 9, h: 0.35, fontSize: 13, bold: true, color: C.accent1, margin: 0, isTextBox: true, objectName: "Foundry label" });
  // Agent service
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 3.4, y: 2.05, w: 4.0, h: 3.0, rectRadius: 0.1, fill: { color: C.accent6 }, line: { type: "none" }, objectName: "Agent service" });
  s.addText("Foundry Agent Service", { x: 3.55, y: 2.15, w: 3.7, h: 0.4, fontSize: 15, bold: true, color: C.background1, margin: 0, isTextBox: true, objectName: "Agent service title" });
  box(3.6, 2.65, 3.6, 0.65, C.accent1, "retail-insights-agent", "prompt agent, version 1", "Agent box");
  box(3.6, 3.42, 1.75, 0.65, "3D3290", "Instructions", null, "Instructions box");
  box(5.45, 3.42, 1.75, 0.65, "3D3290", "Conversation", null, "Conversation box");
  box(3.6, 4.2, 3.6, 0.65, "3D3290", "Responses API", "tool orchestration loop", "Responses box");
  // model
  box(3.4, 5.4, 4.0, 1.1, C.accent5, "gpt-5.4-mini", "Global Standard deployment", "Model box", false);
  arrow(5.4, 5.05, 5.4, 5.4, "Arrow agent to model");
  // tools
  s.addText("Built-in tools (no extra resource or API key)", { x: 8.0, y: 1.95, w: 4.5, h: 0.35, fontSize: 13, bold: true, color: C.text2, margin: 0, isTextBox: true, objectName: "Tools label" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.0, y: 2.4, w: 4.45, h: 1.75, rectRadius: 0.1, fill: { color: C.background1 }, line: { color: C.accent2, width: 1.5 }, objectName: "Code interpreter card" });
  await iconCircle(s, fa.FaCode, 8.2, 2.6, 0.7, C.accent2, "Code interpreter");
  s.addText([{ text: "Code Interpreter", options: { fontSize: 15, bold: true, color: C.text2, breakLine: true } },
    { text: "Sandboxed Python: pandas + matplotlib on sales_data.csv; returns tables and PNG charts", options: { fontSize: 12, color: C.text1 } }],
    { x: 9.05, y: 2.5, w: 3.3, h: 1.55, valign: "middle", margin: 0, isTextBox: true, objectName: "Code interpreter text" });
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 8.0, y: 4.35, w: 4.45, h: 1.75, rectRadius: 0.1, fill: { color: C.background1 }, line: { color: C.accent3, width: 1.5 }, objectName: "Web search card" });
  await iconCircle(s, fa.FaGlobe, 8.2, 4.55, 0.7, C.accent3, "Web search");
  s.addText([{ text: "Web Search", options: { fontSize: 15, bold: true, color: C.text2, breakLine: true } },
    { text: "Live web results via Web IQ, with source citations (NRF, Deloitte, Adobe)", options: { fontSize: 12, color: C.text1 } }],
    { x: 9.05, y: 4.45, w: 3.3, h: 1.55, valign: "middle", margin: 0, isTextBox: true, objectName: "Web search text" });
  arrow(7.4, 3.25, 8.0, 3.25, "Arrow agent to code interpreter");
  arrow(7.4, 4.1, 8.0, 5.2, "Arrow agent to web search");
  s.addText("Security: Entra ID sign-in, Foundry User role, keyless DefaultAzureCredential", { x: 8.0, y: 6.25, w: 4.5, h: 0.45, fontSize: 11, italic: true, color: C.text1, margin: 0, isTextBox: true, objectName: "Security note" });
  s.addNotes("The manager asks a question from the Foundry playground or the Python SDK. The Foundry Agent Service runs the agent: instructions plus conversation, orchestrated through the Responses API on gpt-5.4-mini. The model decides when to call Code Interpreter, which runs Python in a sandbox on the uploaded CSV, and Web Search, which returns live results with citations. Authentication is Entra ID with the Foundry User role; no keys in code.");

  // ---------- 8. Lab section ----------
  pres.addSection({ title: "Lab" });
  s = pres.addSlide({ masterName: "SECTION_DARK", sectionTitle: "Lab" });
  s.addText("Lab: build the agent in Microsoft Foundry", { placeholder: "title" });
  s.addText("Six steps, real screenshots from ai-agent-project", { placeholder: "body" });
  const steps = ["Create Foundry resource", "Open project", "Create agent", "Add tools", "Upload data", "Test in playground"];
  for (let i = 0; i < steps.length; i++) {
    const x = 0.7 + i * 2.05;
    s.addShape(pres.shapes.OVAL, { x, y: 5.4, w: 0.55, h: 0.55, fill: { color: i % 2 ? C.accent2 : C.accent1 }, line: { type: "none" }, objectName: `Lab step ${i + 1} dot` });
    s.addText(String(i + 1), { x, y: 5.4, w: 0.55, h: 0.55, fontSize: 16, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: `Lab step ${i + 1} num` });
    s.addText(steps[i], { x: x - 0.2, y: 6.05, w: 1.9, h: 0.6, fontSize: 13, color: C.background1, valign: "top", margin: 0, isTextBox: true, objectName: `Lab step ${i + 1} text` });
  }
  s.addNotes("Now the lab. Every screenshot is from the agent built for this deck: resource group rg-ai-agent-demo, Foundry resource fd-ai-agent-19028, project ai-agent-project.");

  // ---------- Lab screenshot slides ----------
  const labSlide = (title, file, caption, notes, bullets, stepNo) => {
    const sl = content("Lab", title);
    const w = 8.4;
    shot(sl, SHOT(file), 0.6, 1.45, w, title, caption);
    sl.addShape(pres.shapes.OVAL, { x: 9.45, y: 1.45, w: 0.6, h: 0.6, fill: { color: C.accent1 }, line: { type: "none" }, objectName: "Step badge" });
    sl.addText(String(stepNo), { x: 9.45, y: 1.45, w: 0.6, h: 0.6, fontSize: 18, bold: true, color: C.background1, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "Step badge num" });
    sl.addText(`Step ${stepNo}`, { x: 10.2, y: 1.45, w: 2.5, h: 0.6, fontSize: 18, bold: true, color: C.accent1, valign: "middle", margin: 0, isTextBox: true, objectName: "Step label" });
    sl.addText(bullets.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < bullets.length - 1 } })),
      { x: 9.45, y: 2.3, w: 3.3, h: 4.2, fontSize: 15, color: C.text1, valign: "top", paraSpaceAfter: 10, margin: 0, isTextBox: true, objectName: "Step notes" });
    sl.addNotes(notes);
    return sl;
  };

  labSlide("Create the Foundry resource", "01_azure_rg.png", "Azure portal: resource group rg-ai-agent-demo",
    "In the Azure portal, create a resource group and a Foundry resource. The project is created inside the resource. We used Sweden Central.",
    ["Resource group rg-ai-agent-demo", "Foundry resource fd-ai-agent-19028", "Project ai-agent-project", "Region: Sweden Central"], 1);
  labSlide("Foundry resource overview", "02_foundry_resource.png", "Foundry resource in the Azure portal, with Go to Foundry portal",
    "The Foundry resource overview. From here, Go to Foundry portal opens ai.azure.com where we build the agent.",
    ["Kind: AIServices (Foundry)", "Status: Succeeded", "Click Go to Foundry portal to build agents"], 1);
  labSlide("Open the project in Foundry", "03_foundry_project.png", "ai.azure.com: project home with Build an agent",
    "The project home in the Foundry portal. Build an agent is one click. A gpt-5.4-mini model was deployed first under Models.",
    ["Portal: ai.azure.com", "Deploy gpt-5.4-mini (Global Standard)", "Start building from Agents"], 2);
  labSlide("Agents list", "04_agents_list.png", "The retail-insights-agent, version 1, status Running",
    "The Agents page lists every agent with version and status. Our retail-insights-agent is version 1 and running.",
    ["Agent: retail-insights-agent", "Type: Prompt agent", "Versioned: each save makes a new version"], 3);
  labSlide("Agent builder: model and instructions", "05_agent_builder.png", "Agent builder: model, instructions and tools in one page",
    "The builder shows the model, the instructions that define the agent's job, and the tools. The playground on the right is for testing.",
    ["Model: gpt-5.4-mini", "Instructions define role, tools and output format", "Playground on the right to test"], 3);
  labSlide("Add the built-in tools", "07_add_tool_menu.png", "Add > Most popular: toggle Web search and Code interpreter",
    "Adding tools is a toggle. Under Add, Most popular, switch on Web search and Code interpreter. Neither needs a separate Azure resource or API key; usage is billed per use.",
    ["Click Add under Tools", "Toggle on Web search", "Toggle on Code interpreter", "No extra resource or API key", "Billed per use (small cost)"], 4);
  labSlide("Tools attached to the agent", "06_tools_panel.png", "Code interpreter and Web search now listed under Tools",
    "Both tools now appear under Tools. The banner explains that Web search uses Web IQ under separate terms.",
    ["Code interpreter: runs Python in a sandbox", "Web search: live results with citations", "Upload files adds data for Code interpreter"], 4);
  labSlide("Upload the sales data", "07b_uploaded_file.png", "sales_data.csv uploaded and processed for Code interpreter",
    "Upload sales_data.csv so Code Interpreter can read it. Status Processed means it is available in the sandbox under /mnt/data.",
    ["File: sales_data.csv (20 rows)", "Columns: month, region, category, units, revenue_usd", "Status: Processed"], 5);
  labSlide("Playground: Code Interpreter at work", "09_playground_question.png", "The agent writes and runs Python on the CSV, showing code and output",
    "We ask: total revenue by category, month-over-month growth, a bar chart, and the latest US holiday sales forecast. The agent writes pandas code and runs it; every step is visible.",
    ["Question in plain English", "Agent writes pandas code", "Code and output shown step by step", "No spreadsheet work"], 6);
  labSlide("Playground: Web Search and the answer", "10_playground_answer.png", "Answer with chart, NRF citation and both tool calls listed",
    "The final answer: growth table, chart files, the NRF forecast with a citation link, and three recommendations. The footer shows the tools used: Code interpreter, Web search. 13 seconds end to end.",
    ["NRF forecast: +4.2%, $1.013 trillion", "Source link on every market claim", "Charts returned as files", "Tools used: Code interpreter + Web search"], 6);

  // ---------- Results slide ----------
  s = content("Lab", "Result: insights the agent produced");
  const stats = [["$5.48M", "Jul-Nov revenue", C.accent1], ["77.9%", "from Electronics", C.accent2], ["+20.5%", "Nov vs Oct growth", C.accent3]];
  for (let i = 0; i < 3; i++) {
    s.addText([{ text: stats[i][0], options: { fontSize: 44, bold: true, color: stats[i][2], breakLine: true } },
      { text: stats[i][1], options: { fontSize: 14, color: C.text1 } }],
      { x: 0.6, y: 1.5 + i * 1.45, w: 4.0, h: 1.3, valign: "middle", margin: 0, isTextBox: true, objectName: `Stat ${i + 1}` });
  }
  callout(s, "Market context (Web Search): NRF expects US holiday sales to grow 4.2% to about $1.013 trillion.", 0.6, 5.75, 4.3, 1.1, "Market callout");
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x: 5.2, y: 1.45, w: 7.5, h: 4.3, rectRadius: 0.08, fill: { color: C.background1 }, line: { color: "DAD5EE", width: 1 }, shadow: { type: "outer", color: "1A1446", opacity: 0.15, blur: 8, offset: 3, angle: 90 }, objectName: "Chart frame" });
  s.addImage({ path: `${LAB}/revenue_by_category_jul_nov_2026.png`, x: 5.35, y: 1.55, w: 7.2, h: 7.2 * 780 / 1422, altText: "Line chart of revenue by category Jul-Nov 2026, generated by Code Interpreter", objectName: "Agent chart" });
  s.addText("Chart generated by Code Interpreter from sales_data.csv (SDK run)", { x: 5.2, y: 5.85, w: 7.5, h: 0.35, fontSize: 12, italic: true, color: C.text1, margin: 0, isTextBox: true, objectName: "Chart caption" });
  s.addText("Recommendations: prioritise Electronics stock, use value-led promotions, keep digital channels funded into Q1.", { x: 5.2, y: 6.25, w: 7.5, h: 0.6, fontSize: 14, bold: true, color: C.text2, margin: 0, isTextBox: true, objectName: "Recommendations" });
  s.addNotes("These are the agent's numbers, computed by code, not estimated. The chart came back as a PNG file from the sandbox. The market figure came from the NRF via web search, with a link.");

  // ---------- Code slide ----------
  s = content("Lab", "Same agent in code: Python SDK");
  const code1 = [
    "files = AutoCodeInterpreterToolParam(file_ids=[fid])",
    "agent = project.agents.create_version(",
    "    agent_name=\"retail-insights-agent\",",
    "    definition=PromptAgentDefinition(",
    "        model=\"gpt-5.4-mini\",",
    "        instructions=\"You are a Retail Insights...\",",
    "        tools=[CodeInterpreterTool(container=files),",
    "               WebSearchTool()]))",
  ].join("\n");
  const code2 = [
    "openai = project.get_openai_client()",
    "conv = openai.conversations.create()",
    "resp = openai.responses.create(",
    "    conversation=conv.id,",
    "    input=\"Analyse our Jul-Nov sales ...\",",
    "    extra_body={\"agent_reference\": {",
    "        \"name\": \"retail-insights-agent\",",
    "        \"type\": \"agent_reference\"}})",
    "print(resp.output_text)",
  ].join("\n");
  const codeBox = (txt, x, label, name) => {
    s.addText(label, { x, y: 1.45, w: 5.9, h: 0.4, fontSize: 16, bold: true, color: C.accent1, margin: 0, isTextBox: true, objectName: name + " label" });
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y: 1.95, w: 5.9, h: 3.85, rectRadius: 0.08, fill: { color: "1E1B33" }, line: { type: "none" }, objectName: name + " bg" });
    s.addText(txt, { x: x + 0.25, y: 2.1, w: 5.5, h: 3.6, fontFace: "Courier New", fontSize: 12, color: "E8E4FF", valign: "top", margin: 0, isTextBox: true, objectName: name });
  };
  codeBox(code1, 0.6, "create_agent.py: agent with two tools", "Create code");
  codeBox(code2, 6.8, "run_agent.py: ask a question", "Run code");
  callout(s, "pip install azure-ai-projects azure-identity  |  az login  |  python create_agent.py  |  python run_agent.py", 0.6, 6.05, 12.1, 0.6, "Run commands");
  s.addNotes("Everything in the portal is also available in code. create_agent.py uploads the CSV and creates the agent with both tools; run_agent.py sends the question and saves the chart. Auth is DefaultAzureCredential from az login.");

  // ---------- Takeaways ----------
  pres.addSection({ title: "Takeaways" });
  s = content("Takeaways", "Key takeaways");
  const tk = [
    [fa.FaRobot, "Agents act, not just answer", "Model + instructions + tools, in a loop until the goal is met."],
    [fa.FaPuzzlePiece, "Built-in tools are one toggle", "Code Interpreter and Web Search need no extra resource or API key."],
    [fa.FaCode, "Code beats guessing", "Code Interpreter computes numbers and charts from your own data."],
    [fa.FaLink, "Grounded and cited", "Web Search brings current facts with source links you can check."],
    [fa.FaRocket, "Portal to production", "Prototype in the playground, then ship the same agent via the SDK."],
    [fa.FaShieldAlt, "Enterprise ready", "Entra ID, RBAC, versioning, guardrails and tracing built in."],
  ];
  for (let i = 0; i < tk.length; i++) {
    const col = i % 3, row = Math.floor(i / 3);
    const x = 0.6 + col * 4.1, y = 1.55 + row * 2.6;
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { x, y, w: 3.85, h: 2.3, rectRadius: 0.12, fill: { color: C.background2 }, line: { type: "none" }, objectName: `Takeaway ${i + 1} card` });
    await iconCircle(s, tk[i][0], x + 0.25, y + 0.25, 0.7, [C.accent1, C.accent2, C.accent3][col], `Takeaway ${i + 1}`);
    s.addText(tk[i][1], { x: x + 1.1, y: y + 0.25, w: 2.6, h: 0.7, fontSize: 17, bold: true, color: C.text2, valign: "middle", margin: 0, isTextBox: true, objectName: `Takeaway ${i + 1} title` });
    s.addText(tk[i][2], { x: x + 0.25, y: y + 1.1, w: 3.4, h: 1.05, fontSize: 14, color: C.text1, valign: "top", margin: 0, isTextBox: true, objectName: `Takeaway ${i + 1} text` });
  }
  s.addNotes("Six things to remember. Next steps: add your own data through Knowledge, connect business systems through MCP tools, and turn on tracing with Application Insights.");

  // ---------- Questions ----------
  pres.addSection({ title: "Questions" });
  s = pres.addSlide({ masterName: "TITLE_DARK", sectionTitle: "Questions" });
  s.addText("Any questions?", { placeholder: "title" });
  s.addText("Thank you", { placeholder: "body" });
  s.addNotes("Open the floor. Good prompts: how this differs from Copilot Studio, cost of tools, connecting enterprise data.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("Wrote", OUT);
})();
