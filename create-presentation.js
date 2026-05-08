const pptxgen = require("pptxgenjs");
const path = require("path");

let pres = new pptxgen();
pres.layout = "LAYOUT_16x9";
pres.author = "Patrick Chanezon & Dona Sarkar";
pres.title = "Will The Real Autonomous Agent Please Stand Up";

// Color palette - Midnight Executive with tech accent
const COLORS = {
  navy: "1E2761",
  darkBg: "0F1629",
  ice: "CADCFC",
  white: "FFFFFF",
  accent: "4FC3F7",
  lightGray: "F5F7FA",
  darkGray: "2D3748",
  orange: "FF8C00",
  red: "E53E3E",
};

const FONT = { header: "Georgia", body: "Calibri" };
const imgDir = path.resolve(__dirname, "images");

// ============================================================
// SLIDE 1: Speaker slide (chanezon-1-slider.png full size)
// ============================================================
let slide1 = pres.addSlide();
slide1.background = { path: `${imgDir}/chanezon-1-slider.png` };

// ============================================================
// SLIDE 2: Title slide
// ============================================================
let slide2 = pres.addSlide();
slide2.background = { path: `${imgDir}/title-slide.png` };
// Dark overlay for readability
slide2.addShape(pres.shapes.RECTANGLE, {
  x: 0, y: 3.5, w: 10, h: 2.125,
  fill: { color: "000000", transparency: 50 },
});
slide2.addText("Will The Real Autonomous Agent\nPlease Stand Up", {
  x: 0.5, y: 3.5, w: 9, h: 1.2,
  fontSize: 32, fontFace: FONT.header, color: COLORS.white, bold: true,
  align: "left", valign: "middle",
});
slide2.addText("Dona Sarkar & Patrick Chanezon\nDeveloper Relations, Microsoft", {
  x: 0.5, y: 4.7, w: 9, h: 0.8,
  fontSize: 16, fontFace: FONT.body, color: COLORS.ice,
  align: "left", valign: "middle",
});

// ============================================================
// SLIDE 3: Agenda
// ============================================================
let slide3 = pres.addSlide();
slide3.background = { color: COLORS.darkBg };
slide3.addText("Agenda", {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 36, fontFace: FONT.header, color: COLORS.white, bold: true,
});
slide3.addText([
  { text: "1. Developers become managers of AI Agents", options: { breakLine: true, fontSize: 18 } },
  { text: "", options: { breakLine: true, fontSize: 10 } },
  { text: "2. Impact on early-career developers", options: { breakLine: true, fontSize: 18 } },
  { text: "", options: { breakLine: true, fontSize: 10 } },
  { text: "3. AI Fatigue: the hidden cost", options: { breakLine: true, fontSize: 18 } },
  { text: "", options: { breakLine: true, fontSize: 10 } },
  { text: "4. A golden age of programming", options: { fontSize: 18 } },
], {
  x: 1, y: 1.4, w: 8, h: 3.5,
  fontFace: FONT.body, color: COLORS.ice, valign: "top",
});

// ============================================================
// SLIDE 4: Teaching an old dog new tricks
// ============================================================
let slide4 = pres.addSlide();
slide4.background = { color: COLORS.lightGray };
slide4.addText("Teaching an old dog new tricks", {
  x: 0.5, y: 0.3, w: 5, h: 0.8,
  fontSize: 32, fontFace: FONT.header, color: COLORS.darkGray, bold: true,
});
slide4.addImage({
  path: `${imgDir}/linkedin-dog.jpg`,
  x: 1.5, y: 1.3, w: 7, h: 4,
  sizing: { type: "contain", w: 7, h: 4 },
});

// ============================================================
// SLIDE 5: Karpathy - AI Coding Agents changing dev role
// ============================================================
let slide5 = pres.addSlide();
slide5.background = { color: COLORS.darkBg };
slide5.addText("With AI Coding Agents getting better,\nthe role of Developer is changing now", {
  x: 0.5, y: 0.2, w: 9, h: 1.0,
  fontSize: 26, fontFace: FONT.header, color: COLORS.white, bold: true,
});
slide5.addImage({
  path: `${imgDir}/karpathy-profile.png`,
  x: 0.5, y: 1.3, w: 1.2, h: 1.2,
  rounding: true,
});
slide5.addText("Andrej Karpathy", {
  x: 1.9, y: 1.5, w: 3, h: 0.4,
  fontSize: 14, fontFace: FONT.body, color: COLORS.accent, bold: true,
});
slide5.addText("@karpathy", {
  x: 1.9, y: 1.9, w: 3, h: 0.3,
  fontSize: 12, fontFace: FONT.body, color: COLORS.ice,
  hyperlink: { url: "https://x.com/karpathy/status/2015883857489522876" },
});
slide5.addText([
  { text: "TL;DR: ", options: { bold: true } },
  { text: "LLM agent capabilities (Claude & Codex especially) have crossed some kind of threshold of coherence around December 2025 and caused a phase shift in software engineering. The intelligence part suddenly feels quite a bit ahead of all the rest of it — integrations, the necessity for new organizational workflows, processes, diffusion more generally. 2026 is going to be a high energy year as the industry metabolizes the new capability." },
], {
  x: 0.5, y: 2.7, w: 9, h: 2.5,
  fontSize: 14, fontFace: FONT.body, color: COLORS.ice, valign: "top",
  italic: true,
});
slide5.addText("Source: x.com/karpathy/status/2015883857489522876", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
  hyperlink: { url: "https://x.com/karpathy/status/2015883857489522876" },
});

// ============================================================
// SLIDE 6: AI Agent's rate of progress is accelerating
// ============================================================
let slide6 = pres.addSlide();
slide6.background = { color: COLORS.lightGray };
slide6.addText("AI Agent's rate of progress is accelerating", {
  x: 0.5, y: 0.3, w: 9, h: 0.8,
  fontSize: 30, fontFace: FONT.header, color: COLORS.darkGray, bold: true,
});
slide6.addImage({
  path: `${imgDir}/star-wars-acceleration.jpg`,
  x: 1, y: 1.3, w: 8, h: 4,
  sizing: { type: "contain", w: 8, h: 4 },
});

// ============================================================
// SLIDE 7: The Frontier Firm
// ============================================================
let slide7 = pres.addSlide();
slide7.background = { color: COLORS.white };
slide7.addText("The Frontier Firm: Every employee becomes an Agent Boss", {
  x: 0.5, y: 0.2, w: 9, h: 0.8,
  fontSize: 26, fontFace: FONT.header, color: COLORS.navy, bold: true,
});
slide7.addImage({
  path: `${imgDir}/frontier_firm_phases.png`,
  x: 0.5, y: 1.2, w: 5.5, h: 3.5,
  sizing: { type: "contain", w: 5.5, h: 3.5 },
});
slide7.addText([
  { text: "3 Phases of AI Transformation:", options: { bold: true, breakLine: true, fontSize: 15 } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "1. Human with assistant", options: { breakLine: true } },
  { text: "2. Human-agent teams", options: { breakLine: true } },
  { text: "3. Human-led, Agent Operated", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "\"Every employee becomes an agent boss — someone who builds, delegates to, and manages agents to amplify their impact.\"", options: { italic: true } },
], {
  x: 6.2, y: 1.2, w: 3.5, h: 3.8,
  fontSize: 13, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});
slide7.addText("Source: Microsoft Work Trend Index 2025", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
  hyperlink: { url: "https://www.microsoft.com/en-us/worklab/work-trend-index/2025-the-year-the-frontier-firm-is-born" },
});

// ============================================================
// SLIDE 8: What Got You Here Won't Get You There
// ============================================================
let slide8 = pres.addSlide();
slide8.background = { color: COLORS.lightGray };
slide8.addText("What Got You Here Won't Get You There", {
  x: 0.5, y: 0.2, w: 9, h: 0.8,
  fontSize: 28, fontFace: FONT.header, color: COLORS.darkGray, bold: true,
});
slide8.addImage({
  path: `${imgDir}/what_got_you_here_cover.jpg`,
  x: 0.7, y: 1.2, w: 3, h: 4,
  sizing: { type: "contain", w: 3, h: 4 },
});
slide8.addText([
  { text: "From IC to Manager of Agents:", options: { bold: true, breakLine: true, fontSize: 16 } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "Great technical skills helped you become a leader, but the skillset you need to thrive as a manager are behavioral: delegating, evaluating, creating shared context.", options: { breakLine: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "The mental shift is similar with AI Agents:", options: { bold: true, breakLine: true } },
  { text: "You need to learn new skills, delegate and evaluate as opposed to doing everything yourself.", options: { breakLine: true } },
], {
  x: 4.2, y: 1.3, w: 5.3, h: 3.8,
  fontSize: 14, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});

// ============================================================
// SLIDE 9: Developers as managers of AI Agents - Skills
// ============================================================
let slide9 = pres.addSlide();
slide9.background = { color: COLORS.darkBg };
slide9.addText("Developers become managers of AI Agents", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 28, fontFace: FONT.header, color: COLORS.white, bold: true,
});
slide9.addText([
  { text: "Key skills for the Agent Boss:", options: { bold: true, breakLine: true, fontSize: 16, color: COLORS.accent } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "Context Engineering", options: { bold: true, breakLine: true } },
  { text: "  Create shared context for AI teams (AGENTS.md, conventions)", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Specification-Driven Development", options: { bold: true, breakLine: true } },
  { text: "  Work at the spec level, let agents create the code", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Composing your AI Agent Team", options: { bold: true, breakLine: true } },
  { text: "  Specialized agents: architect, implementer, reviewer...", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Quality & Evaluation", options: { bold: true, breakLine: true } },
  { text: "  New methods to assess quality at scale", options: { breakLine: true } },
], {
  x: 0.7, y: 1.1, w: 8.5, h: 4.2,
  fontSize: 14, fontFace: FONT.body, color: COLORS.ice, valign: "top",
});

// ============================================================
// SLIDE 10: Impact on early-career developers - Canaries
// ============================================================
let slide10 = pres.addSlide();
slide10.background = { color: COLORS.white };
slide10.addText("Impact on Early-Career Developers", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 28, fontFace: FONT.header, color: COLORS.navy, bold: true,
});
slide10.addText("\"Canaries in the Coal Mine?\" — Brynjolfsson, Chandar & Chen (Stanford)", {
  x: 0.5, y: 0.9, w: 9, h: 0.4,
  fontSize: 14, fontFace: FONT.body, color: COLORS.darkGray, italic: true,
});
slide10.addImage({
  path: `${imgDir}/canaries-stanford-chart.png`,
  x: 0.5, y: 1.5, w: 5, h: 3.5,
  sizing: { type: "contain", w: 5, h: 3.5 },
});
slide10.addText([
  { text: "Key findings:", options: { bold: true, breakLine: true, fontSize: 15 } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Early-career workers (ages 22-25) in the most AI-exposed occupations have experienced a ", options: { breakLine: false } },
  { text: "13% relative decline", options: { bold: true, breakLine: false } },
  { text: " in employment", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "20% decline from peak", options: { bold: true, breakLine: false } },
  { text: " for software developers", options: { breakLine: true } },
], {
  x: 5.7, y: 1.5, w: 4, h: 3.5,
  fontSize: 13, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});

// ============================================================
// SLIDE 11: Preceptorship program
// ============================================================
let slide11 = pres.addSlide();
slide11.background = { color: COLORS.lightGray };
slide11.addText("Preceptorship: Training the Next Generation", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 26, fontFace: FONT.header, color: COLORS.darkGray, bold: true,
});
slide11.addText("Scott Hanselman & Mark Russinovich — ACM Communications 2025", {
  x: 0.5, y: 0.9, w: 9, h: 0.4,
  fontSize: 13, fontFace: FONT.body, color: COLORS.navy, italic: true,
});
slide11.addText([
  { text: "A model for mentoring early-career developers in the AI era:", options: { bold: true, breakLine: true, fontSize: 15 } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "Structured pairing of junior engineers with senior mentors", options: { bullet: true, breakLine: true } },
  { text: "Focus on judgment, architecture, and systems thinking", options: { bullet: true, breakLine: true } },
  { text: "AI handles routine coding; humans develop higher-order skills", options: { bullet: true, breakLine: true } },
  { text: "Apprenticeship model adapted for the age of AI agents", options: { bullet: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "\"The skills that matter shift from syntax mastery to system understanding, design judgment, and effective AI collaboration.\"", options: { italic: true } },
], {
  x: 0.7, y: 1.5, w: 8.5, h: 3.8,
  fontSize: 14, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});
slide11.addText("Source: dl.acm.org/doi/abs/10.1145/3779312", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
  hyperlink: { url: "https://dl.acm.org/doi/abs/10.1145/3779312" },
});

// ============================================================
// SLIDE 12: AI Fatigue - Section Header
// ============================================================
let slide12 = pres.addSlide();
slide12.background = { color: COLORS.darkBg };
slide12.addText("AI Fatigue", {
  x: 0.5, y: 1.5, w: 9, h: 1.2,
  fontSize: 44, fontFace: FONT.header, color: COLORS.white, bold: true, align: "center",
});
slide12.addText("The Hidden Cost of AI-Augmented Work", {
  x: 0.5, y: 2.8, w: 9, h: 0.8,
  fontSize: 22, fontFace: FONT.body, color: COLORS.accent, align: "center",
});

// ============================================================
// SLIDE 13: AI Doesn't Reduce Work - It Intensifies It
// ============================================================
let slide13 = pres.addSlide();
slide13.background = { color: COLORS.white };
slide13.addText("AI Doesn't Reduce Work — It Intensifies It", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 26, fontFace: FONT.header, color: COLORS.navy, bold: true,
});
slide13.addImage({
  path: `${imgDir}/hbr-intensifies.jpg`,
  x: 0.5, y: 1.1, w: 4.5, h: 3.2,
  sizing: { type: "contain", w: 4.5, h: 3.2 },
});
slide13.addText([
  { text: "Ranganathan & Ye (Berkeley Haas, HBR Feb 2026):", options: { bold: true, breakLine: true, fontSize: 13 } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "\"AI introduced a new rhythm in which workers managed several active threads at once... This created cognitive load and a sense of always juggling.\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "Simon Willison:", options: { bold: true, breakLine: true, fontSize: 13 } },
  { text: "\"The productivity boost these things provide is exhausting. After just an hour or two my mental energy for the day feels almost entirely depleted.\"", options: { italic: true } },
], {
  x: 5.2, y: 1.1, w: 4.5, h: 4.2,
  fontSize: 12, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});
slide13.addText("Sources: hbr.org/2026/02 | simonwillison.net/2026/Feb/9", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
});

// ============================================================
// SLIDE 14: AI Brain Fry - Diagnostic
// ============================================================
let slide14 = pres.addSlide();
slide14.background = { color: COLORS.white };
slide14.addText("When Using AI Leads to \"Brain Fry\"", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 26, fontFace: FONT.header, color: COLORS.navy, bold: true,
});
slide14.addImage({
  path: `${imgDir}/hbr-brainfry.jpg`,
  x: 0.5, y: 1.1, w: 4.5, h: 3.0,
  sizing: { type: "contain", w: 4.5, h: 3.0 },
});
slide14.addText([
  { text: "Which functions report AI Brain Fry?", options: { bold: true, breakLine: true, fontSize: 14 } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "\"Among workers who did not report AI brain fry, 25% showed active intent to leave.", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 4 } },
  { text: "Among those who did report AI brain fry, that rose to 34%.", options: { breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 4 } },
  { text: "This represents a 39% increase in active worker intent to leave among top users of AI.\"", options: { bold: true } },
], {
  x: 5.2, y: 1.1, w: 4.5, h: 3.8,
  fontSize: 13, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
  italic: true,
});
slide14.addText("Source: HBR, March 2026 — Bedard, Kropp, Hsu, Karaman, Hawes & Kellerman", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
  hyperlink: { url: "https://hbr.org/2026/03/when-using-ai-leads-to-brain-fry" },
});

// ============================================================
// SLIDE 15: AI Brain Fry - Lessons for Leaders
// ============================================================
let slide15 = pres.addSlide();
slide15.background = { color: COLORS.darkBg };
slide15.addText("AI Brain Fry: Lessons for Leaders", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 28, fontFace: FONT.header, color: COLORS.white, bold: true,
});
slide15.addText([
  { text: "Structure AI adoption to prevent burnout:", options: { bold: true, breakLine: true, fontSize: 16, color: COLORS.accent } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "Distinguish productivity gains from unsustainable intensity", options: { bullet: true, breakLine: true } },
  { text: "Build an \"AI practice\" that structures how AI is used", options: { bullet: true, breakLine: true } },
  { text: "Monitor cognitive load, not just output velocity", options: { bullet: true, breakLine: true } },
  { text: "Create guardrails: time limits, task boundaries", options: { bullet: true, breakLine: true } },
  { text: "Recognize that \"just one more prompt\" is addictive", options: { bullet: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "\"We've disrupted decades of existing intuition about sustainable working practices.\"", options: { italic: true, color: COLORS.accent } },
  { text: " — Simon Willison", options: { italic: true } },
], {
  x: 0.7, y: 1.1, w: 8.5, h: 4.2,
  fontSize: 14, fontFace: FONT.body, color: COLORS.ice, valign: "top",
});

// ============================================================
// SLIDE 16: Siddhant - AI Fatigue Diagnosis
// ============================================================
let slide16 = pres.addSlide();
slide16.background = { color: COLORS.lightGray };
slide16.addText("AI Fatigue is Real: The Diagnosis", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 26, fontFace: FONT.header, color: COLORS.darkGray, bold: true,
});
slide16.addImage({
  path: `${imgDir}/siddhant-paradox.png`,
  x: 0.3, y: 1.0, w: 4.8, h: 2.6,
  sizing: { type: "contain", w: 4.8, h: 2.6 },
});
slide16.addText([
  { text: "The Jevons Paradox of AI:", options: { bold: true, breakLine: true, fontSize: 14 } },
  { text: "\"When each task takes less time, you don't do fewer tasks. You do more tasks.\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "\"AI reduces the cost of production but increases the cost of coordination, review, and decision-making. Those costs fall entirely on the human.\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "The role shift:", options: { bold: true, breakLine: true, fontSize: 14 } },
  { text: "\"I became a reviewer. A judge. A quality inspector on an assembly line that never stops.\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "\"You are collaborating with a probabilistic system, and your brain is wired for deterministic ones.\"", options: { italic: true } },
], {
  x: 5.2, y: 1.0, w: 4.5, h: 4.3,
  fontSize: 12, fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});
slide16.addText("Source: siddhantkhare.com/writing/ai-fatigue-is-real", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
  hyperlink: { url: "https://siddhantkhare.com/writing/ai-fatigue-is-real" },
});

// ============================================================
// SLIDE 17: Siddhant - Best Practices
// ============================================================
let slide17 = pres.addSlide();
slide17.background = { color: COLORS.darkBg };
slide17.addText("Avoiding AI Burnout: Best Practices", {
  x: 0.5, y: 0.2, w: 9, h: 0.7,
  fontSize: 28, fontFace: FONT.header, color: COLORS.white, bold: true,
});
slide17.addImage({
  path: `${imgDir}/siddhant-stop.png`,
  x: 6.5, y: 1.0, w: 3.2, h: 2.2,
  sizing: { type: "contain", w: 3.2, h: 2.2 },
});
slide17.addText([
  { text: "Build on the layer that doesn't churn", options: { bold: true, breakLine: true, fontSize: 15, color: COLORS.accent } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "The \"Three Attempts\" Rule:", options: { bold: true, breakLine: true } },
  { text: "\"If the AI doesn't get me to 70% usable in three prompts, I write it myself.\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Avoid the Prompt Spiral:", options: { bold: true, breakLine: true } },
  { text: "\"The AI equivalent of yak shaving\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 6 } },
  { text: "Curate your information diet:", options: { bold: true, breakLine: true } },
  { text: "\"If a feed is making you feel behind instead of informed, it's not serving you.\"", options: { italic: true, breakLine: true } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "\"I am not a machine and I don't need to keep pace with one\"", options: { bold: true, italic: true, color: COLORS.accent } },
], {
  x: 0.7, y: 1.0, w: 5.5, h: 4.3,
  fontSize: 13, fontFace: FONT.body, color: COLORS.ice, valign: "top",
});
slide17.addText("Source: Siddhant Khare — siddhantkhare.com", {
  x: 0.5, y: 5.2, w: 9, h: 0.3,
  fontSize: 10, fontFace: FONT.body, color: COLORS.accent,
  hyperlink: { url: "https://siddhantkhare.com/writing/ai-fatigue-is-real" },
});

// ============================================================
// SLIDE 18: Conclusion - Golden Age of Programming
// ============================================================
let slide18 = pres.addSlide();
slide18.background = { color: COLORS.darkBg };
slide18.addText("AI Coding Agents create a\ngolden age of programming", {
  x: 0.5, y: 0.2, w: 9, h: 1.0,
  fontSize: 30, fontFace: FONT.header, color: COLORS.white, bold: true,
});
slide18.addImage({
  path: `${imgDir}/Literate_Programming_book_cover.jpg`,
  x: 6.5, y: 1.2, w: 2.8, h: 3.8,
  sizing: { type: "contain", w: 2.8, h: 3.8 },
});
slide18.addText([
  { text: "Donald Knuth, \"Literate Programming\" (1984):", options: { bold: true, breakLine: true, fontSize: 14, color: COLORS.accent } },
  { text: "", options: { breakLine: true, fontSize: 8 } },
  { text: "\"Let us change our traditional attitude to the construction of programs: Instead of imagining that our main task is to instruct a computer what to do, let us concentrate rather on explaining to human beings what we want a computer to do.\"", options: { italic: true } },
], {
  x: 0.5, y: 1.4, w: 5.8, h: 3.5,
  fontSize: 15, fontFace: FONT.body, color: COLORS.ice, valign: "top",
});

// ============================================================
// SLIDE 19: References
// ============================================================
let slide19 = pres.addSlide();
slide19.background = { color: COLORS.lightGray };
slide19.addText("References", {
  x: 0.5, y: 0.2, w: 9, h: 0.6,
  fontSize: 28, fontFace: FONT.header, color: COLORS.darkGray, bold: true,
});
const refs = [
  { text: "Karpathy Tweet: x.com/karpathy/status/2015883857489522876", url: "https://x.com/karpathy/status/2015883857489522876" },
  { text: "Microsoft Work Trend Index 2025: The Frontier Firm", url: "https://www.microsoft.com/en-us/worklab/work-trend-index/2025-the-year-the-frontier-firm-is-born" },
  { text: "Chanezon Blog: DevRel Evolution with AI Agents", url: "https://blog.chanezon.com/2025/11/07/devrel-evolution-with-ai-agents.html" },
  { text: "Brynjolfsson et al.: Canaries in the Coal Mine?", url: "https://digitaleconomy.stanford.edu/publications/canaries-in-the-coal-mine/" },
  { text: "Hanselman & Russinovich: Preceptorship (ACM)", url: "https://dl.acm.org/doi/abs/10.1145/3779312" },
  { text: "HBR: AI Doesn't Reduce Work—It Intensifies It", url: "https://hbr.org/2026/02/ai-doesnt-reduce-work-it-intensifies-it" },
  { text: "HBR: When Using AI Leads to Brain Fry", url: "https://hbr.org/2026/03/when-using-ai-leads-to-brain-fry" },
  { text: "Steve Yegge: The AI Vampire", url: "https://steve-yegge.medium.com/the-ai-vampire-eda6e4f07163" },
  { text: "Simon Willison: AI Intensifies Work", url: "https://simonwillison.net/2026/Feb/9/ai-intensifies-work/" },
  { text: "Siddhant Khare: AI Fatigue is Real", url: "https://siddhantkhare.com/writing/ai-fatigue-is-real" },
];

let refTexts = refs.map((r, i) => [
  { text: `${i + 1}. `, options: { breakLine: false, fontSize: 11 } },
  { text: r.text, options: { breakLine: true, fontSize: 11, hyperlink: { url: r.url }, color: COLORS.navy } },
]);
let flatRefs = refTexts.flat();

slide19.addText(flatRefs, {
  x: 0.5, y: 0.9, w: 9, h: 4.5,
  fontFace: FONT.body, color: COLORS.darkGray, valign: "top",
});

// Write file
const outputPath = path.resolve(__dirname, "agentcon-sv-presentation.pptx");
pres.writeFile({ fileName: outputPath })
  .then(() => console.log(`Presentation saved to: ${outputPath}`))
  .catch(err => console.error("Error:", err));
