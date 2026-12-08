const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require("/root/.claude/skills/synced/2e12ce6f-91f7-4a9d-b0a8-3f2aed8499c7_3b13abfd-4169-4c7b-bd99-bb694e978893/pptx/scripts/apply_theme.js");

const OUT = process.argv[2];

const THEME = {
  name: "Intermittent Fasting",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1F2033", lt1: "FFFFFF", dk2: "2B2D5C", lt2: "EEF0F8",
    accent1: "3E4A9E", accent2: "F2A541", accent3: "9AA5E0", accent4: "F2C14E",
    accent5: "5F6275", accent6: "B23A3A", hlink: "3E4A9E", folHlink: "5F6275",
  },
};
const HEX = THEME.colors;

async function icon(Comp, color) {
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Intermittent Fasting: Diet Presentation";
  const C = pres.SchemeColor;

  pres.defineSlideMaster({
    title: "Title Dark",
    background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.2, w: 8.2, h: 1.6, fontSize: 44, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.0, w: 8.2, h: 2.4, fontSize: 20, align: "left", color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "Content",
    background: { color: C.background1 },
    slideNumber: { x: 12.3, y: 6.95, w: 0.6, h: 0.35, fontSize: 11, color: C.accent5, align: "right" },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 0.9, fontSize: 36, bold: true, color: C.text2, valign: "middle", margin: 0 }, text: "" } },
    ],
  });

  pres.defineSlideMaster({
    title: "Photos",
    background: { color: C.background1 },
    slideNumber: { x: 12.3, y: 6.95, w: 0.6, h: 0.35, fontSize: 11, color: C.accent5, align: "right" },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 0.9, fontSize: 36, bold: true, color: C.text2, valign: "middle", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "photo1", type: "pic", x: 0.60, y: 1.50, w: 3.85, h: 2.5, color: C.accent5 }, text: "Meal photo" } },
      { placeholder: { options: { name: "photo2", type: "pic", x: 4.75, y: 1.50, w: 3.85, h: 2.5, color: C.accent5 }, text: "Meal photo" } },
      { placeholder: { options: { name: "photo3", type: "pic", x: 8.90, y: 1.50, w: 3.85, h: 2.5, color: C.accent5 }, text: "Meal photo" } },
      { placeholder: { options: { name: "photo4", type: "pic", x: 0.60, y: 4.20, w: 3.85, h: 2.5, color: C.accent5 }, text: "Meal photo" } },
      { placeholder: { options: { name: "photo5", type: "pic", x: 4.75, y: 4.20, w: 3.85, h: 2.5, color: C.accent5 }, text: "Meal photo" } },
      { placeholder: { options: { name: "photo6", type: "pic", x: 8.90, y: 4.20, w: 3.85, h: 2.5, color: C.accent5 }, text: "Meal photo" } },
    ],
  });
  const ic = {
    leaf: await icon(fa.FaLeaf, HEX.lt1),
    cal: await icon(fa.FaCalendarDay, HEX.lt1),
    bull: await icon(fa.FaBullhorn, HEX.lt1),
    plus: await icon(fa.FaPlus, HEX.lt1),
    minus: await icon(fa.FaMinus, HEX.lt1),
    check: await icon(fa.FaCheck, HEX.lt1),
    times: await icon(fa.FaTimes, HEX.lt1),
    up: await icon(fa.FaThumbsUp, HEX.dk2),
    down: await icon(fa.FaThumbsDown, HEX.lt1),
    clock: await icon(fa.FaClock, HEX.lt1),
    plate: await icon(fa.FaUtensils, HEX.lt1),
    moon: await icon(fa.FaMoon, HEX.lt1),
    book: await icon(fa.FaBook, HEX.lt1),
  };
  const circleIcon = (s, data, x, y, d, fill, name) => {
    s.addShape(pres.ShapeType.ellipse, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: name + " circle" });
    const p = d * 0.25;
    s.addImage({ data, x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, objectName: name + " icon" });
  };
  const card = (s, x, y, w, h, fill, name) =>
    s.addShape(pres.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { color: fill }, objectName: name });

  // 1. Title
  pres.addSection({ title: "Intro" });
  let s = pres.addSlide({ masterName: "Title Dark", sectionTitle: "Intro" });
  s.addText("Intermittent Fasting (16:8)", { placeholder: "title" });
  s.addText("Eat during an 8-hour window, fast for 16 hours\nMy 3-day trial, the claims, the evidence, and my verdict", { placeholder: "body" });
  s.addShape(pres.ShapeType.ellipse, { x: 9.6, y: 1.9, w: 3.0, h: 3.0, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "Hero circle" });
  s.addImage({ data: await icon(fa.FaClock, HEX.dk2), x: 10.35, y: 2.65, w: 1.5, h: 1.5, objectName: "Hero icon" });
  s.addText("HLTH 640 \u00b7 Diet Presentation \u00b7 [Your name]", { x: 0.8, y: 6.5, w: 8, h: 0.4, fontSize: 14, color: C.accent3, margin: 0, isTextBox: true, objectName: "Byline" });
  s.addNotes("See script.md for full speaker notes.");

  // 2. What is the diet
  pres.addSection({ title: "The diet" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "The diet" });
  s.addText("What is intermittent fasting?", { placeholder: "title" });
  circleIcon(s, ic.clock, 0.6, 1.6, 0.7, C.accent1, "Description");
  s.addText([
    { text: "It sets when you eat, not what you eat.", options: { bold: true, breakLine: true } },
    { text: "No foods are banned and nothing has to be counted.", options: { breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 8 } },
    { text: "16:8 (what I did): ", options: { bold: true, color: C.accent1 } },
    { text: "fast for 16 hours, eat within 8 [e.g., 12 pm to 8 pm]", options: { breakLine: true } },
    { text: "5:2: ", options: { bold: true, color: C.text2 } },
    { text: "eat normally 5 days, about 500 to 600 kcal on 2 days", options: { breakLine: true } },
    { text: "Alternate-day: ", options: { bold: true, color: C.text2 } },
    { text: "fast or nearly fast every other day", options: { breakLine: true } },
    { text: "During the fast: ", options: { bold: true, color: C.accent6 } },
    { text: "water, black coffee and plain tea only" },
  ], { x: 1.5, y: 1.55, w: 5.6, h: 4.8, fontSize: 18, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 8, isTextBox: true, objectName: "Description text" });
  s.addChart(pres.ChartType.doughnut, [{ name: "Hours", labels: ["Fasting: 16 hours", "Eating window: 8 hours"], values: [16, 8] }], {
    x: 7.4, y: 1.5, w: 5.4, h: 5.0, holeSize: 55,
    showTitle: true, title: "A 16:8 day (hours)", titleFontSize: 14, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
    chartColors: [HEX.dk2, HEX.accent2],
    showValue: false, showPercent: false, showLabel: false, dataLabelColor: HEX.lt1, dataLabelFontSize: 16, dataLabelFontBold: true, dataLabelFontFace: "+mn-lt",
    showLegend: true, legendPos: "b", legendFontSize: 16, legendColor: HEX.dk1, legendFontFace: "+mn-lt",
    objectName: "Fasting clock chart",
  });

  // 3. Experience
  pres.addSection({ title: "My experience" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "My experience" });
  s.addText("My 3 days: what I ate in my window", { placeholder: "title" });
  const expCol = (x, fill, iconData, head, headCol, items, name) => {
    card(s, x, 1.5, 5.95, 3.95, fill, name + " card");
    circleIcon(s, iconData, x + 0.3, 1.7, 0.6, headCol, name);
    s.addText(head, { x: x + 1.05, y: 1.7, w: 4.7, h: 0.6, fontSize: 20, bold: true, color: headCol, valign: "middle", margin: 0, isTextBox: true, objectName: name + " heading" });
    s.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } })),
      { x: x + 0.3, y: 2.5, w: 5.35, h: 2.8, fontSize: 18, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 10, isTextBox: true, objectName: name + " list" });
  };
  expCol(0.6, C.background2, ic.check, "Balanced meals", C.accent1, [
    "Oats with almond milk; moin moin (bean pudding)",
    "Grilled chicken salad; chicken Caesar salad",
    "Grain bowl: chickpeas, broccoli, brown rice",
    "Chicken stew, rice and a big side of broccoli",
  ], "Balanced");
  expCol(6.8, "FBEDE8", ic.plate, "Heavy meals and treats", C.accent6, [
    "Jollof rice with chicken and plantain",
    "Fried rice; rice with beef",
    "Pounded yam with egusi soup",
    "An a\u00e7a\u00ed bowl and homemade cake",
  ], "Heavy");
  card(s, 0.6, 5.65, 12.15, 1.05, C.text2, "Takeaway card");
  s.addText([{ text: "Bottom line: ", options: { bold: true, color: C.accent4 } }, { text: "I could keep my usual foods, but IF doesn't say what to eat, so food quality was up to me. [How the fasting hours felt]", options: { color: C.background1 } }],
    { x: 0.9, y: 5.65, w: 11.6, h: 1.05, fontSize: 16, valign: "middle", margin: 0, isTextBox: true, objectName: "Takeaway text" });
  s.addNotes("See script.md for full speaker notes.");

  // 3b. Photos
  s = pres.addSlide({ masterName: "Photos", sectionTitle: "My experience" });
  s.addText("My plates", { placeholder: "title" });
  for (let i = 0; i < 6; i++) {
    const fx = 0.6 + (i % 3) * 4.15, fy = 1.5 + Math.floor(i / 3) * 2.7;
    card(s, fx, fy, 3.85, 2.5, C.background2, "Photo frame " + (i + 1));
    s.addText("Click the picture icon to add a meal photo, then delete this frame", { x: fx + 0.3, y: fy + 0.3, w: 3.25, h: 1.9, fontSize: 12, color: C.accent5, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: "Photo hint " + (i + 1) });
  }

  // 4. Claims
  pres.addSection({ title: "Claims" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Claims" });
  s.addText("What IF claims, and what the evidence says", { placeholder: "title" });
  const hdr = (t) => ({ text: t, options: { bold: true, color: C.background1, fill: { color: C.text2 } } });
  const verdict = (t, col) => ({ text: t, options: { bold: true, color: col } });
  const rows = [
    [hdr("Claim"), hdr("Evidence"), hdr("Accurate?")],
    ["Lose weight without counting calories", "Works because a shorter window means eating less. With equal calories, IF lost no more weight than regular dieting over 12 months (Liu 2022)", verdict("Partly", C.accent2)],
    ["Flips a \u201cmetabolic switch\u201d to burn fat", "After about 12 hours, the body does use more fat for fuel. Total fat loss still depends on the calorie deficit", verdict("Partly", C.accent2)],
    ["Boosts your metabolism", "Short fasts don't meaningfully raise metabolic rate. Results match ordinary calorie cutting", verdict("Misleading", C.accent6)],
    ["Improves insulin sensitivity and blood pressure", "Shown even without weight loss when eating ended early in the day (Sutton 2018)", verdict("Mostly true", C.accent1)],
    ["Triggers autophagy and longer life", "Strong data in animals; not yet proven in humans", verdict("Unproven", C.accent6)],
  ];
  s.addTable(rows, {
    x: 0.6, y: 1.5, w: 12.15, colW: [3.6, 6.75, 1.8], fontSize: 14, color: C.text1, valign: "middle",
    border: { type: "solid", pt: 0.75, color: HEX.lt2 }, fill: { color: C.background1 }, rowH: [0.5, 0.9, 0.85, 0.85, 0.85, 0.85], margin: 0.08,
    objectName: "Claims table",
  });

  // 5. Positives & negatives
  pres.addSection({ title: "Evaluation" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Evaluation" });
  s.addText("Positives and negatives, using class material", { placeholder: "title" });
  const col = (x, fill, iconData, head, headCol, items, name) => {
    card(s, x, 1.55, 5.95, 5.15, fill, name + " card");
    circleIcon(s, iconData, x + 0.3, 1.8, 0.65, headCol, name);
    s.addText(head, { x: x + 1.1, y: 1.8, w: 4.6, h: 0.65, fontSize: 22, bold: true, color: headCol, valign: "middle", margin: 0, isTextBox: true, objectName: name + " heading" });
    s.addText(items.map((t, i) => ({ text: t, options: { bullet: true, breakLine: i < items.length - 1 } })),
      { x: x + 0.3, y: 2.65, w: 5.35, h: 3.9, fontSize: 15, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 8, isTextBox: true, objectName: name + " list" });
  };
  col(0.6, C.background2, ic.plus, "Positives", C.accent1, [
    "Simple: no foods banned, nothing to count or buy",
    "Fits cultural foods, so it's easier to keep up",
    "Cuts late-night snacking, which lowers total calories",
    "Can improve insulin sensitivity and blood pressure",
    "Weight loss similar to standard calorie restriction",
  ], "Positives");
  col(6.8, "FBEDE8", ic.minus, "Negatives", C.accent6, [
    "No guidance on food quality: you can still miss fruit, vegetable and fiber goals, or go over 10% of calories from added sugar",
    "Hunger, irritability and headaches; overeating when the window opens",
    "Fewer meals make it harder to meet protein and calcium needs",
    "Not for pregnancy, eating-disorder history, teens, or diabetes medications",
  ], "Negatives");

  // 6. Myths & truths
  pres.addSection({ title: "Myths" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Myths" });
  s.addText("Dieting myths and truths", { placeholder: "title" });
  const mt = [
    [false, "\u201cFasting puts you in starvation mode\u201d", "A 16-hour fast doesn't slow metabolism. That takes days of severe restriction"],
    [false, "\u201cIn your window, eat anything\u201d", "Calories and nutrients still count. Cake in the window is still cake"],
    [false, "\u201cIF burns more fat than dieting\u201d", "With equal calories, fat loss is about the same (Liu 2022)"],
    [true, "Weight loss needs a calorie deficit", "IF is one way to create it, by shrinking the time you have to eat"],
    [true, "The best diet is the one you can stick to", "Long-term studies show adherence matters more than the method"],
  ];
  mt.forEach(([isTrue, head, body], i) => {
    const y = 1.5 + i * 1.04;
    const colr = isTrue ? C.accent1 : C.accent6;
    card(s, 0.6, y, 12.15, 0.9, i % 2 ? C.background1 : C.background2, "Row " + (i + 1) + " card");
    circleIcon(s, isTrue ? ic.check : ic.times, 0.8, y + 0.15, 0.6, colr, "Row " + (i + 1));
    s.addText(isTrue ? "TRUTH" : "MYTH", { x: 1.6, y, w: 1.2, h: 0.9, fontSize: 14, bold: true, color: colr, valign: "middle", margin: 0, isTextBox: true, objectName: "Row " + (i + 1) + " tag" });
    s.addText(head, { x: 2.8, y, w: 4.3, h: 0.9, fontSize: 16, bold: true, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "Row " + (i + 1) + " myth" });
    s.addText(body, { x: 7.2, y, w: 5.35, h: 0.9, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "Row " + (i + 1) + " fact" });
  });

  // 7. Verdict
  pres.addSection({ title: "Verdict" });
  s = pres.addSlide({ masterName: "Title Dark", sectionTitle: "Verdict" });
  s.addText("My verdict: thumbs up, with conditions", { placeholder: "title" });
  s.addText([
    { text: "Easy to follow, and I kept my cultural foods", options: { bullet: true, breakLine: true } },
    { text: "Works by cutting calories, about as well as regular dieting", options: { bullet: true, breakLine: true } },
    { text: "Only healthy if the window is filled with good food", options: { bullet: true, breakLine: true } },
    { text: "Not for everyone: check with a doctor first", options: { bullet: true } },
  ], { placeholder: "body", paraSpaceAfter: 6 });
  s.addShape(pres.ShapeType.ellipse, { x: 9.6, y: 1.9, w: 3.0, h: 3.0, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "Verdict circle" });
  s.addImage({ data: ic.up, x: 10.35, y: 2.6, w: 1.5, h: 1.5, objectName: "Thumbs up icon" });

  // 8. References
  pres.addSection({ title: "References" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "References" });
  s.addText("References", { placeholder: "title" });
  const refs = [
    "de Cabo, R., & Mattson, M. P. (2019). Effects of intermittent fasting on health, aging, and disease. New England Journal of Medicine, 381(26), 2541\u20132551.",
    "Liu, D., et al. (2022). Calorie restriction with or without time-restricted eating in weight loss. New England Journal of Medicine, 386(16), 1495\u20131504.",
    "Lowe, D. A., et al. (2020). Effects of time-restricted eating on weight loss (TREAT trial). JAMA Internal Medicine, 180(11), 1491\u20131499.",
    "Sutton, E. F., et al. (2018). Early time-restricted feeding improves insulin sensitivity, blood pressure, and oxidative stress even without weight loss in men with prediabetes. Cell Metabolism, 27(6), 1212\u20131221.",
    "Trepanowski, J. F., et al. (2017). Effect of alternate-day fasting vs daily calorie restriction on weight loss. JAMA Internal Medicine, 177(7), 930\u2013938.",
    "U.S. Department of Agriculture & U.S. Department of Health and Human Services. (2020). Dietary Guidelines for Americans, 2020\u20132025.",
  ];
  circleIcon(s, ic.book, 0.6, 1.55, 0.65, C.accent1, "References");
  s.addText(refs.map((t, i) => ({ text: t, options: { breakLine: i < refs.length - 1, indentLevel: 0 } })),
    { x: 1.5, y: 1.5, w: 11.2, h: 5.2, fontSize: 14, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 8, isTextBox: true, objectName: "Reference list" });

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
