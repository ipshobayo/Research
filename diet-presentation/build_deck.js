const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const { applyTheme } = require("/root/.claude/skills/synced/2e12ce6f-91f7-4a9d-b0a8-3f2aed8499c7_3b13abfd-4169-4c7b-bd99-bb694e978893/pptx/scripts/apply_theme.js");

const OUT = process.argv[2];
const fs = require("fs");
const path = require("path");
const PHOTO_DIR = "/home/user/Research/diet-presentation/photos/clean";
// photo: file in PHOTO_DIR (empty frame until it exists); null = no photo was taken
// rough carb estimates (g) from typical portions
const CARBS = { 1: "about 110 g", 2: "about 115 g", 3: "about 65 g" };
const DAYS = {
  1: [
    { caption: "Chicken Caesar salad", photo: "day1_chicken_caesar.jpg" },
    { caption: "Pounded yam with egusi soup", photo: "day1_pounded_yam_egusi.jpg" },
  ],
  2: [
    { caption: "Grain bowl: chickpeas, chicken, vegetables, brown rice", photo: "day2_grain_bowl.jpg" },
    { caption: "Chicken stew with rice and broccoli", photo: "day2_chicken_stew.jpg" },
  ],
  3: [
    { caption: "Grilled chicken salad with a fruit cup", photo: "day3_chicken_salad.jpg" },
    { caption: "Moin moin (bean pudding)", photo: "day3_moin_moin.jpg" },
  ],
};
const THEME = {
  name: "Living Low Carb",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1E2B22", lt1: "FFFFFF", dk2: "1F4D36", lt2: "EEF4EE",
    accent1: "2E7D4F", accent2: "E07A5F", accent3: "8DB580", accent4: "F2C14E",
    accent5: "5B6B61", accent6: "B23A3A", hlink: "2E7D4F", folHlink: "5B6B61",
  },
};
const HEX = THEME.colors;
const NEG_FILL = "FBEDE8";

// Numbered references, cited as superscripts
const REFS = [
  "Bowden, J. (2013). Living Low Carb: Controlled-Carbohydrate Eating for Long-Term Weight Loss (rev. ed.). Sterling.",
  "Gardner, C. D., et al. (2018). Effect of low-fat vs low-carbohydrate diet on 12-month weight loss in overweight adults (DIETFITS). JAMA, 319(7), 667\u2013679. https://doi.org/10.1001/jama.2018.0245",
  "Hall, K. D., et al. (2015). Calorie for calorie, dietary fat restriction results in more body fat loss than carbohydrate restriction in people with obesity. Cell Metabolism, 22(3), 427\u2013436. https://doi.org/10.1016/j.cmet.2015.07.021",
  "Evert, A. B., et al. (2019). Nutrition therapy for adults with diabetes or prediabetes: A consensus report. Diabetes Care, 42(5), 731\u2013754. https://doi.org/10.2337/dci19-0014",
  "Institute of Medicine. (2005). Dietary Reference Intakes for Energy, Carbohydrate, Fiber, Fat, Fatty Acids, Cholesterol, Protein, and Amino Acids. National Academies Press. https://doi.org/10.17226/10490",
  "U.S. Department of Agriculture & U.S. Department of Health and Human Services. (2026). Dietary Guidelines for Americans, 2025\u20132030. https://www.dietaryguidelines.gov",
  "Kreitzman, S. N., Coxon, A. Y., & Szaz, K. F. (1992). Glycogen storage: Illusions of easy weight loss, excessive weight regain, and distortions in estimates of body composition. American Journal of Clinical Nutrition, 56(1 Suppl), 292S\u2013293S. https://doi.org/10.1093/ajcn/56.1.292S",
  "Hall, K. D., & Guo, J. (2017). Obesity energetics: Body weight regulation and the effects of diet composition. Gastroenterology, 152(7), 1718\u20131727. https://doi.org/10.1053/j.gastro.2017.01.052",
  "Weigle, D. S., et al. (2005). A high-protein diet induces sustained reductions in appetite, ad libitum caloric intake, and body weight despite compensatory changes in diurnal plasma leptin and ghrelin concentrations. American Journal of Clinical Nutrition, 82(1), 41\u201348. https://doi.org/10.1093/ajcn/82.1.41",
];
// t("text", "1,2") -> runs with a superscript citation
const t = (text, cite, opts = {}) => {
  const runs = [{ text, options: { ...opts } }];
  if (cite) runs.push({ text: cite, options: { ...opts, superscript: true } });
  return runs;
};

async function icon(Comp, color) {
  const svg = RDS.renderToStaticMarkup(React.createElement(Comp, { color: "#" + color, size: 256 }));
  const buf = await sharp(Buffer.from(svg)).resize(256, 256).png().toBuffer();
  return "image/png;base64," + buf.toString("base64");
}

(async () => {
  const pres = new pptxgen();
  pres.layout = "LAYOUT_WIDE";
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Living Low Carb: Diet Presentation";
  const C = pres.SchemeColor;

  const titlePh = { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 0.9, fontSize: 36, bold: true, color: C.text2, valign: "middle", margin: 0 }, text: "" } };
  const slideNum = { x: 12.3, y: 6.95, w: 0.6, h: 0.35, fontSize: 11, color: C.accent5, align: "right" };
  pres.defineSlideMaster({
    title: "Title Dark", background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 2.0, w: 8.2, h: 1.8, fontSize: 44, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 4.0, w: 8.2, h: 2.4, fontSize: 20, align: "left", color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "Verdict Dark", background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.8, y: 1.1, w: 8.2, h: 1.1, fontSize: 40, bold: true, color: C.background1, valign: "bottom", align: "left", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.8, y: 2.5, w: 8.2, h: 4.4, fontSize: 19, align: "left", color: C.background2, valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({ title: "Content", background: { color: C.background1 }, slideNumber: slideNum, objects: [titlePh] });
  pres.defineSlideMaster({ title: "Day Photos", background: { color: C.background1 }, slideNumber: slideNum, objects: [titlePh] });

  const ic = {
    leaf: await icon(fa.FaLeaf, HEX.lt1), down: await icon(fa.FaThumbsDown, HEX.lt1), cal: await icon(fa.FaCalendarDay, HEX.lt1),
    plus: await icon(fa.FaPlus, HEX.lt1), minus: await icon(fa.FaMinus, HEX.lt1),
    check: await icon(fa.FaCheck, HEX.lt1), times: await icon(fa.FaTimes, HEX.lt1),
    up: await icon(fa.FaThumbsUp, HEX.dk2), book: await icon(fa.FaBook, HEX.lt1),
    heart: await icon(fa.FaHeartbeat, HEX.lt1),
  };
  const circleIcon = (s, data, x, y, d, fill, name) => {
    s.addShape(pres.ShapeType.ellipse, { x, y, w: d, h: d, fill: { color: fill }, line: { color: fill }, objectName: name + " circle" });
    const p = d * 0.25;
    s.addImage({ data, x: x + p, y: y + p, w: d - 2 * p, h: d - 2 * p, objectName: name + " icon" });
  };
  const card = (s, x, y, w, h, fill, name) =>
    s.addShape(pres.ShapeType.roundRect, { x, y, w, h, rectRadius: 0.12, fill: { color: fill }, line: { color: fill }, objectName: name });
  const bulletRuns = (items, opts = {}) => {
    const out = [];
    items.forEach((it, i) => {
      const runs = Array.isArray(it) ? it : [{ text: it, options: {} }];
      runs.forEach((r, j) => {
        const o = { ...opts, ...r.options };
        if (j === 0) o.bullet = true;
        if (j === runs.length - 1 && i < items.length - 1) o.breakLine = true;
        out.push({ text: r.text, options: o });
      });
    });
    return out;
  };
  const hdr = (x) => ({ text: x, options: { bold: true, color: C.background1, fill: { color: C.text2 } } });
  const cell = (text, cite, o = {}) => ({ text: t(text, cite, o) });

  // 1. Title
  pres.addSection({ title: "Intro" });
  let s = pres.addSlide({ masterName: "Title Dark", sectionTitle: "Intro" });
  s.addText("Living Low Carb", { placeholder: "title" });
  s.addText("[Your name]\n[Student ID]\nHLTH 640", { placeholder: "body" });
  s.addShape(pres.ShapeType.ellipse, { x: 9.6, y: 1.9, w: 3.0, h: 3.0, fill: { color: C.accent3 }, line: { color: C.accent3 }, objectName: "Hero circle" });
  s.addImage({ data: await icon(fa.FaLeaf, HEX.dk2), x: 10.35, y: 2.65, w: 1.5, h: 1.5, objectName: "Hero icon" });
  s.addNotes("Hi, I'm [name]. For my diet project I tried Living Low Carb for three days. I'll explain what the diet is, how my three days went, what the diet claims, whether the evidence backs those claims up, and my verdict.");

  // 2. What is it
  pres.addSection({ title: "The diet" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "The diet" });
  s.addText("What is Living Low Carb?", { placeholder: "title" });
  circleIcon(s, ic.leaf, 0.6, 1.6, 0.7, C.accent1, "Description");
  s.addText(bulletRuns([
    t("Book by Jonny Bowden, PhD, a certified nutrition specialist", "1"),
    t("Reviews the major low-carb diets (Atkins, South Beach, Zone) and says each person should find their own carb level", "1"),
    [{ text: "Eat: ", options: { bold: true, color: C.accent1 } }, ...t("meat, fish, eggs, non-starchy vegetables, nuts, olive oil, avocado, berries", "1")],
    [{ text: "Limit: ", options: { bold: true, color: C.accent6 } }, ...t("sugar, white flour, rice, potatoes, soda, juice, processed snacks", "1")],
    [{ text: "Carbs: ", options: { bold: true } }, ...t("about 20 g/day (strict) up to about 100 g (moderate)", "1")],
  ]), { x: 1.5, y: 1.55, w: 5.7, h: 5.0, fontSize: 17, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 10, isTextBox: true, objectName: "Description text" });
  s.addChart(pres.ChartType.bar, [{ name: "Carbs (g/day)", labels: ["Typical U.S. adult", "RDA minimum", "Living Low Carb (moderate)", "Living Low Carb (strict)"], values: [250, 130, 100, 20] }], {
    x: 7.4, y: 1.5, w: 5.4, h: 4.9, barDir: "bar",
    showTitle: true, title: "Daily carbohydrate (grams, approx.)", titleFontSize: 14, titleColor: HEX.dk2, titleFontFace: "+mn-lt",
    chartColors: [HEX.accent5, HEX.accent4, HEX.accent3, HEX.accent1],
    showValue: true, dataLabelPosition: "outEnd", dataLabelFontSize: 12, dataLabelColor: HEX.dk1, dataLabelFontFace: "+mn-lt",
    catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 12, catAxisLabelFontFace: "+mn-lt", catAxisOrientation: "maxMin",
    valAxisHidden: true, valGridLine: { style: "none" }, catGridLine: { style: "none" }, showLegend: false, valAxisMaxVal: 300,
    objectName: "Carb comparison chart",
  });
  s.addText("RDA and AMDR from the Institute of Medicine (2005); typical intake is an approximate U.S. average.", { x: 7.4, y: 6.45, w: 5.4, h: 0.35, fontSize: 10, color: C.accent5, margin: 0, isTextBox: true, objectName: "Chart source" });
  s.addNotes("Living Low Carb is a book by Jonny Bowden, a certified nutrition specialist. Instead of one fixed menu, he reviews the popular low-carb diets, like Atkins, South Beach and the Zone, and says each person should find their own carb level. You eat meat, fish, eggs, non-starchy vegetables, nuts, olive oil, avocado and berries. You limit sugar, white flour, rice, potatoes, soda and processed snacks. The chart shows how big a change that is: a typical American eats around 250 grams of carbs a day, the RDA is 130 grams, and this diet ranges from about 100 grams down to 20.");

  // 3. Meal plan table
  pres.addSection({ title: "My experience" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "My experience" });
  s.addText("My three days", { placeholder: "title" });
  const rowLbl = (x) => ({ text: x, options: { bold: true, fill: { color: C.background2 } } });
  const skip = { text: "Skipped (no breakfast)", options: { italic: true, color: C.accent5 } };
  s.addTable([
    [hdr(""), hdr("Day 1"), hdr("Day 2"), hdr("Day 3")],
    [rowLbl("Morning"), skip, { ...skip }, { ...skip }],
    [rowLbl("Meal 1"), DAYS[1][0].caption, DAYS[2][0].caption, DAYS[3][0].caption],
    [rowLbl("Meal 2"), DAYS[1][1].caption, DAYS[2][1].caption, DAYS[3][1].caption],
    [rowLbl("Approx. carbs (estimate)"), CARBS[1], CARBS[2], CARBS[3]],
  ], {
    x: 0.6, y: 1.5, w: 12.15, colW: [2.25, 3.3, 3.3, 3.3], rowH: [0.55, 0.75, 1.1, 1.1, 0.8],
    fontSize: 14, color: C.text1, valign: "middle", margin: 0.1,
    border: { type: "solid", pt: 0.75, color: HEX.lt2 }, fill: { color: C.background1 }, objectName: "Meal plan table",
  });
  s.addNotes("Here's an overview of my three days. I skipped breakfast every day, so I ate lunch, dinner and snacks. [Walk through the table briefly; the next three slides show the photos.]");

  // 4-6. Day photo slides
  for (const d of [1, 2, 3]) {
    s = pres.addSlide({ masterName: "Day Photos", sectionTitle: "My experience" });
    s.addText("What I ate: Day " + d, { placeholder: "title" });
    const meals = DAYS[d];
    const SZ = 3.3, GAP = 0.5, total = meals.length * SZ + (meals.length - 1) * GAP;
    meals.forEach((m, i) => {
      const fx = (13.333 - total) / 2 + i * (SZ + GAP);
      const photo = m.photo && path.join(PHOTO_DIR, m.photo);
      if (photo && fs.existsSync(photo)) {
        s.addImage({ path: photo, x: fx, y: 1.45, w: SZ, h: SZ, rounding: false, altText: m.caption, objectName: `Day ${d} photo ${i + 1}` });
      } else {
        card(s, fx, 1.45, SZ, SZ, C.background2, `Day ${d} frame ${i + 1}`);
        s.addText(m.photo === null ? "No photo" : "Drag a photo here, then delete this frame", { x: fx + 0.3, y: 1.75, w: SZ - 0.6, h: SZ - 0.6, fontSize: 12, color: C.accent5, align: "center", valign: "middle", margin: 0, isTextBox: true, objectName: `Day ${d} hint ${i + 1}` });
      }
      s.addText(m.caption, { x: fx, y: 4.85, w: SZ, h: 0.7, fontSize: 15, color: C.text1, align: "center", valign: "top", margin: 0, isTextBox: true, objectName: `Day ${d} caption ${i + 1}` });
    });
    card(s, 0.6, 5.75, 12.15, 0.85, C.background2, `Day ${d} window card`);
    circleIcon(s, ic.cal, 0.8, 5.87, 0.6, C.accent1, `Day ${d}`);
    s.addText([{ text: "Carbs that day (my estimate): ", options: { bold: true, color: C.accent1 } }, { text: CARBS[d], options: {} }, { text: "    Diet target: ", options: { bold: true, color: C.accent1 } }, { text: "20 to 100 g", options: {} }],
      { x: 1.6, y: 5.75, w: 10.9, h: 0.85, fontSize: 16, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: `Day ${d} window text` });
    s.addText("Photos: author's own meals, [dates].", { x: 0.6, y: 6.85, w: 8, h: 0.35, fontSize: 10, italic: true, color: C.accent5, margin: 0, isTextBox: true, objectName: `Day ${d} photo credit` });
    s.addNotes(`Day ${d}. I skipped breakfast again. [Describe each meal in the photos, roughly how many carbs, and how you felt that day.]`);
  }

  // 7. My experience
  s = pres.addSlide({ masterName: "Content", sectionTitle: "My experience" });
  s.addText("My experience", { placeholder: "title" });
  card(s, 0.6, 1.5, 12.15, 5.2, C.background2, "Experience card");
  circleIcon(s, ic.heart, 0.9, 1.8, 0.7, C.accent1, "Experience");
  s.addText(bulletRuns([
    "I skipped breakfast every day. That isn't part of the diet, but it cut out a carb-heavy meal",
    "Low-carb wins: chicken Caesar salad, grilled chicken salad, moin moin (protein and fiber), broccoli",
    t("I got hungry. Protein made me physically full, as research predicts, but I wasn't satisfied; I kept wanting my usual carbs", "9"),
    "As a Yoruba Nigerian, most of my meals are built on carbs: rice, yam, pounded yam. Only Day 3 came close to the target",
    t("It clashed with my own heart-health habits: cutting carbs meant more meat and soups made with red palm oil, which is high in saturated fat and which I usually limit", "6"),
  ]), { x: 1.9, y: 1.8, w: 10.5, h: 4.7, fontSize: 18, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 12, isTextBox: true, objectName: "Experience list" });
  s.addNotes("I'll be honest: I didn't like this plan. I skipped breakfast every day, which isn't part of the diet but did cut out one carb-heavy meal. My best low-carb meals were the two chicken salads, moin moin, and broccoli. But I got hungry. Protein made me physically full, which matches research showing high-protein diets reduce appetite, but I wasn't satisfied; I kept wanting my usual carbs. As a Yoruba Nigerian, most of my meals are built on carbs, like rice, yam and pounded yam. By my estimates only Day 3 came close to the diet's target. It also clashed with habits I already had. I normally limit soups made with red palm oil, because palm oil is high in saturated fat, which raises LDL cholesterol. Cutting carbs pushed me toward more meat and more of those soups.");

  // 8. Claims
  pres.addSection({ title: "Claims" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Claims" });
  s.addText("Claims made by the diet", { placeholder: "title" });
  const v = (x, col) => ({ text: x, options: { bold: true, color: col } });
  s.addTable([
    [hdr("Claim"), hdr("What the evidence shows"), hdr("Verdict")],
    [cell("Cutting carbs lowers insulin, which unlocks fat burning", "1"), cell("Insulin does fall, but with equal calories, low carb did not burn more body fat in a controlled study", "3"), v("Partly supported", C.accent2)],
    [cell("Lose weight without counting calories", "1"), cell("Protein and fat are filling, so people eat less. Calories still count", "8"), v("Partly supported", C.accent2)],
    [cell("Fast results in the first week", "1"), cell("Mostly water: each gram of stored glycogen holds about 3 g of water", "7"), v("Misleading", C.accent6)],
    [cell("Better blood sugar, triglycerides and HDL", "1"), cell("Supported, especially in type 2 diabetes; LDL may rise for some", "4"), v("Supported", C.accent1)],
    [cell("One size does not fit all", "1"), cell("Reasonable, but low carb and low fat gave about the same weight loss at 12 months", "2"), v("Overstated", C.accent2)],
  ], {
    x: 0.6, y: 1.5, w: 12.15, colW: [3.9, 6.25, 2.0], rowH: [0.5, 0.9, 0.85, 0.85, 0.85, 0.85], fontSize: 14, color: C.text1, valign: "middle", margin: 0.08,
    border: { type: "solid", pt: 0.75, color: HEX.lt2 }, fill: { color: C.background1 }, objectName: "Claims table",
  });
  s.addNotes("The diet makes five main claims. One: cutting carbs lowers insulin and unlocks fat burning. Insulin does fall, but in a controlled study by Kevin Hall, with equal calories, low carb did not burn more body fat. Partly supported. Two: you lose weight without counting calories. Protein and fat are filling, so people eat less, but calories still count. Three: fast results in the first week. Misleading; that's mostly water, because each gram of glycogen holds about 3 grams of water. Four: better blood sugar, triglycerides and HDL. Supported, especially for type 2 diabetes, though LDL can rise. Five: one size doesn't fit all. Reasonable, but the DIETFITS study found low carb and low fat gave about the same weight loss after 12 months.");

  // 9. Positives & negatives
  pres.addSection({ title: "Evaluation" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Evaluation" });
  s.addText("Positives and negatives", { placeholder: "title" });
  const col = (x, fill, iconData, head, headCol, items, name) => {
    card(s, x, 1.5, 5.95, 5.2, fill, name + " card");
    circleIcon(s, iconData, x + 0.3, 1.75, 0.65, headCol, name);
    s.addText(head, { x: x + 1.1, y: 1.75, w: 4.6, h: 0.65, fontSize: 22, bold: true, color: headCol, valign: "middle", margin: 0, isTextBox: true, objectName: name + " heading" });
    s.addText(bulletRuns(items), { x: x + 0.3, y: 2.6, w: 5.35, h: 4.0, fontSize: 17, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 12, isTextBox: true, objectName: name + " list" });
  };
  col(0.6, C.background2, ic.plus, "Positives", C.accent1, [
    t("Cuts added sugar and highly processed food, as the 2025\u20132030 Dietary Guidelines advise", "6"),
    t("Built on whole foods: vegetables, protein, nuts, healthy fats", "1,6"),
    t("More protein means more fullness and less hunger", "8"),
    t("Helps blood sugar control and triglycerides", "4"),
    t("Flexible carb level; no special products to buy", "1"),
  ], "Positives");
  col(6.8, NEG_FILL, ic.minus, "Negatives", C.accent6, [
    t("Strict levels fall below the AMDR (45 to 65% of calories from carbs) and the 130 g RDA", "5"),
    t("Hard to meet fiber goals (25 g women, 38 g men) without grains, beans and fruit", "5"),
    t("Easy to overdo saturated fat (limit: under 10% of calories)", "6"),
    t("\u201cLow-carb flu\u201d early on: headache, fatigue, constipation", "1"),
    "Hard to fit with cultural staples like rice and yam (personal trial)",
  ], "Negatives");
  s.addNotes("Positives: it cuts added sugar and highly processed food, which the 2025 to 2030 Dietary Guidelines tell us to limit. It's built on whole foods. More protein means more fullness. It helps blood sugar and triglycerides. And it's flexible, with nothing special to buy. Negatives: strict levels fall below the AMDR of 45 to 65 percent of calories from carbohydrate and below the 130-gram RDA. It's hard to meet fiber goals, 25 grams for women and 38 for men, without grains, beans and fruit. It's easy to overdo saturated fat. Many people get low-carb flu at first. And for me, it was hard to fit with cultural staples like rice and yam.");

  // 10. Myths
  pres.addSection({ title: "Myths" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "Myths" });
  s.addText("Dieting myths and facts", { placeholder: "title" });
  const mt = [
    [false, "\u201cCarbs make you fat\u201d", "Weight gain comes from a sustained calorie surplus, not one macronutrient", "8"],
    [false, "\u201cI lost 5 lb of fat in 3 days\u201d", "Early weight change is mostly glycogen and water; fat loss takes weeks", "7"],
    [false, "\u201cOn low carb, fat is unlimited\u201d", "Fat has 9 kcal per gram, more than double carbs or protein (4 kcal)", "5"],
    [false, "\u201cSkipping breakfast boosts fat burning\u201d", "Total calories over the day matter more than meal timing", "8"],
    [true, "The best diet is the one you can stick to", "Adherence predicts results more than the carb-to-fat ratio", "2"],
  ];
  mt.forEach(([isTrue, head, body, cite], i) => {
    const y = 1.5 + i * 1.04;
    const colr = isTrue ? C.accent1 : C.accent6;
    card(s, 0.6, y, 12.15, 0.9, i % 2 ? C.background1 : C.background2, "Row " + (i + 1) + " card");
    circleIcon(s, isTrue ? ic.check : ic.times, 0.8, y + 0.15, 0.6, colr, "Row " + (i + 1));
    s.addText(isTrue ? "FACT" : "MYTH", { x: 1.6, y, w: 1.0, h: 0.9, fontSize: 14, bold: true, color: colr, valign: "middle", margin: 0, isTextBox: true, objectName: "Row " + (i + 1) + " tag" });
    s.addText(head, { x: 2.6, y, w: 4.5, h: 0.9, fontSize: 16, bold: true, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "Row " + (i + 1) + " myth" });
    s.addText(t(body, cite), { x: 7.2, y, w: 5.35, h: 0.9, fontSize: 14, color: C.text1, valign: "middle", margin: 0, isTextBox: true, objectName: "Row " + (i + 1) + " fact" });
  });
  s.addNotes("Some myths I heard while researching. Carbs make you fat: myth; weight gain comes from a calorie surplus, not one nutrient. I lost five pounds of fat in three days: myth; that's mostly glycogen and water. On low carb, fat is unlimited: myth; fat has 9 calories per gram. Skipping breakfast boosts fat burning: myth; total calories over the day matter more than timing. And a fact: the best diet is the one you can stick to.");

  // 11. Verdict
  pres.addSection({ title: "Verdict" });
  s = pres.addSlide({ masterName: "Verdict Dark", sectionTitle: "Verdict" });
  s.addText("Verdict: thumbs down", { placeholder: "title" });
  s.addText(bulletRuns([
    "Left me hungry: full, but never satisfied (personal trial)",
    t("Hard to stick with: my cultural staples are carbs, and adherence matters most", "2"),
    t("Pushed me toward saturated fat, against my cholesterol goals", "6"),
    t("Strict versions cut fiber-rich foods like beans, oats and fruit", "5,6"),
    t("No better than low fat at 12 months; weight loss comes from calories", "2,8"),
    [{ text: "What I'll keep: ", options: { bold: true, color: C.accent4 } }, { text: "less added sugar, more vegetables and protein", options: {} }],
  ]), { placeholder: "body", paraSpaceAfter: 14 });
  s.addShape(pres.ShapeType.ellipse, { x: 9.6, y: 2.25, w: 3.0, h: 3.0, fill: { color: C.accent2 }, line: { color: C.accent2 }, objectName: "Verdict circle" });
  s.addImage({ data: ic.down, x: 10.35, y: 3.1, w: 1.5, h: 1.5, objectName: "Thumbs down icon" });
  s.addNotes("My verdict is thumbs down. First, it left me hungry: I was full but never satisfied. Second, it's hard to stick with, because my cultural staples are carbs, and adherence is the biggest predictor of success. Third, it pushed me toward more saturated fat from meat and palm-oil soups, which works against my cholesterol goals and the Dietary Guidelines' limit of under 10 percent of calories. Fourth, the strict versions cut fiber-rich foods like beans, oats and fruit, which our class material encourages. And at 12 months, low carb does no better than low fat, because weight loss comes down to calories. What I'll keep: less added sugar, and more vegetables and protein.");

  // 12. References
  pres.addSection({ title: "References" });
  s = pres.addSlide({ masterName: "Content", sectionTitle: "References" });
  s.addText("References", { placeholder: "title" });
  circleIcon(s, ic.book, 0.6, 1.55, 0.65, C.accent1, "References");
  s.addText(REFS.map((r, i) => ({ text: r, options: { bullet: { type: "number" }, breakLine: i < REFS.length - 1 } })),
    { x: 1.5, y: 1.5, w: 11.2, h: 5.3, fontSize: 11, color: C.text1, valign: "top", margin: 0, paraSpaceAfter: 5, isTextBox: true, objectName: "Reference list" });

  // 13. Thank you
  s = pres.addSlide({ masterName: "Title Dark", sectionTitle: "References" });
  s.addText("Thank you", { placeholder: "title" });
  s.addText("Questions?", { placeholder: "body" });
  s.addShape(pres.ShapeType.ellipse, { x: 9.6, y: 1.9, w: 3.0, h: 3.0, fill: { color: C.accent3 }, line: { color: C.accent3 }, objectName: "Closing circle" });
  s.addImage({ data: await icon(fa.FaLeaf, HEX.dk2), x: 10.35, y: 2.65, w: 1.5, h: 1.5, objectName: "Closing icon" });
  s.addNotes("Thank you. I'm happy to take questions.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
