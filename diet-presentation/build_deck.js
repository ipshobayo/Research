const pptxgen = require("pptxgenjs");
const React = require("react");
const RDS = require("react-dom/server");
const sharp = require("sharp");
const fa = require("react-icons/fa");
const gi = require("react-icons/gi");
const path = require("path");
const { applyTheme } = require("/root/.claude/skills/synced/2e12ce6f-91f7-4a9d-b0a8-3f2aed8499c7_3b13abfd-4169-4c7b-bd99-bb694e978893/pptx/scripts/apply_theme.js");

const OUT = process.argv[2];
const P = (f) => path.join("/home/user/Research/diet-presentation/photos/clean", f);
const THEME = {
  name: "Can a Yoruba girl quit carbs",
  headFontFace: "Cambria",
  bodyFontFace: "Calibri",
  colors: {
    dk1: "1C2420", lt1: "FFFFFF", dk2: "0E3B2B", lt2: "EEF3EC",
    accent1: "008751", accent2: "3C6E47", accent3: "E9B44C", accent4: "B23A3A",
    accent5: "5E6B63", accent6: "A8C3A0", hlink: "008751", folHlink: "5E6B63",
  },
};
const HEX = THEME.colors;
const WARN = "C0532A"; // terracotta for "limit", "over" and negatives
const REFS = [
  "Bowden, J. (2013). Living Low Carb: Controlled-Carbohydrate Eating for Long-Term Weight Loss (rev. ed.). Sterling.",
  "Gardner, C. D., et al. (2018). Effect of low-fat vs low-carbohydrate diet on 12-month weight loss in overweight adults (DIETFITS). JAMA, 319(7), 667\u2013679. https://doi.org/10.1001/jama.2018.0245",
  "Hall, K. D., et al. (2015). Calorie for calorie, dietary fat restriction results in more body fat loss than carbohydrate restriction in people with obesity. Cell Metabolism, 22(3), 427\u2013436. https://doi.org/10.1016/j.cmet.2015.07.021",
  "Evert, A. B., et al. (2019). Nutrition therapy for adults with diabetes or prediabetes: A consensus report. Diabetes Care, 42(5), 731\u2013754. https://doi.org/10.2337/dci19-0014",
  "Institute of Medicine. (2005). Dietary Reference Intakes for Energy, Carbohydrate, Fiber, Fat, Fatty Acids, Cholesterol, Protein, and Amino Acids. National Academies Press. https://doi.org/10.17226/10490",
  "U.S. Department of Agriculture & U.S. Department of Health and Human Services. (2026). Dietary Guidelines for Americans, 2025\u20132030. https://www.dietaryguidelines.gov",
  "Hall, K. D., & Guo, J. (2017). Obesity energetics: Body weight regulation and the effects of diet composition. Gastroenterology, 152(7), 1718\u20131727. https://doi.org/10.1053/j.gastro.2017.01.052",
  "Leidy, H. J., et al. (2015). The role of protein in weight loss and maintenance. American Journal of Clinical Nutrition, 101(6), 1320S\u20131329S. https://doi.org/10.3945/ajcn.114.084038",
  "Johnston, B. C., et al. (2014). Comparison of weight loss among named diet programs in overweight and obese adults: A meta-analysis. JAMA, 312(9), 923\u2013933. https://doi.org/10.1001/jama.2014.10397",
  "Banting, W. (1863). Letter on corpulence, addressed to the public. Harrison.",
  "Atkins, R. C. (1972). Dr. Atkins' diet revolution: The high calorie way to stay thin forever. David McKay.",
  "Bowden, J. (2004). Living the low carb life: From Atkins to the Zone, choosing the diet that's right for you. Sterling.",
  "King James Bible. (2017). King James Bible Online. https://www.kingjamesbibleonline.org (Original work published 1769)",
];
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
  pres.layout = "LAYOUT_WIDE"; // 13.333 x 7.5
  pres.theme = { headFontFace: THEME.headFontFace, bodyFontFace: THEME.bodyFontFace };
  pres.title = "Can a Yoruba girl quit carbs? Living Low Carb";
  const C = pres.SchemeColor;
  const slideNum = { x: 12.3, y: 6.95, w: 0.6, h: 0.35, fontSize: 11, color: C.accent5, align: "right" };

  pres.defineSlideMaster({
    title: "Story", background: { color: C.background1 }, slideNumber: slideNum,
    objects: [{ placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.4, w: 12.1, h: 0.9, fontSize: 32, bold: true, color: C.text1, align: "left", valign: "middle", margin: 0 }, text: "" } }],
  });
  pres.defineSlideMaster({
    title: "Photo Cover", background: { color: C.text2 },
    objects: [
      { placeholder: { options: { name: "title", type: "title", x: 0.6, y: 1.6, w: 4.9, h: 2.6, fontSize: 44, bold: true, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } },
      { placeholder: { options: { name: "body", type: "body", x: 0.6, y: 4.45, w: 4.9, h: 2.4, fontSize: 18, color: C.background2, align: "left", valign: "top", margin: 0 }, text: "" } },
    ],
  });
  pres.defineSlideMaster({
    title: "Verdict", background: { color: C.text2 },
    objects: [{ placeholder: { options: { name: "title", type: "title", x: 0.6, y: 0.6, w: 8.6, h: 1.2, fontSize: 40, bold: true, color: C.background1, align: "left", valign: "bottom", margin: 0 }, text: "" } }],
  });

  const tb = (s, text, o) => s.addText(text, { margin: 0, isTextBox: true, valign: "top", color: C.text1, ...o });
  // Small rubric label above a story title, so each graded section is easy to spot.
  // Speaker notes: short talking points to glance at, then the full script.
  const TP = {"origin": ["Low carb isn't new", "1863: Banting cuts bread, sugar, potatoes", "1972: Atkins makes it famous", "2004: Jonny Bowden, PhD, CNS, \"Nutrition Myth Buster\", compares 14 diets", "Big idea: no single low-carb diet fits everyone"], "1": ["Ask: who's had rice this week? [pause]", "At home, carbs aren't a side dish; they're the meal", "I picked the diet that takes them away: Living Low Carb", "Roadmap: the diet, my 3 days, the research, my verdict"], "2": ["No single menu: find your own carb level", "From 20 g (strict) to 100 g (moderate) a day", "Eat protein, vegetables, healthy fats; limit rice, yam, bread, sugar", "\"Most of my kitchen\"", "My rule: under 100 g; I skipped breakfast (not part of the diet)"], "3": ["Lunch: chicken Caesar salad, almost no carbs", "Dinner: moin moin, eggs and wheat bread", "About 60 g: my easiest day"], "4": ["Grain bowl: brown rice is still rice, so a small scoop", "Dinner: stew with rice, a small scoop again", "About 90 g: under the limit, still wanting more"], "5": ["Lunch: grilled chicken salad and a fruit cup", "Dinner: orange chicken; the batter and sauce are carbs too", "Small portion, about 90 g, still hungry"], "6": ["3 of 3 days under 100 g", "Days 2 and 3 were close to the line", "Only by keeping rice and takeout small: that's where the hunger came from", "These are estimates from typical portions"], "7": ["\"The numbers look good, but here's the honest part\"", "Full, but not satisfied: protein fills you up, I still wanted rice", "Yoruba meals are built on carbs: every meal was a fight"], "8": ["\"Is any of this true?\" Five promises", "Burn more fat: partly (Hall: no extra fat loss with calories equal)", "No calorie counting: partly. Fast results: mostly water", "Blood sugar: mostly true. Find your level and succeed: overstated (DIETFITS)"], "9": ["Good: less added sugar, more vegetables and protein, fuller, better blood sugar", "Not for me: below the 130 g RDA and the 45-65% AMDR", "Hard to get enough fiber; easy to go over saturated fat", "Doesn't fit cultures where carbs are the meal"], "10": ["Show of hands: who thinks carbs make you fat? [pause]", "Myths: carbs make you fat; week-one loss is fat; unlimited fat", "Truths: can help blood sugar; protein fills you up; strict is below the RDA"], "11": ["\"Can a Yoruba girl quit carbs? Not on this diet.\" Thumbs down [pause]", "1. Full, never satisfied   2. Couldn't keep it up", "3. Doesn't fit my culture   4. No better than low fat at 12 months", "Keeping: less added sugar, more vegetables and protein"], "13": ["Read 3 John 1:2", "Good health = balance that fits my life and my culture", "Thank you. Questions?"]};
  const notes = (s, n, text) => s.addNotes(`TALKING POINTS\n${TP[n].map((b) => "• " + b).join("\n")}\n\nSCRIPT\n${text}`);
  // Story map along the top: where we are in the talk (the diet, my days, the research, my verdict).
  const PARTS = ["The diet", "My three days", "What the research says", "My verdict"];
  const kick = (s, part, dark) => tb(s, PARTS.flatMap((p, k) => [
      ...(k ? [{ text: "   ›   ", options: { color: dark ? "4F7A66" : "C5CFC9" } }] : []),
      { text: p, options: k === part ? { bold: true, color: dark ? HEX.accent3 : HEX.accent1 } : { color: dark ? "86A595" : "98A49D" } },
    ]), { x: 0.6, y: dark ? 0.3 : 0.15, w: 11, h: 0.3, fontSize: 12, objectName: "Story map" });
  const credit = (s) => tb(s, "Photos: author's own meals, [dates].", { x: 0.6, y: 6.95, w: 8, h: 0.3, fontSize: 10, italic: true, color: C.accent5, objectName: "Photo credit" });

  // 1. Cover
  pres.addSection({ title: "Intro" });
  let s = pres.addSlide({ masterName: "Photo Cover", sectionTitle: "Intro" });
  // Cover mosaic: my six meals, one column per day.
  const mos = [["day1_chicken_caesar.jpg", "day1_moin_moin.jpg"], ["day2_grain_bowl.jpg", "day2_chicken_stew.jpg"], ["day3_chicken_salad.jpg", "day3_orange_chicken.jpg"]];
  const MX = 5.6, GAP = 0.06, CW = (13.333 - MX - 2 * GAP) / 3, RH = (7.5 - GAP) / 2;
  mos.forEach((col, c) => col.forEach((f, r) => {
    s.addImage({ path: P(f), x: MX + c * (CW + GAP), y: r * (RH + GAP), w: CW, h: RH, sizing: { type: "cover", w: CW, h: RH }, altText: `Day ${c + 1} meal`, objectName: `Cover day ${c + 1} photo ${r + 1}` });
  }));
  mos.forEach((_, c) => s.addText(`Day ${c + 1}`, { shape: pres.ShapeType.rect, x: MX + c * (CW + GAP) + 0.2, y: 0.2, w: 0.95, h: 0.42, fill: { color: HEX.dk2, transparency: 15 }, line: { color: HEX.dk2, transparency: 15 }, fontSize: 14, bold: true, color: HEX.accent3, align: "center", valign: "middle", margin: 0, objectName: `Cover day ${c + 1} label` }));
  s.addText("Can a Yoruba girl quit carbs?", { placeholder: "title" });
  s.addText([
    { text: "3 days. 6 plates. 1 verdict.", options: { bold: true, fontSize: 22, color: C.accent3, breakLine: true } },
    { text: "My three days on the Living Low Carb diet", options: { breakLine: true } },
    { text: " ", options: { breakLine: true, fontSize: 10 } },
    { text: "[Your name] · [Student ID] · HLTH 640", options: { fontSize: 14, color: C.accent3 } },
  ], { placeholder: "body" });
  notes(s, 1, "Raise your hand if you've had rice this week. [Pause.] In my house, carbs aren't a side dish; they are the meal. I'm a Yoruba girl, and for this project I picked the diet that takes them away: Living Low Carb. I'm [name]. I'll tell you about the diet, my three days, what the research says, and my verdict.");

  // 2. Where it comes from
  pres.addSection({ title: "The diet" });
  s = pres.addSlide({ masterName: "Story", sectionTitle: "The diet" });
  s.addText("Where it comes from: a nutritionist who compared 14 diets", { placeholder: "title" });
  kick(s, 0);
  s.addShape(pres.ShapeType.rect, { x: 0.6, y: 1.5, w: 4.7, h: 5.2, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: "Author panel" });
  tb(s, "The author", { x: 0.95, y: 1.8, w: 4.0, h: 0.35, fontSize: 14, bold: true, color: C.accent1, objectName: "Author label" });
  tb(s, "Jonny Bowden, PhD, CNS", { x: 0.95, y: 2.2, w: 4.1, h: 0.6, fontSize: 26, bold: true, fontFace: "Cambria", objectName: "Author name" });
  tb(s, [
    { text: "Board-certified nutritionist", options: { breakLine: true } },
    { text: "Known as “The Nutrition Myth Buster”", options: { breakLine: true } },
    { text: "Also wrote ", options: {} }, { text: "The 150 Healthiest Foods on Earth", options: { italic: true } },
  ], { x: 0.95, y: 2.95, w: 4.1, h: 1.5, fontSize: 16, paraSpaceAfter: 6, color: C.text1, objectName: "Author facts" });
  tb(s, "His big idea: no single low-carb diet fits everyone. Find your own carb level.", { x: 0.95, y: 4.75, w: 4.0, h: 1.6, fontSize: 20, italic: true, fontFace: "Cambria", color: C.accent1, objectName: "Big idea" });
  const tl = [
    ["1863", [{ text: "William Banting’s ", options: {} }, { text: "Letter on Corpulence", options: { italic: true } }, { text: ": the first popular low-carb diet (no bread, sugar or potatoes)", options: {} }, { text: "10", options: { superscript: true } }], false],
    ["1972", [{ text: "Dr. Robert Atkins’ ", options: {} }, { text: "Diet Revolution", options: { italic: true } }, { text: " makes low carb famous", options: {} }, { text: "11", options: { superscript: true } }], false],
    ["2004", [{ text: "Bowden’s ", options: {} }, { text: "Living the Low-Carb Life", options: { italic: true } }, { text: " compares 14 low-carb diets, from Atkins to the Zone", options: {} }, { text: "12", options: { superscript: true } }], true],
    ["2013", [{ text: "Revised as ", options: {} }, { text: "Living Low Carb", options: { italic: true } }, { text: ", the book I followed", options: {} }, { text: "1", options: { superscript: true } }], true],
  ];
  s.addShape(pres.ShapeType.line, { x: 6.05, y: 1.85, w: 0, h: 4.45, line: { color: "C5CFC9", width: 2 }, objectName: "Timeline line" });
  tl.forEach(([yr, txt, now], k) => {
    const y = 1.6 + k * 1.3;
    s.addShape(pres.ShapeType.ellipse, { x: 5.9, y: y + 0.18, w: 0.3, h: 0.3, fill: { color: now ? HEX.accent1 : "C5CFC9" }, line: { color: "FFFFFF", width: 2 }, objectName: `Timeline ${yr} dot` });
    tb(s, yr, { x: 6.5, y, w: 1.4, h: 0.6, fontSize: 28, bold: true, fontFace: "Cambria", color: now ? C.accent1 : "98A49D", objectName: `Timeline ${yr} year` });
    tb(s, txt, { x: 7.95, y: y + 0.06, w: 4.8, h: 1.1, fontSize: 16, color: C.text1, objectName: `Timeline ${yr} text` });
  });
  notes(s, "origin", "First, where this diet comes from. Low carb isn't new. In 1863, William Banting lost weight by cutting bread, sugar and potatoes. In 1972, Dr. Robert Atkins made low carb famous. In 2004, Jonny Bowden, a board-certified nutritionist known as the Nutrition Myth Buster, compared 14 of these diets in one book. His big idea: no single low-carb diet fits everyone.");

  // 3. The plan
  s = pres.addSlide({ masterName: "Story", sectionTitle: "The diet" });
  s.addText("The plan: find your carb limit and stay under it", { placeholder: "title" });
  kick(s, 0);
  tb(s, t("There's no single menu. You find your own carb level, anywhere from 20 to 100 grams a day, and stay under it.", "1"),
    { x: 0.6, y: 1.6, w: 6.7, h: 1.2, fontSize: 19, objectName: "Plan intro" });
  tb(s, [
    { text: "Eat", options: { bold: true, color: C.accent2, breakLine: true } },
    { text: "chicken, fish, eggs, vegetables, nuts, olive oil, avocado", options: { breakLine: true } },
    { text: " ", options: { fontSize: 8, breakLine: true } },
    { text: "Limit", options: { bold: true, color: WARN, breakLine: true } },
    { text: "rice, yam, bread, sugar, soda", options: { breakLine: true } },
  ], { x: 0.6, y: 3.0, w: 6.7, h: 2.1, fontSize: 20, objectName: "Eat and limit" });
  tb(s, "In other words: most of my kitchen.", { x: 0.6, y: 5.2, w: 6.7, h: 0.5, fontSize: 22, italic: true, fontFace: "Cambria", color: C.accent1, objectName: "Aside" });
  tb(s, [{ text: "My rule: ", options: { bold: true } }, { text: "under 100 g a day. I also skipped breakfast (not part of the diet)." }],
    { x: 0.6, y: 6.05, w: 6.7, h: 0.6, fontSize: 16, color: C.accent5, objectName: "My rule" });
  s.addShape(pres.ShapeType.rect, { x: 7.9, y: 1.6, w: 4.85, h: 5.1, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: "Number panel" });
  tb(s, "20–100 g", { x: 8.3, y: 1.95, w: 4.2, h: 1.1, fontSize: 54, bold: true, fontFace: "Cambria", color: C.accent1, objectName: "Big number" });
  tb(s, "carbs a day on Living Low Carb", { x: 8.3, y: 3.05, w: 4.2, h: 0.4, fontSize: 16, color: C.text1, objectName: "Big number label" });
  tb(s, t("For comparison, the RDA is 130 g: the amount set to cover the brain's daily need for glucose.", "5"), { x: 8.3, y: 3.85, w: 4.1, h: 1.0, fontSize: 15, color: C.accent5, objectName: "RDA note" });
  tb(s, "A cup of cooked rice has about 45 g. A typical plate of rice or pounded yam can use up most of a day's allowance.", { x: 8.3, y: 4.95, w: 4.1, h: 1.3, fontSize: 15, color: C.accent5, objectName: "Rice note" });
  notes(s, 2, "So how does it work? There's no single menu. You find your own carb level, from about 20 grams a day on the strict end to about 100 on the moderate end. You limit rice, yam, bread and sugar. In other words, most of my kitchen. My rule was under 100 grams a day. I also skipped breakfast, which isn't part of the diet.");

  // 3-5. Days
  pres.addSection({ title: "My three days" });
  const days = [
    { title: "Day 1: moin moin, eggs and bread", carbs: 60,
      photos: [["day1_chicken_caesar.jpg", "Lunch: chicken Caesar salad"], ["day1_moin_moin.jpg", "Dinner: moin moin, eggs and wheat bread"]],
      story: "Lunch was chicken, lettuce and parmesan, almost no carbs. Dinner was moin moin, a steamed bean pudding full of protein and fiber, with eggs and wheat bread. My easiest day.",
      notes: "Day one. Lunch was a chicken Caesar salad: protein and greens, almost no carbs. Dinner was moin moin, a steamed bean pudding, with eggs and wheat bread. About 60 grams, by my estimate. My easiest day." },
    { title: "Day 2: half scoops of rice, twice", carbs: 90,
      photos: [["day2_grain_bowl.jpg", "Lunch: grain bowl with chickpeas, chicken and brown rice"], ["day2_chicken_stew.jpg", "Dinner: chicken stew with rice and broccoli"]],
      story: "Brown rice is still rice, so I kept the scoop small in my grain bowl. Then stew with rice for dinner, a small scoop again. Under the limit, and still wanting more.",
      notes: "Day two. Lunch was a grain bowl with chickpeas and chicken. Brown rice is still rice, so I kept the scoop small. Dinner was chicken stew with rice and broccoli, another small scoop. About 90 grams: under the limit, but still wanting more." },
    { title: "Day 3: just a few bites of takeout", carbs: 90,
      photos: [["day3_chicken_salad.jpg", "Lunch: grilled chicken salad with a fruit cup"], ["day3_orange_chicken.jpg", "Dinner: orange chicken with fried rice"]],
      story: "Lunch was a grilled chicken salad with a fruit cup. Dinner was orange chicken with fried rice. The batter and sweet sauce are carbs too, so I only ate a small portion.",
      notes: "Day three. Lunch was a grilled chicken salad with a fruit cup. Dinner was orange chicken with fried rice. The batter and sweet sauce are carbs too, so I only ate a small portion. About 90 grams. Under again, but still hungry." },
  ];
  for (const [i, d] of days.entries()) {
    s = pres.addSlide({ masterName: "Story", sectionTitle: "My three days" });
    s.addText(d.title, { placeholder: "title" });
    kick(s, 1);
    for (const [j, [f, cap]] of d.photos.entries()) {
      const x = 0.6 + j * 4.1;
      if (f) {
        s.addImage({ path: P(f), x, y: 1.55, w: 3.9, h: 3.9, altText: cap, objectName: `Day ${i + 1} photo ${j + 1}` });
      } else { // no photo of this meal: a tinted tile with icons
        s.addShape(pres.ShapeType.rect, { x, y: 1.55, w: 3.9, h: 3.9, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: `Day ${i + 1} tile ${j + 1}` });
        s.addImage({ data: await icon(fa.FaBreadSlice, HEX.accent3), x: x + 0.55, y: 2.75, w: 1.3, h: 1.3, altText: "Bread", objectName: `Day ${i + 1} bread icon` });
        s.addImage({ data: await icon(fa.FaEgg, HEX.accent5), x: x + 2.05, y: 2.75, w: 1.3, h: 1.3, altText: "Egg", objectName: `Day ${i + 1} egg icon` });
      }
      tb(s, cap, { x, y: 5.55, w: 3.9, h: 0.6, fontSize: 14, color: C.accent5, objectName: `Day ${i + 1} caption ${j + 1}` });
    }
    const over = d.carbs > 100;
    const col = over ? WARN : C.accent2;
    tb(s, `~${d.carbs} g`, { x: 9.1, y: 1.45, w: 3.7, h: 1.0, fontSize: 54, bold: true, fontFace: "Cambria", color: col, objectName: `Day ${i + 1} carbs` });
    tb(s, "carbs that day (my estimate)", { x: 9.1, y: 2.45, w: 3.7, h: 0.35, fontSize: 14, color: C.accent5, objectName: `Day ${i + 1} carbs label` });
    // carb meter: 0-200 g, limit at 100 g
    const mx = 9.1, mw = 3.6, my = 3.0;
    s.addShape(pres.ShapeType.rect, { x: mx, y: my, w: mw, h: 0.16, fill: { color: C.background2 }, line: { color: C.background2 }, objectName: `Day ${i + 1} meter track` });
    s.addShape(pres.ShapeType.rect, { x: mx, y: my, w: mw * d.carbs / 200, h: 0.16, fill: { color: col }, line: { color: col }, objectName: `Day ${i + 1} meter fill` });
    s.addShape(pres.ShapeType.line, { x: mx + mw / 2, y: my - 0.1, w: 0, h: 0.36, line: { color: C.text1, width: 1.5 }, objectName: `Day ${i + 1} meter limit` });
    tb(s, over ? "over the 100 g limit" : "under the 100 g limit", { x: mx, y: my + 0.25, w: mw, h: 0.3, fontSize: 12, bold: true, color: col, objectName: `Day ${i + 1} meter label` });
    tb(s, d.story, { x: 9.1, y: 3.85, w: 3.7, h: 2.4, fontSize: 17, color: C.text1, objectName: `Day ${i + 1} story` });
    credit(s);
    notes(s, 3 + i, d.notes);
  }

  // 6. Scoreboard
  s = pres.addSlide({ masterName: "Story", sectionTitle: "My three days" });
  s.addText("Did I stay under?", { placeholder: "title" });
  kick(s, 1);
  // Plain bar chart (a combined bar + line chart made PowerPoint ask to repair the file).
  // The 100 g limit is drawn as a dashed line over a fixed plot area.
  const CH = { x: 0.6, y: 1.5, w: 7.6, h: 5.2 }, PL = { x: 0.04, y: 0.06, w: 0.92, h: 0.82 }, VMAX = 140;
  s.addChart(pres.ChartType.bar, [{ name: "My carbs (g, estimate)", labels: ["Day 1", "Day 2", "Day 3"], values: [60, 90, 90] }], {
    ...CH, layout: PL,
    chartColors: [HEX.accent2, HEX.accent2, HEX.accent2], barGapWidthPct: 70,
    showValue: true, dataLabelPosition: "inEnd", dataLabelFontSize: 18, dataLabelFontBold: true, dataLabelColor: "FFFFFF", dataLabelFontFace: "+mn-lt",
    dataLabelFormatCode: '0" g"',
    catAxisLabelColor: HEX.dk1, catAxisLabelFontSize: 14, catAxisLabelFontFace: "+mn-lt",
    valAxisHidden: true, valAxisMaxVal: VMAX, valAxisMinVal: 0, valGridLine: { style: "none" }, catGridLine: { style: "none" },
    showLegend: false,
    objectName: "Carbs by day chart",
  });
  const limY = CH.y + CH.h * (PL.y + PL.h * (1 - 100 / VMAX));
  s.addShape(pres.ShapeType.line, { x: CH.x + CH.w * PL.x, y: limY, w: CH.w * PL.w, h: 0, line: { color: HEX.dk1, width: 2, dashType: "dash" }, objectName: "Limit line" });
  tb(s, "100 g limit", { x: CH.x + CH.w * (PL.x + PL.w) - 1.6, y: limY - 0.4, w: 1.6, h: 0.35, align: "right", fontSize: 13, bold: true, color: C.text1, objectName: "Limit label" });
  tb(s, "3 of 3", { x: 8.8, y: 1.7, w: 4.0, h: 1.2, fontSize: 66, bold: true, fontFace: "Cambria", color: C.accent2, objectName: "Score" });
  tb(s, "days under the limit", { x: 8.8, y: 2.95, w: 4.0, h: 0.4, fontSize: 18, color: C.text1, objectName: "Score label" });
  tb(s, "I stayed under every day, but only by keeping rice and takeout to small portions. That's where the hunger came from.", { x: 8.8, y: 3.8, w: 3.95, h: 2.0, fontSize: 17, color: C.accent5, objectName: "Score note" });
  tb(s, "Carb amounts are my estimates from typical portions.", { x: 8.8, y: 6.3, w: 3.95, h: 0.4, fontSize: 11, italic: true, color: C.accent5, objectName: "Estimate note" });
  notes(s, 6, "So, did I stay under? Yes, three days out of three. But look how close Days 2 and 3 are to the line. I only stayed under by keeping rice and takeout small, and that's where the hunger came from. These are estimates from typical portions.");

  // 7. How it felt
  s = pres.addSlide({ masterName: "Verdict", sectionTitle: "My three days" });
  s.addText("How it felt", { placeholder: "title" });
  kick(s, 1, true);
  tb(s, "“I was full, but I wasn't satisfied.”", { x: 0.6, y: 2.05, w: 12.1, h: 1.3, fontSize: 46, italic: true, fontFace: "Cambria", color: C.accent3, objectName: "Pull quote" });
  const felt = [
    [fa.FaUtensils, "Hungry anyway", t("Protein filled me up, as research predicts, but I still wanted my usual carbs.", "8")],
    [fa.FaGlobeAfrica, "Fighting my culture", [{ text: "Most Yoruba meals are built on carbs: rice, yam, pounded yam. Every meal felt like a fight.", options: {} }]],
  ];
  for (const [k, [, h, body]] of felt.entries()) {
    const x = 0.6 + k * 6.25, y = 4.2;
    s.addShape(pres.ShapeType.line, { x, y, w: 5.6, h: 0, line: { color: HEX.accent3, width: 2 }, objectName: `Felt ${k + 1} rule` });
    tb(s, h, { x, y: y + 0.25, w: 5.6, h: 0.55, fontSize: 24, bold: true, color: C.background1, objectName: `Felt ${k + 1} heading` });
    tb(s, body, { x, y: y + 0.9, w: 5.6, h: 1.3, fontSize: 19, color: "E3EDE6", objectName: `Felt ${k + 1} text` });
  }
  notes(s, 7, "The numbers look good. But here's the honest part. I was full, but I wasn't satisfied. That matches research showing high-protein diets reduce appetite: my stomach was full, but I still wanted my rice. Second, most Yoruba meals are built on carbs, so every meal felt like a fight with my culture.");

  // 8. Claims
  pres.addSection({ title: "The evidence" });
  s = pres.addSlide({ masterName: "Story", sectionTitle: "The evidence" });
  s.addText("So I checked the diet's promises", { placeholder: "title" });
  kick(s, 2);
  const claims = [
    ["Cut carbs, burn more fat", t("Insulin drops, but with calories equal, low carb didn't burn more body fat", "3"), "Partly", WARN, HEX.dk1],
    ["No calorie counting needed", t("Protein fills you up, so you eat less, but calories still count", "7,8"), "Partly", WARN, HEX.dk1],
    ["Fast results in week one", t("Mostly water lost with stored glycogen, not fat", "7"), "Misleading", HEX.accent4, "FFFFFF"],
    ["Better blood sugar and triglycerides", t("Supported, especially for type 2 diabetes; LDL can rise for some", "4"), "Mostly true", HEX.accent2, "FFFFFF"],
    ["Find your carb level and you'll succeed", t("Low carb and low fat gave about the same weight loss at 12 months", "2"), "Overstated", WARN, "FFFFFF"],
  ];
  tb(s, "What it promises", { x: 0.8, y: 1.45, w: 4.4, h: 0.3, fontSize: 13, bold: true, color: C.accent5, objectName: "Promise header" });
  tb(s, "What the research says", { x: 5.35, y: 1.45, w: 5.0, h: 0.3, fontSize: 13, bold: true, color: C.accent5, objectName: "Research header" });
  tb(s, "Verdict", { x: 10.55, y: 1.45, w: 2.1, h: 0.3, fontSize: 13, bold: true, color: C.accent5, objectName: "Verdict header" });
  claims.forEach(([promise, fact, verdict, fill, ink], k) => {
    const y = 1.85 + k * 1.0;
    s.addShape(pres.ShapeType.rect, { x: 0.6, y, w: 12.15, h: 0.88, fill: { color: k % 2 ? "FFFFFF" : "EEF3EC" }, line: { color: k % 2 ? "FFFFFF" : "EEF3EC" }, objectName: `Claim ${k + 1} band` });
    tb(s, promise, { x: 0.8, y, w: 4.4, h: 0.88, fontSize: 19, bold: true, valign: "middle", objectName: `Claim ${k + 1} promise` });
    tb(s, fact, { x: 5.35, y, w: 5.0, h: 0.88, fontSize: 15, valign: "middle", color: C.text1, objectName: `Claim ${k + 1} research` });
    tb(s, verdict, { x: 10.55, y, w: 2.1, h: 0.88, fontSize: 20, bold: true, italic: true, fontFace: "Cambria", color: fill, valign: "middle", objectName: `Claim ${k + 1} verdict` });
  });
  notes(s, 8, "So after three days, I wanted to know: is any of this true? The diet makes five big promises. One: cut carbs and you'll burn more fat. Insulin does drop, but in a controlled study by Kevin Hall, with calories equal, low carb did not burn more body fat. Partly true. Two: no calorie counting. Protein fills you up, so you eat less, but calories still count. Three: fast results in week one. Misleading: that's mostly water stored with glycogen. Four: better blood sugar and triglycerides. Mostly true, especially for type 2 diabetes. Five: find your carb level and you'll succeed. Overstated: the DIETFITS study found low carb and low fat gave about the same weight loss after a year.");

  // 9. Good and bad
  s = pres.addSlide({ masterName: "Story", sectionTitle: "The evidence" });
  s.addText("Some of it worked. The rest didn't fit me.", { placeholder: "title" });
  kick(s, 2);
  const checkCol = async (x, head, col, mark, items, name) => {
    tb(s, head, { x, y: 1.5, w: 5.9, h: 0.55, fontSize: 24, bold: true, fontFace: "Cambria", color: col, objectName: name + " heading" });
    s.addShape(pres.ShapeType.line, { x, y: 2.12, w: 5.9, h: 0, line: { color: col, width: 2 }, objectName: name + " rule" });
    items.forEach((it, k) => {
      const y = 2.4 + k * 1.1;
      tb(s, mark, { x, y: y - 0.12, w: 0.5, h: 0.6, fontSize: 30, bold: true, fontFace: "Cambria", color: col, objectName: `${name} ${k + 1} mark` });
      tb(s, it, { x: x + 0.55, y, w: 5.3, h: 0.95, fontSize: 18, objectName: `${name} ${k + 1} text` });
    });
  };
  await checkCol(0.6, "What worked", HEX.accent2, "+", [
    t("Less added sugar and processed food", "6"),
    t("More vegetables and protein on the plate", "1"),
    t("Protein keeps you full", "8"),
    t("Can help blood sugar and triglycerides", "4"),
  ], "Works");
  await checkCol(6.85, "What didn't (for me)", WARN, "–", [
    t("Strict levels fall below the 130 g RDA and the 45–65% AMDR for carbs", "5"),
    t("Hard to reach fiber goals (25 g women, 38 g men)", "5"),
    t("Easy to go over the saturated fat limit (under 10% of calories)", "6"),
    [{ text: "Doesn't fit cultures where carbs are the meal", options: {} }],
  ], "Doesnt");
  notes(s, 9, "So what's good about it? Less added sugar and processed food, as the Dietary Guidelines advise; more vegetables and protein; you stay full; and it can help blood sugar. What doesn't, for me: strict levels fall below the 130-gram RDA and the AMDR of 45 to 65 percent of calories from carbs. Fiber goals are hard to reach without grains, beans and fruit. It's easy to go over the saturated fat limit. And it doesn't fit cultures like mine, where carbs are the meal.");

  // 10. Myths
  s = pres.addSlide({ masterName: "Story", sectionTitle: "The evidence" });
  s.addText("What I learned: low-carb myths and truths", { placeholder: "title" });
  kick(s, 2);
  const mtPanel = async (x, head, col, tint, Ic, items, name) => {
    s.addShape(pres.ShapeType.rect, { x, y: 1.45, w: 5.9, h: 5.3, fill: { color: tint }, line: { color: tint }, objectName: name + " panel" });
    tb(s, head, { x: x + 0.3, y: 1.62, w: 5.3, h: 0.55, fontSize: 26, bold: true, fontFace: "Cambria", color: col, objectName: name + " heading" });
    items.forEach(([claim, fact], k) => {
      const y = 2.45 + k * 1.42;
      tb(s, claim, { x: x + 0.3, y, w: 5.3, h: 0.5, fontSize: 19, bold: true, objectName: `${name} ${k + 1} claim` });
      tb(s, fact, { x: x + 0.3, y: y + 0.5, w: 5.3, h: 0.8, fontSize: 15, color: C.text1, objectName: `${name} ${k + 1} fact` });
    });
  };
  await mtPanel(0.6, "Myths", HEX.accent4, "F6E4E2", null, [
    ["“Carbs make you fat”", t("Weight gain comes from eating more calories than you burn", "7")],
    ["“The fast loss in week one is fat”", t("It's mostly water stored with glycogen; fat comes off slowly", "7")],
    ["“You can eat unlimited fat”", t("Calories still count; fat has 9 per gram, double carbs or protein", "5")],
  ], "Myths");
  await mtPanel(6.85, "Truths", HEX.accent2, "E4EEE4", null, [
    ["It can improve blood sugar", t("And triglycerides, especially in type 2 diabetes", "4")],
    ["The extra protein fills you up", t("High-protein diets reduce appetite and how much people eat", "8")],
    ["Strict low carb is below the RDA", t("20 g a day is far below the 130 g the brain needs", "5")],
  ], "Truths");
  notes(s, 10, "Quick show of hands: who thinks carbs make you fat? [Pause.] Here are the myths and truths about low carb. First, three myths. Carbs make you fat: myth; weight gain comes from too many calories. The fast weight loss in week one is fat: myth; it's mostly water. On low carb, you can eat unlimited fat: myth; calories still count, and fat has 9 per gram. Now three truths. Low carb can improve blood sugar and triglycerides, especially for type 2 diabetes. The extra protein really does help you feel full. And strict low carb, at 20 grams a day, falls far below the 130-gram RDA.");

  // 11. Verdict
  pres.addSection({ title: "Verdict" });
  s = pres.addSlide({ masterName: "Verdict", sectionTitle: "Verdict" });
  s.addText("Thumbs down. Not for me.", { placeholder: "title" });
  kick(s, 3, true);
  const reasons = [
    "It left me full, but never satisfied.",
    t("I stayed under, but I couldn't keep this up long term.", "9"),
    "It doesn't fit my culture, where carbs are the meal.",
    t("At 12 months it does no better than low fat.", "2"),
  ];
  reasons.forEach((rr, i) => {
    const y = 2.2 + i * 0.95;
    tb(s, String(i + 1), { x: 0.6, y, w: 0.6, h: 0.7, fontSize: 30, bold: true, fontFace: "Cambria", color: C.accent3, objectName: `Reason ${i + 1} number` });
    tb(s, rr, { x: 1.3, y: y + 0.08, w: 7.6, h: 0.75, fontSize: 19, color: C.background1, objectName: `Reason ${i + 1} text` });
  });
  tb(s, [{ text: "What I'm keeping: ", options: { bold: true, color: C.accent3 } }, { text: "less added sugar, and more vegetables and protein on my plate.", options: { color: C.background1 } }],
    { x: 0.6, y: 6.15, w: 8.4, h: 0.7, fontSize: 18, objectName: "Keeping" });
  s.addImage({ data: await icon(fa.FaThumbsDown, HEX.accent3), x: 9.7, y: 2.2, w: 2.8, h: 2.8, objectName: "Thumbs down" });
  notes(s, 11, "So, can a Yoruba girl quit carbs? Not on this diet. Thumbs down. One: it left me full, but never satisfied. Two: I couldn't eat this way for long, and sticking with a diet matters more than which diet it is. Three: it doesn't fit my culture, where carbs are the meal. Four: at 12 months, low carb does no better than low fat. What I'm keeping: less added sugar, and more vegetables and protein.");

  // 12. References
  pres.addSection({ title: "References" });
  s = pres.addSlide({ masterName: "Story", sectionTitle: "References" });
  s.addText("References", { placeholder: "title" });
  tb(s, REFS.map((r, i) => ({ text: r, options: { bullet: { type: "number" }, breakLine: i < REFS.length - 1 } })),
    { x: 0.6, y: 1.5, w: 12.1, h: 5.3, fontSize: 11, paraSpaceAfter: 5, objectName: "Reference list" });

  // 13. Thanks
  s = pres.addSlide({ masterName: "Photo Cover", sectionTitle: "References" });
  s.addImage({ path: P("day3_orange_chicken.jpg"), x: 5.833, y: 0, w: 7.5, h: 7.5, altText: "Orange chicken with fried rice", objectName: "Closing photo" });
  s.addText("Thank you", { placeholder: "title" });
  s.addText("Questions?", { placeholder: "body" });
  tb(s, "“Beloved, I wish above all things that thou mayest prosper and be in health, even as thy soul prospereth.”", { x: 0.6, y: 5.15, w: 4.9, h: 1.1, fontSize: 16, italic: true, fontFace: "Cambria", color: C.accent3, objectName: "Scripture" });
  tb(s, t("3 John 1:2 (KJV)", "13"), { x: 0.6, y: 6.05, w: 4.9, h: 0.35, fontSize: 12, color: C.background2, objectName: "Scripture reference" });
  notes(s, 13, "To close, 3 John 1:2 says: “Beloved, I wish above all things that thou mayest prosper and be in health, even as thy soul prospereth.” For me, good health means balance that fits my life and my culture, not cutting out the foods I grew up on. Thank you. I'm happy to take questions.");

  await pres.writeFile({ fileName: OUT });
  await applyTheme(OUT, THEME);
  console.log("wrote", OUT);
})().catch((e) => { console.error(e); process.exit(1); });
