const pptxgen = require("pptxgenjs");

// ---------- palette ----------
const INK = "12223A";       // deep ink navy  (dominant)
const INK_SOFT = "1E3454";  // raised block on dark
const COPPER = "C97A46";    // sharp accent
const COPPER_LT = "E3A369";
const WHITE = "FFFFFF";
const ICE = "D7E1EE";       // body text on dark
const BODY = "22303F";      // body text on light
const SLATE = "5E7085";     // muted text on light
const TINT = "EFF3F8";      // card tint on light

const HEAD = "Cambria";
const BODYF = "Calibri";

const W = 13.3, H = 7.5;
const M = 0.85;             // left / right margin
const CONTENT_W = W - 2 * M;

const pres = new pptxgen();
pres.layout = "LAYOUT_WIDE";
pres.author = "My Leadership Journey";
pres.title = "My Leadership Journey";

// ---------- helpers ----------
function darkSlide() {
  const s = pres.addSlide();
  s.background = { color: INK };
  return s;
}
function lightSlide() {
  const s = pres.addSlide();
  s.background = { color: WHITE };
  return s;
}

// five-dot chapter progress motif (repeated on every chapter slide)
function dots(slide, active, dark) {
  const startX = W - M - (5 * 0.16 + 4 * 0.14);
  for (let i = 0; i < 5; i++) {
    const on = i + 1 === active;
    slide.addShape(pres.ShapeType.ellipse, {
      x: startX + i * 0.3,
      y: 6.92,
      w: 0.16,
      h: 0.16,
      fill: on ? { color: COPPER } : { color: dark ? INK_SOFT : TINT },
      line: { color: on ? COPPER : dark ? INK_SOFT : "D6DEE8", width: 1 },
    });
  }
}

function eyebrow(slide, text, x, y, color) {
  slide.addText(text, {
    x, y, w: 5.0, h: 0.28,
    fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 3,
    color, margin: 0, valign: "middle",
  });
}

function numeral(slide, text, x, y) {
  slide.addText(text, {
    x, y, w: 2.6, h: 1.5,
    fontFace: HEAD, fontSize: 88, bold: true, color: COPPER,
    margin: 0, valign: "middle",
  });
}

// ============================================================
// 1. TITLE
// ============================================================
{
  const s = darkSlide();
  s.addText("FIVE CHAPTERS", {
    x: M, y: 1.55, w: 6, h: 0.3,
    fontFace: BODYF, fontSize: 12, bold: true, charSpacing: 4, color: COPPER, margin: 0,
  });
  s.addText("My Leadership Journey", {
    x: M, y: 2.05, w: 11.0, h: 1.2,
    fontFace: HEAD, fontSize: 52, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  s.addText(
    "A journey from learning how to depend on myself, to learning how to build through other people, to learning who I am when there is nothing left to prove.",
    {
      x: M, y: 3.45, w: 8.9, h: 1.1,
      fontFace: BODYF, fontSize: 17, color: ICE, lineSpacing: 26, margin: 0,
    }
  );
  // motif: five dots, all lit, as the journey line
  for (let i = 0; i < 5; i++) {
    s.addShape(pres.ShapeType.ellipse, {
      x: M + i * 0.34, y: 5.05, w: 0.18, h: 0.18,
      fill: { color: i === 0 ? COPPER : INK_SOFT },
      line: { color: i === 0 ? COPPER : INK_SOFT, width: 1 },
    });
  }
  s.addText("India  ·  Chicago  ·  California  ·  Colorado  ·  What comes next", {
    x: M, y: 5.6, w: 9.5, h: 0.35,
    fontFace: BODYF, fontSize: 13, color: "8FA3BA", charSpacing: 1, margin: 0,
  });
  s.addNotes(
    "Open here. One sentence: my journey has gone from depending on myself, to building through other people, to figuring out who I am when there's nothing I have to prove. I think about it in five chapters."
  );
}

// ============================================================
// 2. THE FIVE CHAPTERS
// ============================================================
{
  const s = lightSlide();
  s.addText("I think of my life in five chapters", {
    x: M, y: 0.72, w: 11.0, h: 0.7,
    fontFace: HEAD, fontSize: 36, bold: true, color: INK, margin: 0, valign: "middle",
  });

  const chapters = [
    ["01", "Leaving Home", "India to the United States, at seventeen, on a scholarship."],
    ["02", "When the System Said No", "At nineteen the funding stops, and the expected path disappears."],
    ["03", "Building What I Could See", "GE, then founding iFactor: betting on a future that had not arrived."],
    ["04", "Building People", "CTO at KUBRA: a technology transformation that turned out to be human."],
    ["05", "The Other Side", "A successful exit, a role eliminated, and a question I cannot outrun."],
  ];

  const cw = 2.15, gap = 0.3, top = 1.95, ch = 3.2;
  chapters.forEach((c, i) => {
    const x = M + i * (cw + gap);
    s.addShape(pres.ShapeType.roundRect, {
      x, y: top, w: cw, h: ch, rectRadius: 0.08,
      fill: { color: TINT }, line: { color: TINT, width: 1 },
    });
    s.addText(c[0], {
      x: x + 0.22, y: top + 0.25, w: 1.5, h: 0.55,
      fontFace: HEAD, fontSize: 30, bold: true, color: COPPER, margin: 0, valign: "middle",
    });
    s.addText(c[1], {
      x: x + 0.22, y: top + 0.95, w: cw - 0.44, h: 0.85,
      fontFace: HEAD, fontSize: 16, bold: true, color: INK, margin: 0, valign: "top", lineSpacing: 20,
    });
    s.addText(c[2], {
      x: x + 0.22, y: top + 1.85, w: cw - 0.44, h: 1.2,
      fontFace: BODYF, fontSize: 12, color: SLATE, margin: 0, valign: "top", lineSpacing: 16,
    });
  });

  s.addText(
    [
      { text: "Depend on myself", options: { bold: true, color: INK } },
      { text: "   →   ", options: { color: COPPER, bold: true } },
      { text: "build through other people", options: { bold: true, color: INK } },
      { text: "   →   ", options: { color: COPPER, bold: true } },
      { text: "know who I am without the role", options: { bold: true, color: INK } },
    ],
    { x: M, y: 5.6, w: CONTENT_W, h: 0.5, fontFace: BODYF, fontSize: 16, margin: 0, valign: "middle" }
  );
  s.addNotes(
    "Give the audience the map before the story. Five chapters, and one line that connects them: self-reliance, then building through others, then identity without the title."
  );
}

// ============================================================
// 3. CHAPTER ONE — LEAVING HOME (light)
// ============================================================
{
  const s = lightSlide();
  numeral(s, "01", M, 0.95);
  eyebrow(s, "CHAPTER ONE", M, 2.45, SLATE);
  s.addText("Age 17", {
    x: M, y: 2.8, w: 3.0, h: 0.4,
    fontFace: HEAD, fontSize: 20, bold: true, color: INK, margin: 0,
  });

  s.addText("Leaving Home", {
    x: 4.35, y: 1.0, w: 8.1, h: 0.75,
    fontFace: HEAD, fontSize: 38, bold: true, color: INK, margin: 0, valign: "middle",
  });
  s.addText(
    [
      { text: "Born in India. Came to the United States at seventeen on a college scholarship.", options: { bullet: true, breakLine: true } },
      { text: "At seventeen you do not understand the magnitude of a decision like that — I was leaving my family, my country, and everything familiar.", options: { bullet: true, breakLine: true } },
      { text: "For two years the belief held: a 4.0 GPA, and a simple job — keep performing.", options: { bullet: true } },
    ],
    {
      x: 4.35, y: 2.0, w: 8.1, h: 2.6,
      fontFace: BODYF, fontSize: 16, color: BODY, margin: 0, lineSpacing: 24, paraSpaceAfter: 12,
    }
  );

  s.addShape(pres.ShapeType.roundRect, {
    x: 4.35, y: 5.0, w: 8.1, h: 1.45, rectRadius: 0.08,
    fill: { color: TINT }, line: { color: TINT, width: 1 },
  });
  s.addText("THE FORMULA I ARRIVED WITH", {
    x: 4.65, y: 5.2, w: 7.5, h: 0.28,
    fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5, color: COPPER, margin: 0,
  });
  s.addText("Work hard, perform well, and things will work out.", {
    x: 4.65, y: 5.55, w: 7.5, h: 0.6,
    fontFace: HEAD, fontSize: 20, italic: true, color: INK, margin: 0, valign: "middle",
  });
  dots(s, 1, false);
  s.addNotes(
    "Set the scene briefly. Seventeen, a scholarship, and a very simple theory of the world: performance is the whole formula. It held for two years."
  );
}

// ============================================================
// 4. CHAPTER TWO — WHEN THE SYSTEM SAID NO (dark)
// ============================================================
{
  const s = darkSlide();
  eyebrow(s, "CHAPTER TWO", M, 0.75, COPPER);
  s.addText("When the System Said No", {
    x: M, y: 1.12, w: 7.3, h: 0.9,
    fontFace: HEAD, fontSize: 34, bold: true, color: WHITE, margin: 0, valign: "middle",
  });
  s.addText(
    [
      { text: "The scholarship agency stopped paying. The bills went unpaid. The housing director gave me one week to leave the dorm.", options: { bullet: true, breakLine: true } },
      { text: "I met the dean, explained I had done everything asked of me, and requested one more semester. The answer was no.", options: { bullet: true, breakLine: true } },
      { text: "The one call I did not make was to my parents in India — they could not solve it, and I would only have handed them a crisis.", options: { bullet: true } },
    ],
    {
      x: M, y: 2.2, w: 6.9, h: 3.2,
      fontFace: BODYF, fontSize: 15, color: ICE, margin: 0, lineSpacing: 22, paraSpaceAfter: 12,
    }
  );

  const stats = [
    ["19", "the age the funding stopped"],
    ["1 week", "notice to leave the dorm"],
    ["0", "banks, relatives or friends who said yes"],
  ];
  stats.forEach((st, i) => {
    const y = 1.15 + i * 1.55;
    s.addShape(pres.ShapeType.roundRect, {
      x: 8.35, y, w: 4.1, h: 1.3, rectRadius: 0.08,
      fill: { color: INK_SOFT }, line: { color: INK_SOFT, width: 1 },
    });
    s.addText(st[0], {
      x: 8.65, y: y + 0.14, w: 3.5, h: 0.62,
      fontFace: HEAD, fontSize: 32, bold: true, color: COPPER_LT, margin: 0, valign: "middle",
    });
    s.addText(st[1], {
      x: 8.65, y: y + 0.76, w: 3.5, h: 0.42,
      fontFace: BODYF, fontSize: 12, color: ICE, margin: 0, valign: "top", lineSpacing: 15,
    });
  });

  s.addText("“At the end of the day, the school is a business.”", {
    x: M, y: 5.85, w: 11.0, h: 0.6,
    fontFace: HEAD, fontSize: 22, italic: true, color: COPPER_LT, margin: 0, valign: "middle",
  });
  dots(s, 2, true);
  s.addNotes(
    "This is the hinge of the story. Slow down. I had done everything the formula asked, and the system still said no. Then: California, a family friend, consulting work in Colorado, paying the university back, finishing my degree across years and transferred credits. The lesson: sometimes the expected path simply disappears, and you find another one."
  );
}

// ============================================================
// 5. CHAPTER THREE — BUILDING WHAT I COULD SEE (light)
// ============================================================
{
  const s = lightSlide();
  numeral(s, "03", M, 0.95);
  eyebrow(s, "CHAPTER THREE", M, 2.45, SLATE);
  s.addText("GE, then iFactor", {
    x: M, y: 2.8, w: 3.2, h: 0.4,
    fontFace: HEAD, fontSize: 20, bold: true, color: INK, margin: 0,
  });

  s.addText("Building What I Could See", {
    x: 4.35, y: 1.0, w: 8.1, h: 0.75,
    fontFace: HEAD, fontSize: 38, bold: true, color: INK, margin: 0, valign: "middle",
  });
  s.addText(
    [
      { text: "When the power went out, customers knew nothing. Utilities had the data — it was trapped inside operational systems.", options: { bullet: true, breakLine: true } },
      { text: "My question was simple: why can't we just show customers where the outages are?", options: { bullet: true, breakLine: true } },
      { text: "We lost that sale. One executive said publishing outages would be airing the utility's dirty laundry. We kept building the data infrastructure anyway.", options: { bullet: true } },
    ],
    {
      x: 4.35, y: 1.95, w: 8.1, h: 2.5,
      fontFace: BODYF, fontSize: 16, color: BODY, margin: 0, lineSpacing: 24, paraSpaceAfter: 12,
    }
  );

  // era chips, stacked in the left column
  s.addText("THE WORLD AT THE TIME", {
    x: M, y: 3.55, w: 3.2, h: 0.28,
    fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5, color: COPPER, margin: 0,
  });
  ["No Google Maps", "No smartphones", "Prototype on a CD-ROM"].forEach((c, i) => {
    const y = 3.95 + i * 0.65;
    s.addShape(pres.ShapeType.roundRect, {
      x: M, y, w: 3.0, h: 0.5, rectRadius: 0.25,
      fill: { color: TINT }, line: { color: "DCE4EE", width: 1 },
    });
    s.addText(c, {
      x: M, y, w: 3.0, h: 0.5,
      fontFace: BODYF, fontSize: 12, bold: true, color: SLATE, align: "center", valign: "middle", margin: 0,
    });
  });

  s.addShape(pres.ShapeType.roundRect, {
    x: 4.35, y: 5.15, w: 8.1, h: 1.4, rectRadius: 0.08,
    fill: { color: TINT }, line: { color: TINT, width: 1 },
  });
  s.addText("WHAT IT TAUGHT ME", {
    x: 4.65, y: 5.33, w: 7.5, h: 0.28,
    fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5, color: COPPER, margin: 0,
  });
  s.addText("I am comfortable building for a future that has not arrived yet.", {
    x: 4.65, y: 5.68, w: 7.5, h: 0.75,
    fontFace: HEAD, fontSize: 19, italic: true, color: INK, margin: 0, valign: "middle", lineSpacing: 24,
  });
  dots(s, 3, false);
  s.addNotes(
    "The outage map is obvious today. In that room it sounded ridiculous — somebody asked, almost incredulously, is this for real, how come no one else is doing this. Then smartphones arrived, consumer expectations changed, and suddenly every utility wanted exactly what we had been building. The blind spot: sometimes I see the destination so clearly that I underestimate how hard it is for everyone else to see it."
  );
}

// ============================================================
// 6. CHAPTER FOUR — BUILDING PEOPLE (light)
// ============================================================
{
  const s = lightSlide();
  eyebrow(s, "CHAPTER FOUR  ·  CTO AT KUBRA", M, 0.75, COPPER);
  s.addText("From building technology to building people", {
    x: M, y: 1.12, w: 8.6, h: 0.85,
    fontFace: HEAD, fontSize: 34, bold: true, color: INK, margin: 0, valign: "middle",
  });

  // 50 -> 250 stat
  s.addShape(pres.ShapeType.roundRect, {
    x: 9.65, y: 0.98, w: 2.8, h: 1.5, rectRadius: 0.08,
    fill: { color: INK }, line: { color: INK, width: 1 },
  });
  s.addText(
    [
      { text: "50", options: { color: ICE } },
      { text: " → ", options: { color: COPPER_LT } },
      { text: "250", options: { color: WHITE } },
    ],
    { x: 9.85, y: 1.1, w: 2.4, h: 0.62, fontFace: HEAD, fontSize: 30, bold: true, margin: 0, valign: "middle" }
  );
  s.addText("the technology org we grew — and kept", {
    x: 9.85, y: 1.72, w: 2.4, h: 0.6,
    fontFace: BODYF, fontSize: 11, color: ICE, margin: 0, lineSpacing: 14, valign: "top",
  });

  const cols = [
    {
      head: "THE INSTINCT I HAD",
      title: "Treat it as a technology problem",
      body: "Aging on-premise systems, a move to cloud and SaaS. Earlier in my career I would have attacked the architecture and pushed the change through.",
    },
    {
      head: "WHAT THE WORK REQUIRED",
      title: "Treat it as a human problem",
      body: "The engineers resisting were not incapable — they were proud. Asking them to abandon what they built sounded like calling twenty years a mistake.",
    },
  ];
  cols.forEach((c, i) => {
    const x = M + i * (5.6 + 0.4);
    s.addShape(pres.ShapeType.roundRect, {
      x, y: 2.75, w: 5.6, h: 2.0, rectRadius: 0.08,
      fill: { color: i === 0 ? "F6F7F9" : TINT }, line: { color: i === 0 ? "F6F7F9" : TINT, width: 1 },
    });
    s.addText(c.head, {
      x: x + 0.3, y: 2.95, w: 5.0, h: 0.28,
      fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5, color: i === 0 ? SLATE : COPPER, margin: 0,
    });
    s.addText(c.title, {
      x: x + 0.3, y: 3.27, w: 5.0, h: 0.42,
      fontFace: HEAD, fontSize: 19, bold: true, color: INK, margin: 0, valign: "middle",
    });
    s.addText(c.body, {
      x: x + 0.3, y: 3.75, w: 5.0, h: 0.95,
      fontFace: BODYF, fontSize: 14, color: BODY, margin: 0, lineSpacing: 19,
    });
  });

  s.addText(
    [
      { text: "So instead of telling them they were wrong, I told them they had been right. ", options: { bold: true, color: INK } },
      { text: "They built the right technology for the previous era — and the world was changing again. We paired deep industry knowledge with new cloud experience and gave people the chance to learn instead of treating them as legacy to remove.", options: { color: BODY } },
    ],
    { x: M, y: 4.9, w: 11.6, h: 1.0, fontFace: BODYF, fontSize: 15, margin: 0, lineSpacing: 22 }
  );
  s.addText(
    "Leadership is not being the person with the smartest answer. It is creating enough trust, clarity and shared purpose that other people can build something with you.",
    { x: M, y: 5.95, w: 10.0, h: 0.75, fontFace: HEAD, fontSize: 17, italic: true, color: COPPER, margin: 0, lineSpacing: 22 }
  );
  dots(s, 4, false);
  s.addNotes(
    "This is the chapter I would most want them to take away. For someone whose first great lesson was self-reliance, learning that the job is to make other people able to build was the real evolution."
  );
}

// ============================================================
// 7. CHAPTER FIVE — THE OTHER SIDE OF THE FINISH LINE (dark)
// ============================================================
{
  const s = darkSlide();
  eyebrow(s, "CHAPTER FIVE  ·  2026", M, 0.75, COPPER);
  s.addText("The other side of the finish line", {
    x: M, y: 1.12, w: 10.5, h: 0.85,
    fontFace: HEAD, fontSize: 38, bold: true, color: WHITE, margin: 0, valign: "middle",
  });

  const days = [
    ["June 1", "KUBRA is sold to REPAY. The deal closes — the second major exit of my career, and something I was genuinely proud of."],
    ["The same day", "I learn my role is being eliminated. REPAY has its own technology leadership."],
  ];
  days.forEach((d, i) => {
    const x = M + i * (5.6 + 0.4);
    s.addShape(pres.ShapeType.roundRect, {
      x, y: 2.25, w: 5.6, h: 1.85, rectRadius: 0.08,
      fill: { color: INK_SOFT }, line: { color: INK_SOFT, width: 1 },
    });
    s.addText(d[0], {
      x: x + 0.3, y: 2.45, w: 5.0, h: 0.5,
      fontFace: HEAD, fontSize: 24, bold: true, color: COPPER_LT, margin: 0, valign: "middle",
    });
    s.addText(d[1], {
      x: x + 0.3, y: 3.0, w: 5.0, h: 0.95,
      fontFace: BODYF, fontSize: 14, color: ICE, margin: 0, lineSpacing: 19,
    });
  });

  s.addText(
    [
      { text: "What surprised me was not losing the job. ", options: { bold: true, color: WHITE } },
      { text: "It was discovering how much of my identity had become attached to being needed. For years I was the person people called when something had to be built, fixed, transformed or decided. Suddenly nobody needed me to do that.", options: { color: ICE } },
    ],
    { x: M, y: 4.4, w: 11.6, h: 1.1, fontFace: BODYF, fontSize: 15, margin: 0, lineSpacing: 22 }
  );
  s.addText(
    "My first instinct was the instinct I built at nineteen: move, find another path, solve the problem. This time I am trying to pause.",
    { x: M, y: 5.65, w: 11.0, h: 0.8, fontFace: HEAD, fontSize: 19, italic: true, color: COPPER_LT, margin: 0, lineSpacing: 24 }
  );
  dots(s, 5, true);
  s.addNotes(
    "Be honest here rather than tidy. The surprise was not unemployment — it was how much of who I thought I was had been borrowed from the organization needing me."
  );
}

// ============================================================
// 8. STRENGTHS AND THEIR SHADOWS (light)
// ============================================================
{
  const s = lightSlide();
  s.addText("Every strength I built cast a shadow", {
    x: M, y: 0.7, w: 11.0, h: 0.7,
    fontFace: HEAD, fontSize: 34, bold: true, color: INK, margin: 0, valign: "middle",
  });

  s.addText("THE STRENGTH", {
    x: M + 0.3, y: 1.6, w: 5.0, h: 0.28,
    fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5, color: SLATE, margin: 0,
  });
  s.addText("ITS SHADOW", {
    x: M + 6.3, y: 1.6, w: 5.0, h: 0.28,
    fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5, color: COPPER, margin: 0,
  });

  const rows = [
    [
      "Self-reliance",
      "At nineteen I learned I could find another path when the expected one disappeared.",
      "Take it on alone",
      "When things get hard, my instinct is to take responsibility and solve it myself rather than ask.",
    ],
    [
      "Seeing it early",
      "I love seeing what might be possible before it is obvious to anyone else.",
      "Assuming others see it",
      "Sometimes I see the destination so clearly that I underestimate how hard it is for everyone else.",
    ],
    [
      "Being the one they call",
      "For years I was the person called when something had to be built, fixed or decided.",
      "Identity borrowed from the role",
      "When nobody needs to call, I have to answer who I am without a title telling me.",
    ],
  ];

  rows.forEach((r, i) => {
    const y = 2.0 + i * 1.6;
    for (let c = 0; c < 2; c++) {
      const x = M + c * 6.0;
      s.addShape(pres.ShapeType.roundRect, {
        x, y, w: 5.6, h: 1.35, rectRadius: 0.08,
        fill: { color: c === 0 ? "F6F7F9" : TINT }, line: { color: c === 0 ? "F6F7F9" : TINT, width: 1 },
      });
      s.addText(r[c * 2], {
        x: x + 0.3, y: y + 0.14, w: 5.0, h: 0.4,
        fontFace: HEAD, fontSize: 18, bold: true, color: c === 0 ? INK : COPPER, margin: 0, valign: "middle",
      });
      s.addText(r[c * 2 + 1], {
        x: x + 0.3, y: y + 0.56, w: 5.0, h: 0.68,
        fontFace: BODYF, fontSize: 13, color: c === 0 ? BODY : SLATE, margin: 0, lineSpacing: 17,
      });
    }
  });
  s.addNotes(
    "Keep this short and unsentimental — three strengths, three costs. This is the self-awareness the class is really listening for."
  );
}

// ============================================================
// 9. WHAT EACH CHAPTER TAUGHT ME (dark)
// ============================================================
{
  const s = darkSlide();
  s.addText("What each chapter taught me", {
    x: M, y: 0.8, w: 11.0, h: 0.75,
    fontFace: HEAD, fontSize: 36, bold: true, color: WHITE, margin: 0, valign: "middle",
  });

  const lessons = [
    ["Uncertainty at nineteen", "How to move"],
    ["Entrepreneurship", "How to see"],
    ["The decade at KUBRA", "How to bring people with me"],
    ["This transition", "When not to move"],
  ];
  lessons.forEach((l, i) => {
    const y = 2.05 + i * 1.18;
    s.addShape(pres.ShapeType.ellipse, {
      x: M, y: y + 0.16, w: 0.5, h: 0.5,
      fill: { color: INK_SOFT }, line: { color: COPPER, width: 1 },
    });
    s.addText(String(i + 1), {
      x: M, y: y + 0.16, w: 0.5, h: 0.5,
      fontFace: BODYF, fontSize: 14, bold: true, color: COPPER_LT, align: "center", valign: "middle", margin: 0,
    });
    s.addText(l[0], {
      x: M + 0.85, y: y + 0.16, w: 4.6, h: 0.5,
      fontFace: BODYF, fontSize: 17, color: ICE, margin: 0, valign: "middle",
    });
    s.addText("→", {
      x: M + 5.5, y: y + 0.16, w: 0.6, h: 0.5,
      fontFace: BODYF, fontSize: 18, bold: true, color: COPPER, margin: 0, valign: "middle",
    });
    s.addText(l[1], {
      x: M + 6.2, y: y + 0.16, w: 6.0, h: 0.5,
      fontFace: HEAD, fontSize: 22, bold: true, color: WHITE, margin: 0, valign: "middle",
    });
  });
  s.addNotes("Four beats, said plainly. This is the spine of the whole talk if I only had thirty seconds.");
}

// ============================================================
// 10. SUCCESS, REDEFINED (light)
// ============================================================
{
  const s = lightSlide();
  s.addText("How I think about success now", {
    x: M, y: 0.75, w: 11.0, h: 0.75,
    fontFace: HEAD, fontSize: 36, bold: true, color: INK, margin: 0, valign: "middle",
  });

  const panels = [
    {
      head: "WHEN I ARRIVED, AT SEVENTEEN",
      lines: [
        "Success meant proving I could make it on my own.",
        "Work hard, perform well, and things would work out.",
        "The measure was the title, the outcome, the proof.",
      ],
      dark: false,
    },
    {
      head: "TODAY",
      lines: [
        "Still building things that matter — and building people.",
        "Creating organizations that can succeed without me.",
        "Choosing what comes next because the work reflects who I have become, not because a title tells me who I am.",
      ],
      dark: true,
    },
  ];
  panels.forEach((p, i) => {
    const x = M + i * 6.0;
    s.addShape(pres.ShapeType.roundRect, {
      x, y: 1.75, w: 5.6, h: 3.95, rectRadius: 0.08,
      fill: { color: p.dark ? INK : TINT }, line: { color: p.dark ? INK : TINT, width: 1 },
    });
    s.addText(p.head, {
      x: x + 0.35, y: 2.05, w: 4.9, h: 0.3,
      fontFace: BODYF, fontSize: 11, bold: true, charSpacing: 2.5,
      color: p.dark ? COPPER_LT : SLATE, margin: 0,
    });
    s.addText(
      p.lines.map((t, j) => ({ text: t, options: { bullet: true, breakLine: j < p.lines.length - 1 } })),
      {
        x: x + 0.35, y: 2.5, w: 4.9, h: 3.1, valign: "top",
        fontFace: BODYF, fontSize: 15, color: p.dark ? ICE : BODY,
        margin: 0, lineSpacing: 22, paraSpaceAfter: 14,
      }
    );
  });
  s.addNotes("Then and now, side by side. The change is not that ambition went away — it is what the ambition is attached to.");
}

// ============================================================
// 11. THE QUESTION (dark close)
// ============================================================
{
  const s = darkSlide();
  s.addText("THE CHAPTER I AM BEGINNING NOW", {
    x: M, y: 1.35, w: 8.0, h: 0.3,
    fontFace: BODYF, fontSize: 12, bold: true, charSpacing: 4, color: COPPER, margin: 0,
  });
  s.addText(
    "What do I actually want the next chapter of my life to be about?",
    { x: M, y: 1.85, w: 11.3, h: 2.2, fontFace: HEAD, fontSize: 38, bold: true, color: WHITE, margin: 0, lineSpacing: 46 }
  );
  s.addText(
    "For the first time, I can ask that without attaching a financial requirement, a corporate title, or somebody else's expectation to the answer. I do not know the complete answer yet — and perhaps that is the most important part of my leadership journey today.",
    { x: M, y: 4.25, w: 9.8, h: 1.2, fontFace: BODYF, fontSize: 16, color: ICE, margin: 0, lineSpacing: 24 }
  );
  s.addText("Thank you — I would rather hear your questions than my own conclusions.", {
    x: M, y: 5.55, w: 10.6, h: 0.55,
    fontFace: HEAD, fontSize: 20, italic: true, color: COPPER_LT, margin: 0, valign: "middle",
  });
  for (let i = 0; i < 5; i++) {
    s.addShape(pres.ShapeType.ellipse, {
      x: M + i * 0.34, y: 6.45, w: 0.18, h: 0.18,
      fill: { color: i === 4 ? COPPER : INK_SOFT },
      line: { color: i === 4 ? COPPER : INK_SOFT, width: 1 },
    });
  }
  s.addNotes(
    "Close on the open question rather than a tidy answer, and hand the room back to the class. With 170 people from very different starting points, the invitation to respond is the point."
  );
}

pres.writeFile({ fileName: "My_Leadership_Journey.pptx" }).then((f) => console.log("wrote", f));
