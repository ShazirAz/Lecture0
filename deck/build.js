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
  s.addNotes("[0:00\u20130:45 \u00b7 Opening]\n\nTONE FOR THE WHOLE TALK: quiet, specific, unhurried. This is not a highlight reel and not a confession \u2014 it is a person telling the truth about what he learned. Let facts do the emotional work; never tell the room how to feel. Short sentences. Long pauses where it matters. No triumph in the wins, no self-pity in the losses.\n\nSAY (roughly): \"If I had to describe my leadership journey in one sentence, I'd say it has been a journey from learning how to depend on myself \u2014 to learning how to build through other people \u2014 and now to learning who I am when there is nothing I have to prove.\"\n\nThen stop. Let that sit for two full seconds before clicking.\n\nDELIVERY: Say the sentence slower than feels natural. Don't introduce yourself with credentials \u2014 the story will earn them. If you want a name/section line, this is where to say it, in one breath, then move on.\n\nTIMING: 10\u201312 minutes total. If you only have 6, cut slides 8 and 10 and shorten Chapter Three.");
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
  s.addNotes("[0:45\u20131:30 \u00b7 The map]\n\nWHY THIS SLIDE: 170 people from very different starting points need the shape before the detail. Giving them the map buys you their patience for the hard middle.\n\nSAY: \"I think about my life in five chapters. Two of them I chose. Three of them chose me.\"\n\nThen walk the row quickly \u2014 five to eight seconds each, no more. Do not tell the stories yet; you're only planting flags. The line at the bottom is the whole talk in nine words: depend on myself \u2192 build through other people \u2192 know who I am without the role.\n\nDELIVERY: This is the one moment to be brisk. Everything after it slows down.\n\nTRANSITION: \"Chapter one starts at an airport.\"\n");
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
  s.addNotes("[1:30\u20132:30 \u00b7 Chapter One \u2014 Leaving Home]\n\nSAY: \"I was born in India. I came to the United States at seventeen, on a scholarship.\"\n\nBEATS:\n1. Seventeen is the number to lean on. \"At seventeen, you don't understand the magnitude of a decision like that.\" Name what you were leaving \u2014 family, country, everything familiar \u2014 and then admit the honest part: you weren't frightened, you were excited.\n2. The theory of the world you arrived with: work hard, perform well, things work out. Say it as if you still believed it.\n3. Two years of evidence: 4.0 GPA. \"I thought my job was simply to keep performing.\"\n\nDELIVERY: Warm, slightly amused at your younger self \u2014 but never mocking him. The audience should like this kid, because in four slides something is going to happen to him. Many people in that room arrived somewhere at seventeen or eighteen with the same formula; you are describing them too.\n\nTRANSITION (say it flat, no drama): \"Then, when I was nineteen, the scholarship funding stopped.\"\n");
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
  s.addNotes("[2:30\u20134:30 \u00b7 Chapter Two \u2014 When the System Said No \u00b7 THE CORE OF THE TALK]\n\nSlow all the way down. This is the two minutes people will remember. Resist any urge to make it dramatic \u2014 the facts are already dramatic; your job is to stay level.\n\nBEATS:\n1. The bills went unpaid. For weeks I tried to reach the scholarship agency. Eventually the housing director came to my dorm room and told me I had one week to leave.\n2. The meeting with the dean. \"I explained that I had done everything I was supposed to do. I was performing. The agency had failed to pay. I asked for one more semester.\" Pause. \"The answer was no.\" Pause again \u2014 count to two.\n3. The quote at the bottom: \"I remember being told that, at the end of the day, the school was a business.\" Say it without editorial. Let the room supply its own reaction.\n4. Relatives, friends, bank after bank. Everyone said no.\n5. The call I did not make \u2014 my parents in India. \"I knew they couldn't solve it, and I didn't want to hand them a crisis they were powerless to fix.\" This is the most human line in the talk. Don't rush it, and don't explain it.\n6. Then the recovery, briskly: a family friend's place in California, work with a small consulting company in Colorado, paying the university back, courses wherever I could, credits transferred. It took years to finish.\n\nLAND IT: \"What I learned at nineteen is that sometimes the expected path simply disappears. And when it does, you find another one.\" Then, honestly: \"That gave me resilience. It also gave me an instinct that has been both a strength and a weakness ever since \u2014 when things get hard, I solve it myself.\"\n\nDELIVERY: No wobble in the voice, no apology. If you feel the room go quiet, let it stay quiet.\n\nTRANSITION: \"For a long time, that instinct worked extremely well.\"\n");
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
  s.addNotes("[4:30\u20136:00 \u00b7 Chapter Three \u2014 Building What I Could See]\n\nChange of energy here \u2014 this chapter should feel lighter and faster. You are allowed to enjoy it.\n\nSAY: \"I built a career at GE, and later started my own company, iFactor. And I discovered something about myself that has been true ever since: I love seeing what might be possible before it's obvious.\"\n\nBEATS:\n1. The mundane problem: when the power goes out, customers know nothing. The utility has the data \u2014 it's trapped in operational systems.\n2. The naive question: \"Why can't we just show customers where the outages are?\"\n3. The chips on the left are the punchline \u2014 say them as a list and let the room laugh: no Google Maps, no smartphones, and we built an early prototype on Microsoft CarPoint. On a CD-ROM.\n4. The demo: an executive asked, almost incredulously, \"Is this for real? How come no one else is doing this?\" And we did not win the sale. Later, another executive told us publishing outages would be showing the utility's dirty laundry to the world.\n5. We kept building the data infrastructure anyway. Then smartphones arrived, expectations changed, and suddenly every utility wanted exactly what we had been building.\n\nLAND IT: \"I'm comfortable building for a future that hasn't arrived yet.\" Then the cost, immediately: \"But sometimes I see the destination so clearly that I underestimate how hard it is for everyone else to see it.\"\n\nDELIVERY: Self-aware, not boastful. The blind spot line is what keeps this slide from being a brag \u2014 do not cut it.\n\nTRANSITION: \"The next chapter is where that started to matter.\"\n");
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
  s.addNotes("[6:00\u20137:30 \u00b7 Chapter Four \u2014 Building People]\n\nThis is the leadership content of the talk. If a classmate remembers one idea, make it this one.\n\nSAY: \"Hearst acquired iFactor, and that took me into the next decade of my life at KUBRA. When I became CTO, we faced a massive technology transformation.\"\n\nBEATS:\n1. The setup: talented engineers who had spent twenty years building the systems that made the company successful \u2014 and those systems were aging. We needed to move from fragmented on-premise applications to a modern cloud and SaaS platform.\n2. The confession (left card): \"Earlier in my career, I would have attacked that as a technology problem.\"\n3. The discovery (right card): the real challenge was human. \"The engineers resisting weren't incapable. They were proud. They had built something that mattered. Asking them to abandon it could sound like telling them that twenty years of their professional lives had been a mistake.\"\n4. The move \u2014 say this line slowly, it is the hinge: \"So instead of telling them they were wrong, I told them they had been right.\" They built the right technology for the previous era; that's why the company succeeded. And the world was changing again.\n5. What we actually did: paired deep industry knowledge with people who brought cloud and SaaS experience; gave people the chance to learn instead of treating them as legacy to remove.\n6. The number: 50 to more than 250 \u2014 and say the part the number hides: we grew it without throwing away the people who got us there.\n\nLAND IT: \"Leadership is not being the person with the smartest answer. It's creating enough trust, clarity and shared purpose that other people can build something with you.\" Then connect back: \"For someone whose first great lesson in life was self-reliance, that was a real evolution.\"\n\nDELIVERY: This is where you sound like a leader rather than a survivor. Steady, generous, credit outward.\n");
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
  s.addNotes("[7:30\u20139:00 \u00b7 Chapter Five \u2014 The Other Side of the Finish Line]\n\nDrop the energy again. Deliver this one plainly \u2014 the room will do the rest.\n\nBEATS:\n1. \"In 2026, KUBRA was sold to REPAY. I played an important role in getting the transaction done. It was the second major exit of my career, and something I was genuinely proud of.\"\n2. \"On June 1, the deal closed.\" Pause. \"And that same day, I learned my role was being eliminated. REPAY had its own technology leadership.\"\n3. The honest part \u2014 the reason this chapter is in the talk: \"What surprised me wasn't losing the job. It was discovering how much of my identity had become attached to being needed. For years, I was the person people called when something had to be built, fixed, transformed or decided. And suddenly, nobody needed me to do that.\"\n4. \"My first instinct was the instinct I built at nineteen: move. Find another path. Solve the problem.\" Pause. \"This time, I'm trying to do something different. I'm trying to pause.\"\n\nDELIVERY: No bitterness \u2014 not a word about fairness. Matter-of-fact reporting of an unexpected internal discovery. If you can say this without protecting yourself, the room will trust everything else you said.\n\nTRANSITION: \"Looking back, every strength I built came with a cost.\"\n");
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
  s.addNotes("[9:00\u20139:40 \u00b7 Every strength cast a shadow]\n\nFast slide, said as a list. Do not elaborate \u2014 the audience has already lived the stories, so each pair should land in one breath.\n\nSAY: \"Self-reliance got me through nineteen. It also means my instinct, when things get hard, is to carry it alone rather than ask.\nSeeing early built two companies. It also means I underestimate how hard it is for everyone else to see it.\nBeing the person people call gave me a career. It also meant I borrowed my identity from the role.\"\n\nDELIVERY: This is the credibility slide \u2014 you're doing on stage what you'd ask of anyone you lead. Say it without hedging, then stop. Silence here is more effective than a summary.");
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
  s.addNotes("[9:40\u201310:10 \u00b7 What each chapter taught me]\n\nThe compression slide. Four beats, one breath each, small pause between them.\n\nSAY: \"At nineteen, uncertainty taught me how to move. Entrepreneurship taught me how to see. KUBRA taught me how to bring people with me. And this transition is teaching me that leadership may also require knowing when not to move.\"\n\nDELIVERY: Cadence matters more than content here \u2014 it's a rhythm the room can carry out of the classroom. Practice it until it's four clean beats, not a paragraph. If you are running long, this is the slide to say from memory while advancing straight through slide 10.");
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
  s.addNotes("[10:10\u201310:40 \u00b7 Success, then and now]\n\nSAY: \"I came to America believing success meant proving I could make it on my own.\"\n\nPoint at the left panel, briefly \u2014 that was the whole theory: the title, the outcome, the proof.\n\nThen: \"Today I think about it differently. It's still about building things that matter. But it's also about building people \u2014 creating organizations that can succeed without me \u2014 and choosing what comes next not because I need another title to tell me who I am, but because the work itself reflects who I have become.\"\n\nDELIVERY: Say the right-hand panel to the room, not to the slide. Slight warmth is fine here; this is the closest the talk comes to a thesis. Then get out of the way \u2014 the last slide is the point.");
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
  s.addNotes("[10:40\u201311:00 \u00b7 The close, then Q&A]\n\nLet the question sit on screen for a beat before you say anything.\n\nSAY: \"For the first time in my professional life, I can ask a question without attaching a financial requirement, a corporate title, or somebody else's expectations to the answer: what do I actually want the next chapter of my life to be about?\"\n\nPause. \"I don't know the complete answer yet. And perhaps that's the most important part of my leadership journey today.\"\n\nThen hand it over: \"That's the chapter I'm beginning now \u2014 and I'd rather hear your questions than my own conclusions.\"\n\nDELIVERY: Do not resolve it. The temptation will be to add a hopeful sentence so the room feels comfortable; resist it. Ending on an open question in a room of 170 people who are all mid-transition themselves is the strongest possible finish.\n\nIF ASKED \"so what will you do next?\" \u2014 the honest answer is the good one: \"I'm deliberately not answering that yet, and that's new for me.\"\n");
}

pres.writeFile({ fileName: "My_Leadership_Journey.pptx" }).then((f) => console.log("wrote", f));
