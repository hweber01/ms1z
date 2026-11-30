/**
 * build_planning_doc.js
 * Builds the Hebrew planning document (2026-11-18_digital-course-platform-recommendation.docx).
 * Content is inline (version 6). Usage: node build_planning_doc.js <out.docx>
 */
/**
 * build_doc.js
 * ------------
 * Generates the Hebrew (RTL) Word document:
 *   2026-11-18_digital-course-platform-recommendation.docx
 *
 * Content: research summary and recommendation for publishing a digital
 * course on "structured thinking: military planning for everyday life".
 *
 * Usage:
 *   node build_doc.js <output-path>
 *
 * Notes:
 *   - All paragraphs are RTL (bidirectional) and all runs are rightToLeft.
 *   - Lists use a numbering config (no literal bullet characters).
 *   - Tables use DXA widths on both table and cells.
 */
const fs = require("fs");
const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  Table, TableRow, TableCell, WidthType, ShadingType, LevelFormat,
  ExternalHyperlink, BorderStyle,
} = require("docx");

const OUT = process.argv[2] || "out.docx";
const FONT = "Arial";

// ---------- helpers ----------

/** Regular RTL paragraph. Accepts a string or an array of [text, bold] pairs. */
function p(content, opts = {}) {
  const parts = Array.isArray(content) ? content : [[content, false]];
  return new Paragraph({
    bidirectional: true,
    alignment: AlignmentType.RIGHT,
    spacing: { after: 120 },
    ...opts,
    children: parts.map(([t, b]) => new TextRun({ text: t, bold: b, rightToLeft: true, font: FONT })),
  });
}

/** RTL bullet item. level 0 or 1. */
function b(content, level = 0) {
  const parts = Array.isArray(content) ? content : [[content, false]];
  return new Paragraph({
    bidirectional: true,
    alignment: AlignmentType.RIGHT,
    numbering: { reference: "bullets", level },
    spacing: { after: 60 },
    children: parts.map(([t, bold]) => new TextRun({ text: t, bold, rightToLeft: true, font: FONT })),
  });
}

/** RTL numbered item. instance separates independent numbered lists. */
function n(content, instance = 1) {
  const parts = Array.isArray(content) ? content : [[content, false]];
  return new Paragraph({
    bidirectional: true,
    alignment: AlignmentType.RIGHT,
    numbering: { reference: "numbers", level: 0, instance },
    spacing: { after: 60 },
    children: parts.map(([t, bold]) => new TextRun({ text: t, bold, rightToLeft: true, font: FONT })),
  });
}

/** Heading (level 1 or 2). */
function h(text, level = 1) {
  return new Paragraph({
    heading: level === 1 ? HeadingLevel.HEADING_1 : HeadingLevel.HEADING_2,
    bidirectional: true,
    alignment: AlignmentType.RIGHT,
    children: [new TextRun({ text, rightToLeft: true })],
  });
}

/** Table cell with optional header shading. */
function cell(text, width, header = false) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: header ? { type: ShadingType.CLEAR, color: "auto", fill: "D9E2F3" } : undefined,
    margins: { top: 80, bottom: 80, left: 100, right: 100 },
    children: [new Paragraph({
      bidirectional: true,
      alignment: AlignmentType.RIGHT,
      children: [new TextRun({ text, bold: header, rightToLeft: true, font: FONT, size: 19 })],
    })],
  });
}

/** RTL table from a header row and data rows. */
function table(widths, header, rows) {
  const total = widths.reduce((a, c) => a + c, 0);
  return new Table({
    width: { size: total, type: WidthType.DXA },
    columnWidths: widths,
    visuallyRightToLeft: true,
    rows: [
      new TableRow({ tableHeader: true, children: header.map((t, i) => cell(t, widths[i], true)) }),
      ...rows.map(r => new TableRow({ children: r.map((t, i) => cell(t, widths[i])) })),
    ],
  });
}

/** Source line with a clickable link. */
function src(label, url) {
  return new Paragraph({
    bidirectional: true,
    alignment: AlignmentType.RIGHT,
    numbering: { reference: "bullets", level: 0 },
    spacing: { after: 40 },
    children: [
      new TextRun({ text: label + ": ", rightToLeft: true, font: FONT, size: 18 }),
      new ExternalHyperlink({
        link: url,
        children: [new TextRun({ text: url, style: "Hyperlink", font: FONT, size: 18 })],
      }),
    ],
  });
}

// ---------- content ----------
// Version 6 (19.11.2026): situation assessment = Time, Space, Influencing Factors.
// Version 5 (19.11.2026): method named Goal-First Planning; marketing framing research and book insights.
// Version 4 (19.11.2026): target audience set to new managers and team leads after niche research.
// Version 3 (19.11.2026): adds task cascading, exercise types, capstone
// exercise, and target-audience (niche) chapter. Real employer example
// is intentionally NOT used; all examples are fictional.

const W = [1700, 1500, 1700, 2100, 2026]; // platform table, sums to 9026 (A4 text width)
const T = [2600, 3200, 3226];              // terminology table
const C = [2200, 3400, 3426];              // cascade table
const N = [2000, 3200, 3826];              // niches table

const nEx = (x) => n(x, 2); // exercises list numbering
const nCap = (x) => n(x, 3); // capstone list numbering

const children = [
  new Paragraph({
    heading: HeadingLevel.TITLE,
    bidirectional: true,
    alignment: AlignmentType.CENTER,
    children: [new TextRun({ text: "קורס דיגיטלי: Goal-First Planning למנהלים חדשים", rightToLeft: true })],
  }),
  p("השיטה, מבנה הקורס, תרגילים, קהלי יעד והמלצה לפלטפורמה | גרסה 6 | 19.11.2026", { alignment: AlignmentType.CENTER }),

  // ---- 1. bottom line
  h("1. השורה התחתונה"),
  b([["מה הקורס מלמד: ", true], ["תהליך חשיבה שבו המשימות נגזרות מהמטרה. לא חשיבה ביקורתית. הבעיה שהקורס פותר: אנשים ממוקדי משימה, שלא יודעים ממה המשימה נגזרת ולמה היא קיימת."]]),
  b([["העיקרון המרכזי: ", true], ["המטרה קבועה, המשימות גמישות. משימה היא דרך להגשים מטרה, לא המטרה עצמה."]]),
  b([["העיקרון השני: ", true], ["גלגול משימות. המשימה של הדרג הפוקד היא המטרה של הדרג שמתחתיו."]]),
  b([["קהל יעד ראשון: ", true], ["מנהלים חדשים וראשי צוותים. נבחר אחרי מחקר נישות (סעיף 7)."]]),
  b([["פלטפורמה ראשית: ", true], ["Udemy. מביאה תנועה בעצמה, מתאימה לקורס באנגלית לקהל רחב, ופתוחה לכל מרצה בלי אישור מראש."]]),
  b([["פורמט: ", true], ["מצגות עם קריינות בקול שלך, בלי להופיע מול מצלמה, ותרגילים מסוגים שונים."]]),
  b([["מוצר משלים: ", true], ["חוברת עבודה ותבניות (PDF) ב-Gumroad או Payhip."]]),
  b([["שם השיטה: ", true], ["Goal-First Planning. המקור הצבאי מוזכר כמקור לאמינות, לא בשם או בכותרת (סעיף 8)."]]),
  b([["מוצר שלם: ", true], ["קורס, חוברת עבודה, תבניות ודף סיכום של עמוד אחד."]]),
  b([["ציפיות: ", true], ["הכנסה צדדית. אין לי נתונים אמינים על הכנסה טיפוסית של קורס חדש."]]),

  // ---- 2. the method
  h("2. השיטה"),
  p("כפי שגובשה בשיחה, על דוגמה של ארוחת צהריים."),

  h("שלב 1: מטרה", 2),
  b("המטרה היא מצב הסיום בלבד, במילים הכי פשוטות."),
  b("לא מכניסים למטרה זמנים, איכות או דרך ביצוע. אלה אילוצים, והם שייכים להערכת המצב."),
  b([["דוגמה: ", true], ["כל מי שבקבוצה שאוכלת יהיה שבע."]]),
  b([["טעות נפוצה: ", true], ["\"עד 13:00 כולם יאכלו ארוחה בריאה\". השעה והבריאות הם אילוצים, לא המטרה."]]),

  h("שלב 2: הערכת מצב", 2),
  b([["זמן: ", true], ["מתי צריך לאכול, כמה זמן פנוי, כמה זמן לוקחת כל אפשרות."]]),
  b([["מרחב: ", true], ["איפה כל אחד נמצא, איפה מכינים, מה יש בסביבה."]]),
  b([["גורמים משפיעים: ", true], ["כל מה שמשפיע על הדרך למטרה. ארבעה סוגים:"]]),
  b("תנאים: דברים צפויים שלא תלויים בך, ומתכננים סביבם מראש. הם לא תקלה, הם המציאות. דוגמה: יורד גשם, אז קונים מוקדם או מזמינים משלוח. חם מאוד, אז לא משאירים אוכל בחוץ. חג, אז בודקים מה פתוח.", 1),
  b("כוחותינו: אנשים, כסף, ציוד וידע. דוגמה: מה יש במקרר, מי יכול לעזור, מי יודע לבשל.", 1),
  b("גורמים אחרים: מי שמושפע או משפיע. דוגמה: האוכלים, הכמות, ההעדפות והאלרגיות שלהם.", 1),
  b("מה עלול לקרות (דפ\"א, דרך פעולה אפשרית): אירועים שאולי יקרו. בצבא הדפ\"א מתייחסת לאויב. בחיים היא מתייחסת למה שעלול לקרות:", 1),
  b("דפ\"א סבירה: הכי סביר שיקרה. מתכוננים אליה תמיד. דוגמה: הילד הבררן מסרב למנה.", 1),
  b("דפ\"א מסוכנת: הכי מסכנת את המטרה. מכינים לה גיבוי. דוגמה: מי שמבשל מתעכב ואין מי שיכין.", 1),
  b("דפ\"א לא סבירה: סיכוי נמוך. מכירים בה, לא משקיעים בה. דוגמה: הפסקת חשמל.", 1),
  b([["ההבחנה החשובה: ", true], ["תנאי הוא דבר צפוי שמתכננים סביבו (גשם). דפ\"א היא דבר שאולי יקרה ומתכוננים אליו (מצרך שנגמר). המבנה מבוסס על מקורות חלקיים ועל אישור שלך, לא על נוסח רשמי של נוהל הקרב."]]),

  h("שלב 3: כוחות ומשימות", 2),
  b("משימה היא פעולה שמקרבת אותך למטרה. תמיד \"משימה לאור המטרה\"."),
  b("כל משימה מוצמדת לגורם מבצע ספציפי."),
  b("מבחן פשוט: כל משימה חייבת להמשיך את המשפט \"כדי ש...\" ולהוביל למטרה."),
  b([["דוגמה: ", true], ["אני: לבחור מנה שכולם יאכלו, לבשל, לארוז מנה למי שבעבודה. בן הזוג: לקנות מצרכים חסרים, להגיש, להשאיר מנה לילד שחוזר מאוחר, ולהפעיל גיבוי אם אני מתעכב."]]),

  h("שלב 4: בקרה ומעבר לחלופה", 2),
  b("בסוף כל משימה שואלים: התקרבנו למטרה?"),
  b("אם לא, עוברים לתוכנית חלופית."),
  b("משימות יכולות להשתנות, להתווסף או לרדת. המטרה נשארת."),
  b([["כשנראה שהמטרה בלתי אפשרית: ", true], ["לא משנים את המטרה, מרחיבים את החיפוש אחרי משימות. דוגמה: אין כסף ואין אוכל, אז המשימה הופכת להיות להביא אוכל מבית תמחוי או למצוא מסעדה שנותנת אוכל בחינם."]]),
  b([["הסתייגות לשיקולך: ", true], ["כשהמטרה באה מגורם אחר (מנהל, לקוח) והמצב השתנה מהיסוד, מדווחים לו ולא מוותרים לבד."]]),

  // ---- 3. cascading
  h("3. גלגול משימות בין דרגים"),
  b("המשימה של הדרג הפוקד הופכת למטרה של הדרג שמתחתיו."),
  b("כל דרג מריץ את התהליך המלא על המטרה שלו: הערכת מצב, כוחות ומשימות, בקרה."),
  b("המשימה שהדרג הפוקד רושם בטבלה שלו היא שורה אחת. אצל הדרג שמתחתיו היא הופכת למטרה, עם תוכנית שלמה."),
  p([["דוגמה בדיונית: מתקן ספורט", true]]),
  table(C,
    ["דרג", "מטרה", "משימות (דוגמאות)"],
    [
      ["מנהל המתקן", "להרוויח כמה שיותר כסף במהלך השנה", "מינויים לאורך השנה, ארגון טורניר, השכרת המתקן לאירועים"],
      ["מנהל הטורניר", "טורניר שמתקיים ומצליח (המשימה שקיבל ממנהל המתקן)", "שחקנים, שופטים, כרטיסים, סדרנים, אבטחה"],
      ["מנהל האבטחה", "סביבה בטוחה, כדי שהטורניר יתקיים בלי הפרעות", "צוות גדרות, צוות שערים, צוות סדרנים בכל אצטדיון"],
      ["ראש צוות השערים", "כניסה בטוחה ומסודרת של הקהל", "בדיקות בשערים, ניהול תורים, טיפול בחריגים"],
    ]),
  p(""),
  h("למה זה הלב של הבעיה", 2),
  b("מי שמקבל משימה ולא מכיר את המטרה של הדרג שמעליו, יבצע אותה גם כשהיא כבר לא משרתת אף אחד."),
  b("מי שמכיר את המטרה שמעליו יכול לשנות משימות בעצמו כשהמצב משתנה."),
  b("בצבא האמריקאי מקובל להכיר את הכוונה עד שני דרגים מעליך. הניסוח המדויק בתורה לא אומת."),
  b("לשיווק: אמריקאים מכירים את המונח \"cascading goals\" מעולם ה-OKR. אפשר להשתמש בו כגשר, ולהראות מה השיטה מוסיפה: הערכת מצב, בקרה וגמישות משימות."),

  // ---- 4. terminology
  h("4. מונחים לקורס באנגלית"),
  p("בעיה מהותית: בצבא האמריקאי \"mission\" היא בעצם משימה. אמריקאי ששומע \"mission\" יחשוב על משימה ולא על מטרה. צריך מונחים חד-משמעיים שמוגדרים כבר בשיעור הראשון."),
  table(T,
    ["מונח בעברית", "הצעה באנגלית", "הערה"],
    [
      ["מטרה", "Goal או End State", "להימנע מ-Mission"],
      ["הערכת מצב", "Situation Assessment", "זמן, מרחב, גורמים משפיעים"],
      ["גורמים משפיעים", "Influencing Factors", "המינוח הצבאי. כולל ארבעה סוגים"],
      ["תנאים", "Conditions", "מזג אוויר, חגים, תנועה"],
      ["כוחותינו", "Our Resources", "אנשים, כסף, ציוד, ידע"],
      ["גורמים אחרים", "Others Involved", "מי שמושפע או משפיע"],
      ["מה עלול לקרות / דפ\"א", "What Could Happen: Most Likely, Most Dangerous, Unlikely", "מאומת: MLCOA ו-MDCOA בתורת ה-IPB של צבא ארה\"ב"],
      ["כוחות ומשימות", "Who Does What / Tasks and Owners", "כל משימה עם אחראי"],
      ["משימה לאור המטרה", "Task in Light of the Goal", "אפשר לנסח: Every task serves the goal"],
      ["בקרה", "Checkpoint", "אחרי כל משימה"],
      ["תוכנית חלופית", "Plan B / Alternative Plan", ""],
      ["גלגול משימות", "Cascading: Your Task Is My Goal", "גשר למונח המוכר cascading goals"],
      ["שם השיטה", "Goal-First Planning", "ניטרלי, בלי \"military\""],
    ]),
  p(""),

  // ---- 5. course structure
  h("5. מבנה הקורס"),
  p("9 פרקים, מכוונים למנהלים חדשים וראשי צוותים. ארוחת הצהריים היא דוגמת חימום פשוטה. התרגילים המרכזיים: מטבח של מסעדה (באמצע הקורס) וטורניר פוטבול (תרגיל מסכם). יעד: 2 עד 3 שעות וידאו."),
  p([["כלל לחלוקה לשיעורים: ", true], ["שיעור אחד לכל רעיון אחד. מספר השיעורים והתרגילים מוצג בדף הקורס ומשפיע על הערך הנתפס, אבל פירוק מלאכותי נראה מנופח ופוגע בביקורות. הדרך להגדיל ערך היא תרגילים, לא חלוקה של רעיון לכמה שיעורים."]]),
  p([["כלל לשיעורי תצוגה מקדימה: ", true], ["ב-Udemy אפשר לצפות בשיעורים הראשונים בחינם. לכן הם נותנים את ה\"למה\" (משימה היא לא מטרה) ואת התוצאות שהתלמיד יקבל, ולא את שלבי השיטה. את ה\"איך\" מוכרים."]]),
  n([["הבעיה: ", true], ["מנהל חדש: עסוק כל היום, הצוות עסוק, ולא מתקדמים. ההבדל בין משימה למטרה. המודל המלא בעמוד אחד."]]),
  n([["מונחים: ", true], ["מטרה, משימה, אילוץ. למה \"mission\" מבלבל."]]),
  n([["מטרה: ", true], ["איך מנסחים מצב סיום פשוט."]]),
  n([["הערכת מצב, חלק א': ", true], ["זמן ומרחב."]]),
  n([["הערכת מצב, חלק ב': ", true], ["גורמים משפיעים: תנאים, כוחותינו, גורמים אחרים, ומה עלול לקרות (דפ\"א סבירה, מסוכנת ולא סבירה, וכמה להשקיע בכל אחת)."]]),
  n([["כוחות ומשימות: ", true], ["גזירת משימות לאור המטרה, פירוק לתת-משימות, הצמדת אחראי. מבחן \"כדי ש...\"."]]),
  n([["בקרה וחלופות: ", true], ["בקרה אחרי כל משימה, מעבר לחלופה, ומה עושים כשהדרך נראית חסומה."]]),
  n([["גלגול משימות: ", true], ["המשימה שלך היא המטרה של מי שמתחתיך. איך מקבלים משימה מהמנהל, ואיך מורידים משימה לצוות. תרגיל: מטבח של מסעדה."]]),
  n([["תרגיל מסכם ויישום: ", true], ["טורניר פוטבול (ראו סעיף 6), ואחריו התהליך המלא על אתגר אמיתי מהצוות של התלמיד."]]),

  h("טעויות נפוצות שכדאי ללמד במפורש", 2),
  p("את כולן עשיתי בעצמי בשיחה, ולכן סביר שגם התלמידים יעשו אותן:"),
  b("לקפוץ ישר למשימה (\"צריך להכין ארוחה\") ולקרוא לה מטרה."),
  b("לדחוס לתוך המטרה זמן, איכות או דרך ביצוע."),
  b("לרשום משימות בלי גורם מבצע."),
  b("לרשום בקרה כאילו היא משימה."),
  b("לוותר על המטרה כשהמשימות המוכרות נחסמות."),
  b("לבלבל בין תנאי צפוי (גשם) לבין סיכון (מצרך שנגמר), ולכן לא לתכנן סביב התנאי מראש."),
  b("לבצע משימה שהתקבלה מלמעלה בלי לשאול איזו מטרה היא משרתת."),

  // ---- 6. exercises
  h("6. תרגילים"),
  p("המטרה של התרגילים: לתרגל את התהליך ולבנות גמישות מחשבתית. כדאי לגוון בתחומים (בית, עבודה, כסף, בריאות, קריירה), כדי שהתלמיד יראה שהשיטה עובדת בכל מקום."),
  h("סוגי תרגילים", 2),
  nEx([["משימה או מטרה? ", true], ["שאלות אמריקאיות: מסווגים משפטים כמטרה, משימה או אילוץ."]]),
  nEx([["גזירה הפוכה: ", true], ["מקבלים רשימת מטלות אמיתית ומזהים איזו מטרה כל מטלה משרתת. מטלה בלי מטרה מסומנת למחיקה."]]),
  nEx([["ניקוי מטרה: ", true], ["מקבלים מטרה עמוסה בזמנים ובדרכי ביצוע, ומשאירים רק את מצב הסיום."]]),
  nEx([["אותה מטרה, מצב אחר: ", true], ["משנים נתון אחד בהערכת המצב (זמן, כסף, אנשים) ובודקים איך המשימות משתנות."]]),
  nEx([["דרך חסומה: ", true], ["לוקחים משאבים, ומוצאים לפחות 3 משימות חלופיות לאותה מטרה."]]),
  nEx([["תנאים או סיכונים? ", true], ["מקבלים רשימת גורמים, ומסווגים: תנאי צפוי שמתכננים סביבו, או דבר שעלול לקרות."]]),
  nEx([["מיון דפ\"א: ", true], ["מקבלים רשימת אירועים אפשריים, ומסווגים לסבירה, מסוכנת ולא סבירה."]]),
  nEx([["מבחן \"כדי ש...\": ", true], ["מקבלים רשימת משימות שחלקן לא משרתות את המטרה, ומוצאים את הלא רלוונטיות."]]),
  nEx([["כוחות ומשימות: ", true], ["מקבלים תוכנית, ומוצאים משימות בלי אחראי או אחראי בלי משימה."]]),
  nEx([["בקרה באמצע: ", true], ["תרחיש שמשתנה תוך כדי ביצוע. מחליטים אם להמשיך או לעבור לחלופה."]]),
  nEx([["גלגול: ", true], ["מקבלים משימה מדרג עליון, מנסחים אותה כמטרה, וגוזרים משימות לדרג שמתחת."]]),
  nEx([["ריצה מהירה: ", true], ["תהליך מלא ב-5 דקות על תרחיש אקראי."]]),
  nEx([["המקרה שלך: ", true], ["התהליך המלא על אתגר אמיתי של התלמיד, עם תבנית."]]),

  h("תרגיל גלגול: מטבח של מסעדה", 2),
  p("תרגיל קצר יחסית לאמצע הקורס. ערב אחד במקום חודשים של הכנות, ולכן הלחץ מכריח בקרה ומעבר לחלופות."),
  b([["בעל המסעדה: ", true], ["מטרה: רווח. אחת המשימות: ערב שבת מלא ומוצלח."]]),
  b([["השף: ", true], ["מטרה: כל סועד מקבל את המנה שהזמין, ברמה הנדרשת. משימות לפי עמדות: גריל, סלטים, קינוחים, הגשה."]]),
  b([["אחראי הגריל: ", true], ["מטרה: כל מנה מהגריל יוצאת מוכנה ובזמן. משימות: הכנה מראש, תיאום עם עמדת ההגשה."]]),
  b([["אירועים באמצע: ", true], ["טבח חולה, מצרך שנגמר, שולחן של 20 בלי הזמנה."]]),
  h("תרגיל מסכם: ארגון טורניר פוטבול", 2),
  p([["התרחיש: ", true], ["אתה בצוות של אצטדיון פוטבול בדיוני, עם קבוצה בדיונית. מנהל המתקן הוריד אליך משימה: לארגן טורניר. המטרה שלו, להגדיל את ההכנסות השנתיות, מופיעה בתרחיש."]]),
  nCap([["הפיכת המשימה למטרה: ", true], ["מנסחים את המשימה שקיבלת כמטרה שלך, במצב סיום בלבד."]]),
  nCap([["הערכת מצב: ", true], ["זמן (מתי הטורניר וכמה זמן נשאר), מרחב (המתקן, השערים, החניות), וגורמים משפיעים: תנאים (חום, תנועה כבדה בכבישים), כוחותינו (תקציב, צוות), גורמים אחרים (קבוצות, קהל, תקשורת), ומה עלול לקרות: סבירה (עומס בשערים), מסוכנת (אירוע ביטחוני או סופה), לא סבירה (הפסקת חשמל)."]]),
  nCap([["כוחות ומשימות: ", true], ["חלוקת משימות לראשי מחלקות: תפעול, אבטחה, כרטיסים, אירוח, תקשורת."]]),
  nCap([["גלגול דרג אחד למטה: ", true], ["בוחרים מחלקה אחת. המשימה שלה הופכת למטרה שלה, והיא גוזרת משימות לצוותים שלה."]]),
  nCap([["בקרה ושינויים: ", true], ["באמצע התרגיל מגיעים אירועים חדשים: שחקן מוביל פורש, גל חום, קיצוץ של 20% בתקציב. מתכננים מחדש את המשימות. המטרה נשארת."]]),
  p([["התוצר: ", true], ["תוכנית בעמוד אחד לפי תבנית, ובסוף סרטון עם פתרון לדוגמה והסבר."]]),
  b("פוטבול נבחר כי הוא פופולרי מאוד בקהל האמריקאי. לא להשתמש בשמות או בסימנים של ה-NFL או של קבוצות אמיתיות."),
  b("אותו מבנה מתאים לנישות אחרות: יום ספורט בבית ספר לאנשי חינוך, כנס השקה לאנשי עסקים."),
  b("כל הדוגמאות בדיוניות. לא להשתמש בשמות של מתקנים, תחרויות או מעסיקים אמיתיים בלי אישור."),

  // ---- 7. niches
  h("7. קהלי יעד (נישות): מחקר והחלטה"),
  p([["החלטה: ", true], ["הקורס הראשון מכוון למנהלים חדשים וראשי צוותים, ולא לקהל כללי."]]),
  b("שיטת הבדיקה: מספרי סטודנטים של קורסים מובילים ב-Udemy בכל נישה, ודוח המגמות של Udemy Business ל-2026. אלה אינדיקציות עקיפות, לא נתוני ביקוש אמיתיים. המספרים מצילומי מצב של דפי קורסים ומשתנים."),
  b("מדוח Udemy Business ל-2026 (דוח של Udemy עצמה): ניהול פרויקטים בסיסי במקום הרביעי בצריכה בקטגוריית העסקים, מנהיגות במקום השישי. צריכת קורסי קבלת החלטות עלתה ב-38%."),
  table(N,
    ["נישה", "אינדיקציה לביקוש ב-Udemy", "הערכה"],
    [
      ["מנהלים חדשים וראשי צוותים", "קורסי האצלה עם 15 עד 31 אלף סטודנטים, כולל קורס של 30 דקות שמסומן כרב-מכר", "1. התאמה גבוהה: מקבלים משימות מלמעלה ומורידים למטה"],
      ["מנהלי פרויקטים", "קטגוריה גדולה, בעיקר קורסי הסמכה. קורסי WBS: מאות עד כ-10 אלף", "2. אמינות הכי גבוהה, אבל עלולים לחשוב שהם כבר מכירים"],
      ["צעירים וסטודנטים", "קורסי הצבת מטרות: 2 עד 16 אלף", "3. הבעיה המקורית, רגישים למחיר"],
      ["בעלי עסקים קטנים", "1.5 עד 3 אלף", "נמוך"],
      ["אנשי חינוך", "קורס תכנון שיעורים מוביל: כ-940", "נמוך ב-Udemy"],
      ["אבטחת אירועים", "כמעט אין קורסים, מאות לכל היותר", "נמוך ב-Udemy. אולי מכירה ישירה לארגונים"],
      ["ביטחון ואכיפת חוק", "לא נבדק", ""],
    ]),
  p(""),
  b("שינוי מהגרסה הקודמת: במקום קורס ליבה \"לכולם\" ואחריו נישות, הקורס הראשון כבר מכוון לנישה. המחקר מחזק את ההערכה שקורס כללי חלש."),
  b("גרסאות לנישות נוספות (מנהלי פרויקטים, צעירים) אחרי שלומדים מה עובד בקורס הראשון. השיטה זהה, ומשתנים הדוגמאות והתרגילים."),

  // ---- 8. positioning
  h("8. מיצוב, מסגור וכותרות"),
  h("האם להגיד \"צבאי\"? ממצאי מחקר", 2),
  b("אמון: לפי Gallup הצבא בין המוסדות שהאמון בהם הכי גבוה בארה\"ב (כ-62% ב-2025, כ-61% ב-2026 לפי אתר מצרף). אבל ב-2025 האמון אצל רפובליקנים עלה ב-18 נקודות ואצל דמוקרטים ירד ב-21. המסגור מקטב."),
  b("ב-Udemy: קורסים עם \"Military Leadership\" בכותרת מגיעים לכ-500 עד 1,300 סטודנטים, לעומת 15 עד 31 אלף בקורסי האצלה למנהלים חדשים. המותגים הצבאיים המצליחים נשענים על שם אישי מוכר. זו השוואה, לא מחקר מבוקר."),
  b("חיפוש ב-Udemy: עד 60 תווים בכותרת ו-120 בכותרת משנה (המלצת Udemy). לפי מקורות צד שלישי החיפוש מבוסס מילות מפתח, ועדיף שמילת המפתח הראשית תופיע ראשונה. אנשים מחפשים new manager, delegation, planning, לא military."),
  b("תדמית: קיימת ביקורת שסגנון \"פיקוד ושליטה\" לא מתאים לעולם עסקי שדורש יוזמה. מצאתי פרשנויות, לא סקרים. זה ההפך מהמסר של הקורס: משימות גמישות וצוות שמסתגל."),
  h("תובנות מספרים", 2),
  b([["Obviously Awesome (April Dunford): ", true], ["החלופה האמיתית היא \"ללמוד לבד מטעויות\", לא קורס מתחרה. \"צבאי\" הוא מטען (Baggage) שמביא אסוציאציות לא רצויות והשוואה לאנשים כמו Jocko Willink. הקטגוריה קובעת עם מי משווים אותך. סגנון מומלץ: \"דג גדול בבריכה קטנה\". טענות ערך צריכות הוכחה, וההוכחה תגיע מהביקורות הראשונות."]]),
  b([["Crossing the Chasm (Geoffrey Moore): ", true], ["ראש חוף צר אחד (מנהלים חדשים), ואחריו נישות שכנות. קונים פרגמטיים קונים לפי המלצות. מוצר שלם: כל מה שהלקוח צריך כדי להצליח, לא רק הסרטונים. תרחיש \"יום בחיים\" לפני ואחרי. מור עצמו בנה את הספר על מטאפורה צבאית: צבא כמטאפורה עובד, צבא כזהות המוצר הוא עניין אחר."]]),
  b([["Blue Ocean Strategy (Kim & Mauborgne), יישום שלי: ", true], ["לבטל: חזון ומוטיבציה. לצמצם: תיאוריה והרצאות ארוכות. להגביר: תרגול ותרחישים. ליצור: גלגול משימות, בקרה עם מעבר לחלופה, מיון דפ\"א."]]),
  h("ההחלטה", 2),
  table(N,
    ["רכיב", "החלטה", "הערה"],
    [
      ["קטגוריה", "תכנון והאצלה למנהלים חדשים", "לא Military Leadership ולא Goal Setting כללי"],
      ["שם השיטה", "Goal-First Planning", ""],
      ["המקור הצבאי", "משפט אמינות אחד בתיאור ובשיעור הראשון", "מטאפורה ומקור, לא זהות"],
      ["הבידול", "גלגול משימות, בקרה וחלופות, הרבה תרגול", ""],
      ["הוכחה", "ביקורות מהתלמידים הראשונים", "המטרה של ההשקה"],
    ]),
  p(""),
  p([["הצעות לכותרת (עד 60 תווים): ", true]]),
  b("New Manager Planning: From Assignment to Results"),
  b("Goal-First Planning for New Managers"),
  p([["הצעה לכותרת משנה (עד 120 תווים): ", true]]),
  b("Turn every assignment into a clear goal, the right tasks and a team that adapts. Built on military planning principles."),
  b("בדיקה מומלצת: שני פוסטים בלינקדאין, עם ובלי המסגור הצבאי. אינדיקציה בלבד, כי הקהל שם קטן."),

  // ---- 9. competition
  h("9. התחרות ב-Udemy"),
  b("יש הרבה קורסים על הצבת מטרות. לדוגמה, OKR Goal Setting 101 מציג כ-36 אלף סטודנטים ודירוג 4.5, ו-Goal Setting the SMART Way מציג כ-25 אלף סטודנטים והוא חינמי. הנתונים מדפי הקורסים ומאתרי צד שלישי, ומשתנים כל הזמן."),
  b("רוב הקורסים מתמקדים ב-SMART, חזון ותוכניות פעולה. חלקם מדברים על מצב סיום (End State) לפני תכנון."),
  b("הקורס הקרוב ביותר לזווית שלך הוא Military Planning, שכולל שיעור על Commander's Intent. הוא מכוון לשיטות של הצבא האמריקאי ולא לחיי היום-יום."),
  b("לא מצאתי קורס שמלמד את כל הרצף: מטרה, הערכת מצב, כוחות ומשימות, בקרה וגלגול בין דרגים. זו הערכה מחיפוש מוגבל, לא בדיקה מלאה."),
  p([["הבידול האפשרי: ", true], ["Goal-First Planning: תהליך שלם, גלגול משימות בין דרגים, הרבה תרגילים מסוגים שונים, ודגש על גמישות המשימות. רוב קורסי הצבת המטרות נעצרים בניסוח המטרה."]]),

  // ---- 10. platforms
  h("10. השוואת פלטפורמות"),
  p("הנתונים מבוססים בעיקר על מקורות צד שלישי. את דפי המדיניות הרשמיים של Udemy לא הצלחתי לפתוח מהסביבה הזו, לכן כדאי לאמת שם לפני החלטה."),
  table(W,
    ["פלטפורמה", "מביאה תנועה?", "חלק שלך", "וידאו חובה?", "התאמה אליך"],
    [
      ["Udemy", "כן, שוק גדול", "37% ממכירה אורגנית, כ-97% ממכירה דרך קופון שלך", "כן. מינימום 30 דקות ו-5 שיעורים (לפי מדריכים)", "גבוהה. הבחירה המומלצת"],
      ["Skillshare", "כן, אבל מנוי", "חלק מקופת תמלוגים לפי דקות צפייה", "כן", "נמוכה. מ-2026 נדרשים 50 עוקבים בפלטפורמה כדי לקבל תשלום, והקהל בעיקר יצירתי"],
      ["LinkedIn Learning", "כן, קהל מקצועי", "תשלום מראש ו/או תמלוגים (לא מפורסם רשמית)", "כן, בהפקה שלהם", "בינונית. מתאים לרקע שלך, אבל דורש מועמדות ואישור"],
      ["Thinkific / Teachable / Kajabi", "לא", "כמעט הכל, פחות מנוי חודשי", "לא", "נמוכה כרגע. מתאים רק כשיש קהל משלך"],
      ["Gumroad / Payhip", "כמעט לא", "Gumroad: כ-90%. Payhip חינמי: כ-95%", "לא", "טובה כמוצר משלים (חוברת, תבניות)"],
    ]),
  p(""),
  h("נקודות חשובות על Udemy", 2),
  b("המחירים נקבעים בפועל על ידי מבצעים של Udemy. מחיר רשמי 19.99$ עד 199.99$, אבל במבצע הקורס נמכר בהרבה פחות (מקורות מזכירים 9.99$). ב-37% זה כמה דולרים בודדים למכירה."),
  b("מכירה דרך קופון או קישור שלך משאירה כ-97%. כאן הלינקדאין שלך שווה כסף."),
  b("הכנסה ממנויים מחולקת לפי זמן צפייה. לפי מדריכים הקופה ירדה ל-15% ב-2026. לא נתון רשמי."),
  b("קריינות בבינה מלאכותית: לפי מקור צד שלישי מתקבלת אם היא איכותית, אבל לא קורס שנוצר כולו ב-AI. לא מאומת. עדיף להקליט בקול שלך."),
  b("סוגי התוכן ש-Udemy תומכת בהם (מבחנים, מטלות, קבצים להורדה) לא אומתו מול הדף הרשמי."),

  // ---- 11. credibility
  h("11. אמינות ורקע"),
  b("ב-Udemy הקונה רואה את פרופיל המרצה. מספיק לכתוב \"20 years of project management experience\" ולציין שהשיטה מבוססת על תכנון צבאי."),
  b("להשתמש רק בחומר פומבי ולא מסווג, ולנסח הכל במילים ובדוגמאות שלך."),
  b("את הרקע הצבאי לא חייבים לחשוף. המשפט \"built on military planning principles\" מתאר את מקור השיטה, לא את המרצה."),

  // ---- 12. action plan
  h("12. תוכנית פעולה"),
  h("שלב א': תיקוף (שבוע 1 עד 2)", 2),
  b("לעבור על 10 קורסי הצבת מטרות ותכנון ב-Udemy, ולקרוא את הביקורות השליליות. שם נמצא מה שחסר."),
  b("פוסט אחד או שניים בלינקדאין עם דוגמה מהשיטה. לבדוק תגובות."),
  b("לבחור כותרת אחת, הבטחה אחת, ואם רוצים נישה ראשונה."),
  h("שלב ב': הפקה (שבוע 3 עד 9)", 2),
  b("תסריט לכל שיעור, ואחריו מצגת."),
  b("כתיבת התרגילים והתרגיל המסכם, כולל פתרונות לדוגמה."),
  b("הקלטת קריינות: מיקרופון USB פשוט ותוכנה כמו OBS."),
  b("חוברת עבודה PDF עם תבנית לכל שלב בתהליך."),
  h("שלב ג': השקה (שבוע 10 עד 11)", 2),
  b("העלאה ל-Udemy ומעבר בדיקת האיכות."),
  b("קופון השקה לקהל הלינקדאין. המטרה הראשונה: ביקורות, לא כסף."),
  h("שלב ד': אחרי ההשקה", 2),
  b("שיפור לפי ביקורות."),
  b("חוברת העבודה כמוצר נפרד ב-Gumroad או Payhip."),
  b("גרסה ראשונה לנישה, לפי מה שלמדת מקורס הליבה."),
  b("אופציונלי: מועמדות ל-LinkedIn Learning."),

  // ---- 13. risks
  h("13. סיכונים"),
  b("אין שליטה על המחיר ב-Udemy. ההכנסה למכירה נמוכה."),
  b("קטגוריית הצבת המטרות צפופה. בלי כותרת חדה ובידול ברור, קורס חדש עלול להיקבר."),
  b("דוגמת ארוחת הצהריים עלולה להיראות טריוויאלית. לכן לשלב לצידה דוגמאות מהעבודה ואת התרגיל המסכם."),
  b("הפקת התרגילים לוקחת זמן, ולכן לוח הזמנים הוארך בשבוע."),
  b("רוב הנתונים במסמך אינם רשמיים. לפני החלטה: לבדוק את דפי Instructor Revenue Share ו-Course Quality Standards באתר Udemy."),

  // ---- 14. open questions
  h("14. שאלות פתוחות"),
  b("אין מגבלת שעות מוגדרת. לוח הזמנים ייקבע אחרי פיילוט של שיעור אחד: מודדים כמה זמן הוא לוקח בפועל."),
  b("איזו כותרת לבחור? להחליט בשלב התיקוף."),

  // ---- sources
  h("מקורות"),
  src("Udemy pricing and revenue (Ruzuku)", "https://www.ruzuku.com/compare/udemy-pricing"),
  src("Udemy subscription revenue share", "https://supatutor.in/udemy-subscription-revenue-share/"),
  src("How to sell on Udemy (Sarah Cordiner)", "https://sarahcordiner.com/should-i-sell-my-high-value-training/"),
  src("Udemy course creation guide 2026", "https://www.learningrevolution.net/create-course-udemy/"),
  src("AI disclosure on Udemy", "https://noverica.com/ai-course-disclosure-udemy/"),
  src("Udemy pricing evolution (Udemy blog)", "https://teach.udemy.com/evolution-of-coupons/"),
  src("Skillshare earnings update 2026 (official)", "https://help.skillshare.com/hc/en-us/articles/41694886825229-Skillshare-Teacher-Earnings-Update-Effective-January-1-2026"),
  src("LinkedIn Learning instructors (official)", "https://business.linkedin.com/learn/instructors"),
  src("Course platforms comparison 2026", "https://www.learningrevolution.net/sell-online-courses/"),
  src("Gumroad fees 2026", "https://www.wearefounders.uk/gumroad-fees-2026-what-sellers-actually-pay-per-sale/"),
  src("Gumroad alternatives (Sellfy)", "https://sellfy.com/blog/best-gumroad-alternatives/"),
  src("Udemy: Military Planning", "https://www.udemy.com/course/military-planning/"),
  src("Udemy: Goal Setting topic", "https://www.udemy.com/topic/goal-setting/?p=2"),
  src("Udemy: Goal Setting the SMART Way", "https://www.udemy.com/course/goal-setting-the-smart-way/"),
  src("Udemy: Master Goal Setting (end state)", "https://www.udemy.com/course/master-goal-setting-and-crush-your-objectives/"),
  src("Udemy 2026 Global Learning & Skills Trends Report", "https://business.udemy.com/2026-global-learning-skills-trends-report/"),
  src("Udemy press release on the 2026 report", "https://about.udemy.com/press-releases/2026-global-learning-skills-trends-report/"),
  src("Effective Delegation for New Managers", "https://www2.ctgoodjobs.hk/Learning/1535299494/udemy/effective-delegation-for-new-managers"),
  src("Delegation training courses list", "https://portfolink.com/blog/delegation-training/"),
  src("Udemy: Creating a WBS (PMP)", "https://www2.ctgoodjobs.hk/Learning/1456043369/udemy/creating-and-using-a-work-breakdown-structure-pmi-pmp"),
  src("Art of Goal Setting, Planning, Execution 2026", "https://www2.ctgoodjobs.hk/Learning/1603523793/udemy/art-of-goal-setting-planning-execution-for-beginners-2026"),
  src("Strategic Business Goal Setting and Planning", "https://www.udemy.com/course/strategic-business-goal-setting-and-planning/"),
  src("Lesson Planning for Teachers", "https://www.udemy.com/course/lesson-planning-for-teachers-steps-to-success"),
  src("Fundamentals of Professional Event Security", "https://www.udemy.com/course/eventsecurityfundamentals/"),
  src("Gallup: global confidence in institutions", "https://news.gallup.com/poll/709445/global-confidence-institutions-20-year-review.aspx"),
  src("Ground News: confidence in US institutions (Gallup 2026)", "https://ground.news/article/confidence-in-us-institutions-mired-near-record-low-gallup_a26f3a"),
  src("HR Daily Advisor: military planning in business", "https://hrdailyadvisor.hci.org/?p=40785"),
  src("Udemy: create your course landing page", "https://teach.udemy.com/?p=17852"),
  src("Course Coach: title and subtitle SEO", "https://course-coach.pages.dev/courses/sell-on-marketplaces/07-title-description-seo/"),
  src("Udemy: Military Leadership", "https://www.udemy.com/course/military-leadership/"),
  src("Udemy: Leadership Bootcamp, military leader", "https://www.udemy.com/course/leadership-bootcamp-how-to-lead-like-a-military-leader/"),
  src("Udemy: Extreme Ownership", "https://www.udemy.com/course/extreme-ownership/"),
  src("OKR Goal Setting 101 listing", "https://www2.ctgoodjobs.hk/Learning/1560742793/udemy/okr-goal-setting-101-achieve-more-goals-in-2026-than-ever!"),
];


// ---------- document ----------

const doc = new Document({
  styles: {
    default: { document: { run: { font: FONT, size: 22 } } },
    paragraphStyles: [
      { id: "Title", name: "Title", basedOn: "Normal", run: { font: FONT, size: 40, bold: true, color: "1F3864" },
        paragraph: { spacing: { before: 0, after: 120 }, keepNext: true } },
      { id: "Heading1", name: "Heading 1", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 30, bold: true, color: "1F3864" },
        paragraph: { spacing: { before: 300, after: 120 }, keepNext: true, outlineLevel: 0 } },
      { id: "Heading2", name: "Heading 2", basedOn: "Normal", next: "Normal", quickFormat: true,
        run: { font: FONT, size: 25, bold: true, color: "2F5496" },
        paragraph: { spacing: { before: 200, after: 80 }, keepNext: true, outlineLevel: 1 } },
    ],
  },
  numbering: {
    config: [
      { reference: "bullets", levels: [
        { level: 0, format: LevelFormat.BULLET, text: "•", alignment: AlignmentType.RIGHT,
          style: { paragraph: { indent: { right: 500, hanging: 300 } } } },
        { level: 1, format: LevelFormat.BULLET, text: "◦", alignment: AlignmentType.RIGHT,
          style: { paragraph: { indent: { right: 1000, hanging: 300 } } } },
      ] },
      { reference: "numbers", levels: [
        { level: 0, format: LevelFormat.DECIMAL, text: "%1.", alignment: AlignmentType.RIGHT,
          style: { paragraph: { indent: { right: 500, hanging: 360 } } } },
      ] },
    ],
  },
  sections: [{
    properties: { page: { margin: { top: 1440, bottom: 1440, left: 1440, right: 1440 } } },
    children,
  }],
});

Packer.toBuffer(doc).then(buf => { fs.writeFileSync(OUT, buf); console.log("written:", OUT); });
