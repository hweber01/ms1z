# הפעלת הפרויקט על המחשב שלך

## פעם אחת

במחשב Windows אפשר להריץ את הסקריפט `2026-11-30_setup-windows.ps1`, שעושה את כל השלבים לבד. הפרויקט יותקן בתיקייה `I:\PROJECTS\DIGITAL COURSES\goal-first-planning`. ההוראות הידניות למטה הן חלופה.

1. מורידים את הריפו מ-GitHub:
   ```
   git clone https://github.com/hweber01/ms1z.git
   cd ms1z
   git checkout claude/modest-fermi-gvw5vb
   ```
2. מתקינים את הספריות שהסקריפטים צריכים:
   ```
   cd source
   npm install
   cd ..
   pip install -r source/requirements.txt
   ```
3. פותחים את התיקייה `ms1z` ב-VS Code ומפעילים את Claude Code.

## בכל שיחה חדשה

- Claude Code קורא אוטומטית את הקובץ `CLAUDE.md`. בו נמצאות כל ההחלטות: השיטה, המונחים, קהל היעד, כללי הכתיבה ומה הבא בתור.
- מומלץ לפתוח שיחה חדשה לכל פרק. למשל: "תכתוב את פרק 3".
- אחרי כל פרק, כדאי לבקש מ-Claude לעדכן את סעיף ה-Status בקובץ `CLAUDE.md`.

## הערות

- את הקבצים פותחים ישירות ב-Word וב-Excel מהתיקייה.
- הנוסחאות בקובץ מבנה הקורס (`2026-11-19_course-outline.xlsx`) מתעדכנות כשפותחים אותו ב-Excel.
- ההתקנה יוצרת תיקייה `source/node_modules`. לא צריך להעלות אותה ל-GitHub.
- המצגת של שיעור 1.1 נשארת בקישור ב-claude.ai. קובצי המקור שלה נמצאים בתיקייה `source/slides-lesson-1.1`.
