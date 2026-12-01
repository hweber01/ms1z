# Goal-First Planning: Udemy course project

Local project folder on the user's Windows machine: `I:\PROJECTS\DIGITAL COURSES\goal-first-planning`

This repository holds everything for an online course the user is building and plans to sell on Udemy.
Read this file fully before working. It records decisions already made with the user. Do not reopen them unless the user asks.

## How to work with the user

- Answer in Hebrew. Course content (scripts, slides, quizzes) is in English.
- Never use em dashes, in any language or file.
- No corporate jargon (no "leverage", "synergy", "deep dive", "at the end of the day").
- Bullet points over paragraphs. Short and direct. Do not repeat the question back.
- Ask clarifying questions before starting a task. Show a short plan before any big task and wait for approval.
- Confirm before creating a new document. Never delete files. Keep all files and folders visible (no hidden folders).
- Never make up data, statistics or facts. If something is unverified, say so.
- Default formats: documents as .docx, spreadsheets as .xlsx with formulas. File names: YYYY-MM-DD_topic.
- Apply critical thinking. When the user shares a draft, give specific, honest feedback.
- After each task, give a short summary of what was created or changed.

## The course (decided)

- Name of the method: **Goal-First Planning**.
- Working course title: "Goal-First Planning for New Managers". Final title not chosen yet. Candidates (60 characters max): "New Manager Planning: From Assignment to Results", "Goal-First Planning for New Managers".
- Platform: Udemy. Language: English. Audience: new managers and team leads (chosen after niche research). Later niches: project managers, young professionals.
- Format: slides with AI-generated narration. The user does not appear on camera.
- Positioning: category is planning and delegation for new managers. The word "military" is NOT in titles or the method name. The military origin appears only as one credibility line: "built on principles military planners have used for a long time". The user does not want to reveal personal military background.
- Free preview lessons (1.1, 1.2, 2.1) give the "why" and the outcomes, never the method steps.
- Whole product: course videos, workbook with worksheets, templates, one-page summary sheet.
- Business: the course is sold through the user's company, Out of the Box. Payouts go to the company account. US only. The user handles taxes and does not need tax explanations.

## The method

1. **Goal** (מטרה): the end state only, in the simplest words. No time, quality or way of doing it inside the goal. Example: "Everyone who eats is full."
2. **Situation Assessment** (הערכת מצב) has three parts:
   - **Time** (זמן)
   - **Space** (מרחב)
   - **Influencing Factors** (גורמים משפיעים), the military term. Four kinds:
     - **Conditions** (תנאים): expected things outside your control that you plan around. Weather, holidays, traffic. Not something that goes wrong.
     - **Our Resources** (כוחותינו): people, money, equipment, knowledge.
     - **Others Involved** (גורמים אחרים): who is affected or has influence.
     - **What Could Happen** (דפ"א, possible course of action): Most Likely, Most Dangerous, Unlikely. Prepare for most likely, keep a backup for most dangerous, acknowledge unlikely.
3. **Who Does What** (כוחות ומשימות): every task is an action that moves toward the goal ("task in light of the goal"), passes the "so that..." test, and has a named owner. Tasks break into subtasks.
4. **Checkpoint and Plan B** (בקרה): after each task, check if we got closer to the goal. If not, switch to an alternative. Tasks can change, be added or dropped. The goal stays. When the road looks blocked, do not change the goal, widen the search for tasks (example: no money and no food, so get food from a soup kitchen).
5. **Cascading** (גלגול משימות): the task of the commanding level becomes the goal of the level below. Fictional example: venue manager (goal: maximize yearly revenue) gives "run a tournament" to the tournament manager, whose goal it becomes, who gives security to the security manager (goal: a safe environment so the tournament runs without disruption), and so on down to the gate team.

Terminology rule: avoid the word "mission" in the course. Use goal, task, constraint.

Examples used in the course: lunch (warm-up, runs through the course), work cases, a restaurant kitchen on a Saturday night (cascading exercise, section 8), a fictional American football tournament (final exercise, section 9). All examples are fictional. No real venues, teams (no NFL names), or employers.

## Writing rules for scripts

- Narration is read by an AI voice: short sentences, numbers written as words, no abbreviations, no parentheses.
- Neutral instructor voice addressed to "you". No first-person life stories (unless the user decides to clone their own voice).
- One idea per lesson. Video lessons 2 to 8 minutes. Grow value with exercises, not by splitting ideas.
- Exercises vary in type (see the planning document, section 6). Quizzes: multiple choice with the correct answer and a short "why".

## Files

| Path | What it is |
|---|---|
| `2026-11-18_digital-course-platform-recommendation.docx` | Planning document (Hebrew, version 6): method, structure, exercises, niches, positioning, platforms, risks |
| `2026-11-19_course-outline.xlsx` | Full outline: 44 lessons in 9 sections, minutes (estimates), preview flags, status. Summary sheet uses formulas |
| `2026-11-20_section-NN-script.docx` | Review scripts per section (Slide / Narration tables, worksheets, quizzes) |
| `2026-11-20_narration/` | Production files: `lesson-X.Y.txt` narration only, `worksheet-X.Y.txt` |
| `2026-11-30_setup-windows.ps1` | One-time Windows setup: clone to I:\PROJECTS\DIGITAL COURSES\goal-first-planning, install libraries, test build, open VS Code |
| `2026-11-19_lesson-01-script.docx` | Old lesson 1 script, superseded by section 1. Kept, not deleted |
| `source/content/section-NN.json` | Source of truth for each section's lessons |
| `source/build_section.js` | Builds a section's review .docx and narration files from its JSON |
| `source/build_outline.py` | Builds the outline .xlsx |
| `source/build_planning_doc.js` | Builds the planning document (content inline) |
| `source/slides-lesson-1.1/` | Source files of the lesson 1.1 slide deck |

Lesson 1.1 slides are published as a claude.ai Slides artifact: https://claude.ai/artifact/T5UCHpYd8JJUpfK36Xhsoz

### Build commands (run from the repo root)

```
cd source && npm install && cd ..            # once, installs docx
pip install -r source/requirements.txt       # once, installs openpyxl
node source/build_section.js source/content/section-03.json 2026-11-30_section-03-script.docx 2026-11-20_narration
python3 source/build_outline.py 2026-11-19_course-outline.xlsx
```

To add a section: write `source/content/section-NN.json` in the same shape as section-01.json, then build it.
The outline .xlsx formulas need a recalculation (open it in Excel, or LibreOffice) to show values.

## Status (30.11.2026)

- Sections 1 and 2 drafted. Waiting for the user's review before writing section 3.
- Next: section 3 (The Goal), then sections 4 to 9, one section at a time, with a user review after each.
- Open items:
  - Verify Udemy's current policy on AI narration and disclosure before uploading.
  - Lesson 2.2 claims a military mission statement holds both what and why. Based on general knowledge, not verified against a document.
  - Minutes in the outline are estimates. Replace after a pilot recording. Sections 1 and 2 came out longer than estimated (about 10 minutes of narration instead of 7).
  - Final course title and subtitle to be chosen during validation (two LinkedIn posts, with and without military framing).
