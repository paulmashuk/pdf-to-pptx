/**
 * Week 1 Pack Generator (AQA Python) — Google Apps Script
 *
 * What it creates (in your Google Drive):
 * 1) A folder: "Y11 Python Rebuild - Week 1"
 *    - /Student Pack
 *       - starter.py
 *       - tasks.md
 *       - HELP - Stuck Routine (Google Doc)
 *       - HELP - Common Errors (Google Doc)
 *       - (optional) PDFs of the two help docs
 *    - /Teacher Pack
 *       - Fix The Program (buggy).py
 *       - Fix The Program - Answers.py
 *       - Teacher Notes (Google Doc)
 *    - /Assessment
 *       - Skills Ladder Tracker (Google Form)  -> responses go to a Google Sheet
 *
 * Notes:
 * - Uses only standard, publicly available Apps Script services: DriveApp, DocumentApp, FormApp, SpreadsheetApp.
 * - Run: createWeek1Pack()
 * - Optional: set PARENT_FOLDER_ID to put the pack somewhere specific.
 */

const CONFIG = {
  PACK_NAME: "Y11 Python Rebuild - Week 1",
  // Put a Drive folder ID here if you want the pack created inside it; leave "" to create in My Drive root.
  PARENT_FOLDER_ID: "",
  INCLUDE_PDF_EXPORTS: true, // creates PDF copies of the help docs in Student Pack
};

function createWeek1Pack() {
  const parent = CONFIG.PARENT_FOLDER_ID
    ? DriveApp.getFolderById(CONFIG.PARENT_FOLDER_ID)
    : DriveApp.getRootFolder();

  // Create main folder (avoid duplicates by timestamp if needed)
  const mainFolder = parent.createFolder(`${CONFIG.PACK_NAME} (${_timestamp_()})`);

  // Subfolders
  const studentFolder = mainFolder.createFolder("Student Pack");
  const teacherFolder = mainFolder.createFolder("Teacher Pack");
  const assessFolder = mainFolder.createFolder("Assessment");

  // ========== STUDENT FILES ==========
  const starterPy = _buildStarterQuizEnginePy_();
  const tasksMd = _buildTasksMd_();
  const helpStuckDocId = _createHelpStuckRoutineDoc_(studentFolder);
  const helpErrorsDocId = _createHelpCommonErrorsDoc_(studentFolder);

  studentFolder.createFile("starter.py", starterPy, MimeType.PLAIN_TEXT);
  studentFolder.createFile("tasks.md", tasksMd, MimeType.PLAIN_TEXT);

  if (CONFIG.INCLUDE_PDF_EXPORTS) {
    _exportDocToPdfInFolder_(helpStuckDocId, studentFolder, "HELP - Stuck Routine.pdf");
    _exportDocToPdfInFolder_(helpErrorsDocId, studentFolder, "HELP - Common Errors.pdf");
  }

  // ========== TEACHER FILES ==========
  const buggyPy = _buildBugFixProgramPy_();
  const answersPy = _buildBugFixProgramAnswersPy_();

  teacherFolder.createFile("Fix The Program (buggy).py", buggyPy, MimeType.PLAIN_TEXT);
  teacherFolder.createFile("Fix The Program - Answers.py", answersPy, MimeType.PLAIN_TEXT);

  _createTeacherNotesDoc_(teacherFolder);

  // ========== SKILLS LADDER FORM + RESPONSE SHEET ==========
  const { formId, sheetId } = _createSkillsLadderFormAndSheet_(assessFolder);

  // ========== SUMMARY DOC ==========
  _createSummaryDoc_(mainFolder, {
    mainFolderId: mainFolder.getId(),
    studentFolderId: studentFolder.getId(),
    teacherFolderId: teacherFolder.getId(),
    assessFolderId: assessFolder.getId(),
    helpStuckDocId,
    helpErrorsDocId,
    skillsFormId: formId,
    skillsSheetId: sheetId,
  });

  Logger.log("Created Week 1 pack folder:");
  Logger.log(mainFolder.getUrl());
  Logger.log("Skills Ladder Form:");
  Logger.log(FormApp.openById(formId).getPublishedUrl());
  Logger.log("Skills Ladder Responses Sheet:");
  Logger.log(SpreadsheetApp.openById(sheetId).getUrl());
}

/* =========================
 *  Skills Ladder (Google Form + linked Sheet)
 * ========================= */

function _createSkillsLadderFormAndSheet_(assessFolder) {
  const form = FormApp.create("Y11 Python Rebuild - Skills Ladder Tracker (Week 1–4)");

  // Basic form settings
  form.setDescription(
    "Tick what you can do confidently. Submit updates as you improve.\n" +
    "Tip: Use the same name every time so your progress is easy to track."
  );
  form.setCollectEmail(true);
  form.setLimitOneResponsePerUser(false);
  form.setShowLinkToRespondAgain(true);

  // Name + class (helps you track in Sheets)
  form.addTextItem()
    .setTitle("Full name")
    .setRequired(true);

  form.addTextItem()
    .setTitle("Class / Group")
    .setHelpText("Example: 11CS1")
    .setRequired(true);

  form.addListItem()
    .setTitle("Week")
    .setChoiceValues(["Week 1", "Week 2", "Week 3", "Week 4"])
    .setRequired(true);

  // Skills ladder as checkboxes
  const skills = [
    "1. I can run a file in Spyder (F5) and see the output",
    "2. I can predict output for short code (trace / dry run)",
    "3. I can fix syntax errors (missing brackets, quotes, colons, indentation)",
    "4. I can fix logic errors using print-tracing",
    "5. I can write an if / elif / else that works",
    "6. I can write a for loop that repeats a known number of times",
    "7. I can write a while loop with input validation",
    "8. I can use a list (add items, access items, loop through items)",
    "9. I can write and call a simple function",
    "10. I can combine these to build a small program"
  ];

  form.addCheckboxItem()
    .setTitle("Skills ladder (tick what you can do confidently)")
    .setChoiceValues(skills)
    .setRequired(false);

  // Confidence + reflection (1 sentence)
  form.addLinearScaleItem()
    .setTitle("How confident do you feel about Python today?")
    .setBounds(1, 5)
    .setLabels("Not confident", "Very confident")
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle("One thing I did well today (1 sentence)")
    .setRequired(true);

  form.addParagraphTextItem()
    .setTitle("One thing I will improve next lesson (1 sentence)")
    .setRequired(true);

  // Create response destination sheet and move both into assess folder
  const ss = SpreadsheetApp.create("Y11 Python Rebuild - Skills Ladder Responses");
  form.setDestination(FormApp.DestinationType.SPREADSHEET, ss.getId());

  const formFile = DriveApp.getFileById(form.getId());
  const sheetFile = DriveApp.getFileById(ss.getId());

  assessFolder.addFile(formFile);
  assessFolder.addFile(sheetFile);

  // Remove from root to keep Drive tidy
  DriveApp.getRootFolder().removeFile(formFile);
  DriveApp.getRootFolder().removeFile(sheetFile);

  return { formId: form.getId(), sheetId: ss.getId() };
}

/* =========================
 * Student starter + tasks
 * ========================= */

function _buildStarterQuizEnginePy_() {
  return [
    "# Quiz Engine v1 (AQA Python - Y11 Rebuild Week 1)",
    "# Your job: run it, then complete the tasks in tasks.md",
    "",
    "def ask_question(question, correct_answer):",
    "    \"\"\"Asks one question and returns 1 for correct, 0 for incorrect.\"\"\"",
    "    user_answer = input(question + \" \" ).strip().lower()",
    "    correct = correct_answer.strip().lower()",
    "    if user_answer == correct:",
    "        print(\"✅ Correct!\")",
    "        return 1",
    "    else:",
    "        print(\"❌ Not quite. Correct answer was:\", correct_answer)",
    "        return 0",
    "",
    "def main():",
    "    print(\"=\" * 40)",
    "    print(\"WELCOME TO THE QUIZ ENGINE v1\")",
    "    print(\"=\" * 40)",
    "",
    "    name = input(\"What is your name? \" ).strip()",
    "    if name == \"\":",
    "        name = \"Player\"",
    "",
    "    print(f\"Hi {name}! Answer the questions.\")",
    "    print()",
    "",
    "    score = 0",
    "    total = 5",
    "",
    "    # Q1 (string)",
    "    score += ask_question(\"Q1) What does CPU stand for?\", \"central processing unit\")",
    "",
    "    # Q2 (number) - accept numeric input",
    "    ans2 = input(\"Q2) What is 7 + 8? \" ).strip()",
    "    if ans2 == \"15\":",
    "        print(\"✅ Correct!\")",
    "        score += 1",
    "    else:",
    "        print(\"❌ Not quite. Correct answer was: 15\")",
    "",
    "    # Q3 (boolean-ish) - yes/no",
    "    score += ask_question(\"Q3) Is Python an interpreted language? (yes/no)\", \"yes\")",
    "",
    "    # Q4 (selection) - one letter",
    "    print(\"Q4) Which is a valid Python variable name?\")",
    "    print(\"A) 2cats\")",
    "    print(\"B) cats_2\")",
    "    print(\"C) cats-2\")",
    "    ans4 = input(\"Your answer (A/B/C): \" ).strip().upper()",
    "    if ans4 == \"B\":",
    "        print(\"✅ Correct!\")",
    "        score += 1",
    "    else:",
    "        print(\"❌ Not quite. Correct answer was: B\")",
    "",
    "    # Q5 (string) - key term",
    "    score += ask_question(\"Q5) What keyword starts a function in Python?\", \"def\")",
    "",
    "    print()",
    "    print(\"=\" * 40)",
    "    print(f\"FINAL SCORE: {score} / {total}\")",
    "    print(\"=\" * 40)",
    "",
    "    # Simple feedback",
    "    if score == total:",
    "        print(\"🔥 Perfect! Boss level time.\")",
    "    elif score >= 3:",
    "        print(\"👍 Good work — now improve one thing.\")",
    "    else:",
    "        print(\"✅ You’ve started. Next step: small edits + debugging.\")",
    "",
    "",
    "if __name__ == \"__main__\":",
    "    main()",
    ""
  ].join("\n");
}

function _buildTasksMd_() {
  return [
    "# Week 1 — Quiz Engine v1 (Tasks)",
    "",
    "## Rules",
    "- **No blank page**: start from `starter.py` and edit it.",
    "- Save your work as: `quiz_<yourname>.py`",
    "- After each change: **Run (F5)**.",
    "",
    "## Core tasks (do these first)",
    "### 1) Make a title banner (easy win)",
    "- Change the welcome message so it includes your name (or class).",
    "",
    "### 2) Improve Q2 (number question)",
    "- If the user types spaces, it should still work.",
    "- Stretch: allow answers like `\"15\"` only (keep it simple).",
    "",
    "### 3) Add a new question (Q6)",
    "- Add **one** more question using `ask_question(...)`.",
    "- It must be something from **AQA CS** (e.g., RAM, ROM, OS, protocols, data types).",
    "",
    "### 4) Add a score message",
    "- If score is 0–2: print an encouraging message.",
    "- If score is 3–4: print a ‘good’ message.",
    "- If score is 5–6: print a ‘great’ message.",
    "",
    "### 5) Add two comments",
    "- Add **2 comments** explaining what two key parts of the program do.",
    "",
    "## Support tasks (if you get stuck)",
    "- Add `print()` statements to show what the variables contain.",
    "- Check indentation carefully under `if` and `def` blocks.",
    "",
    "## Boss level (only if you finish)",
    "- Make Q4 accept answers like `b` or `B`.",
    "- Add a ‘play again’ option (yes/no) using a `while` loop.",
    "",
    "## Submission (Google Classroom)",
    "- Submit your **.py file** and a **screenshot of final output**.",
    "- Reflection: write **one sentence**: *What did you fix or improve today?*",
    ""
  ].join("\n");
}

/* =========================
 * Student help docs (Google Docs)
 * ========================= */

function _createHelpStuckRoutineDoc_(studentFolder) {
  const doc = DocumentApp.create("HELP - Stuck Routine");
  const body = doc.getBody();

  body.appendParagraph("HELP - Stuck Routine (Python in Spyder)").setHeading(DocumentApp.ParagraphHeading.HEADING1);

  body.appendParagraph("When you are stuck, follow this routine in order.").setHeading(DocumentApp.ParagraphHeading.HEADING2);

  body.appendParagraph("STOP–RUN–READ–POINT").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("STOP changing random things.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("RUN the program again (F5).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("READ the error: focus on the line number and the message.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("POINT to the line in your code and say what that line is trying to do.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("If there is NO error but the output is wrong:").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Add a `print()` to check what a variable contains.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Trace the code with a table (variable values each step).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Check your IF condition: is it really true/false when you think it is?")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("Quick Spyder tips").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendListItem("Use the **IPython Console** to see outputs and errors.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Use **Variable Explorer** to see variable values (after running).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Save often: File → Save (Ctrl+S).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  doc.saveAndClose();

  const file = DriveApp.getFileById(doc.getId());
  studentFolder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);

  return doc.getId();
}

function _createHelpCommonErrorsDoc_(studentFolder) {
  const doc = DocumentApp.create("HELP - Common Errors (Python)");
  const body = doc.getBody();

  body.appendParagraph("HELP - Common Errors (Python)").setHeading(DocumentApp.ParagraphHeading.HEADING1);
  body.appendParagraph("These are the errors you will see most often. Learn to recognise them fast.").setHeading(DocumentApp.ParagraphHeading.HEADING2);

  body.appendParagraph("1) IndentationError").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Cause: code inside `if`, `for`, `while`, `def` not lined up properly.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Fix: make sure everything in the block is indented the same amount (usually 4 spaces).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("2) SyntaxError").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Cause: missing `:` after if/for/while/def, missing bracket/quote, typo.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Fix: check the line shown and also the line above it.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("3) NameError").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Cause: variable name not defined (spelling mismatch).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Fix: check spelling and capital letters. Python is case-sensitive.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("4) TypeError").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Cause: mixing types (e.g., adding a number to a string).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Fix: use `int(...)` for numbers, `str(...)` for text.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("5) ValueError").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Cause: `int(\"abc\")` can’t turn letters into a number.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Fix: validate input before converting (check `.isdigit()` first).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("6) Logic errors (no crash, wrong output)").setHeading(DocumentApp.ParagraphHeading.HEADING3);
  body.appendListItem("Cause: your code runs but your condition/calculation is wrong.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Fix: print variables, trace step-by-step, test with simple inputs.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  doc.saveAndClose();

  const file = DriveApp.getFileById(doc.getId());
  studentFolder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);

  return doc.getId();
}

function _exportDocToPdfInFolder_(docId, folder, pdfName) {
  const docFile = DriveApp.getFileById(docId);
  const pdfBlob = docFile.getBlob().getAs(MimeType.PDF).setName(pdfName);
  folder.createFile(pdfBlob);
}

/* =========================
 * Teacher bug-fix program
 * ========================= */

function _buildBugFixProgramPy_() {
  // Intentionally buggy in multiple small ways (syntax + logic). Keep it solvable in ~20–30 mins.
  return [
    "# Fix The Program (BUGGY) — Week 1",
    "# Goal: get it running and make the score correct.",
    "",
    "print(\"Welcome to Bug Hunt!\")",
    "name = input(\"Name: \" )",
    "",
    "score = 0",
    "",
    "# BUG 1: missing colon",
    "if name == \"\"",
    "    name = \"Player\"",
    "",
    "print(\"Hi\" + name)",
    "",
    "# BUG 2: wrong operator / comparison",
    "answer1 = input(\"Q1) What is 5 + 5? \" )",
    "if answer1 = \"10\":",
    "    print(\"Correct\")",
    "    score = score + 1",
    "else:",
    "    print(\"Wrong\")",
    "",
    "# BUG 3: case sensitivity not handled",
    "answer2 = input(\"Q2) CPU stands for? \" )",
    "if answer2 == \"Central Processing Unit\":",
    "    print(\"Correct\")",
    "    score = score + 1",
    "else:",
    "    print(\"Wrong\")",
    "",
    "# BUG 4: indentation error",
    "answer3 = input(\"Q3) Is Python interpreted? (yes/no) \" )",
    "if answer3 == \"yes\":",
    "print(\"Correct\")",
    "score = score + 1",
    "",
    "# BUG 5: wrong total",
    "total = 4",
    "",
    "# BUG 6: string + number issue",
    "print(\"Final score: \" + score + \"/\" + total)",
    ""
  ].join("\n");
}

function _buildBugFixProgramAnswersPy_() {
  // One clean corrected version (teacher answers).
  return [
    "# Fix The Program — ANSWERS (Week 1)",
    "",
    "print(\"Welcome to Bug Hunt!\")",
    "name = input(\"Name: \" ).strip()",
    "",
    "score = 0",
    "",
    "if name == \"\":",
    "    name = \"Player\"",
    "",
    "print(\"Hi \" + name)",
    "",
    "answer1 = input(\"Q1) What is 5 + 5? \" ).strip()",
    "if answer1 == \"10\":",
    "    print(\"Correct\")",
    "    score = score + 1",
    "else:",
    "    print(\"Wrong\")",
    "",
    "answer2 = input(\"Q2) CPU stands for? \" ).strip().lower()",
    "if answer2 == \"central processing unit\":",
    "    print(\"Correct\")",
    "    score = score + 1",
    "else:",
    "    print(\"Wrong\")",
    "",
    "answer3 = input(\"Q3) Is Python interpreted? (yes/no) \" ).strip().lower()",
    "if answer3 == \"yes\":",
    "    print(\"Correct\")",
    "    score = score + 1",
    "else:",
    "    print(\"Wrong\")",
    "",
    "total = 3",
    "",
    "print(\"Final score: \" + str(score) + \"/\" + str(total))",
    ""
  ].join("\n");
}

function _createTeacherNotesDoc_(teacherFolder) {
  const doc = DocumentApp.create("Teacher Notes - Week 1");
  const body = doc.getBody();

  body.appendParagraph("Teacher Notes — Week 1 (Y11 Python Rebuild)").setHeading(DocumentApp.ParagraphHeading.HEADING1);

  body.appendParagraph("55-minute lesson: Fix The Program (bug hunt)").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendListItem("Starter (5 mins): students run the buggy file and screenshot the first error.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Model (5 mins): demonstrate STOP–RUN–READ–POINT on the first error.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Pairs (20 mins): Driver/Navigator roles. Switch every 4 mins.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Solo checkpoint (10 mins): each student fixes at least 2 bugs in their own copy.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Exit ticket (5 mins): ‘What was the bug? How did you fix it?’ (1 sentence).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("110-minute lesson: Quiz Engine v1 build").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendListItem("Retrieval (10 mins): 5-question Google Form (optional) OR predict output mini-task.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Build (35 mins): students complete tasks 1–4 from tasks.md.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Debug time (15 mins): deliberate ‘mistake cards’ (missing colon, indentation, type).")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Boss level (20 mins): play again loop OR make Q4 accept b/B.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("Submit (10 mins): .py + screenshot + 1-sentence reflection.")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  body.appendParagraph("Marking suggestion (10 points)").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendListItem("4 = completed core tasks")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("3 = code runs + correct output")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("2 = comments + sensible variable names")
    .setGlyphType(DocumentApp.GlyphType.BULLET);
  body.appendListItem("1 = reflection sentence")
    .setGlyphType(DocumentApp.GlyphType.BULLET);

  doc.saveAndClose();

  const file = DriveApp.getFileById(doc.getId());
  teacherFolder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);
}

/* =========================
 * Summary doc
 * ========================= */

function _createSummaryDoc_(mainFolder, ids) {
  const doc = DocumentApp.create("README - Week 1 Pack Links");
  const body = doc.getBody();

  body.appendParagraph("Week 1 Pack — Links").setHeading(DocumentApp.ParagraphHeading.HEADING1);

  body.appendParagraph("Main folder:").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(DriveApp.getFolderById(ids.mainFolderId).getUrl());

  body.appendParagraph("Student Pack:").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(DriveApp.getFolderById(ids.studentFolderId).getUrl());

  body.appendParagraph("Teacher Pack:").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(DriveApp.getFolderById(ids.teacherFolderId).getUrl());

  body.appendParagraph("Assessment:").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(DriveApp.getFolderById(ids.assessFolderId).getUrl());

  body.appendParagraph("Skills Ladder Form (share with students):").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(FormApp.openById(ids.skillsFormId).getPublishedUrl());

  body.appendParagraph("Skills Ladder Responses Sheet (for you):").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph(SpreadsheetApp.openById(ids.skillsSheetId).getUrl());

  body.appendParagraph("Help docs (Docs):").setHeading(DocumentApp.ParagraphHeading.HEADING2);
  body.appendParagraph("Stuck routine: " + DocumentApp.openById(ids.helpStuckDocId).getUrl());
  body.appendParagraph("Common errors: " + DocumentApp.openById(ids.helpErrorsDocId).getUrl());

  doc.saveAndClose();

  const file = DriveApp.getFileById(doc.getId());
  mainFolder.addFile(file);
  DriveApp.getRootFolder().removeFile(file);
}

/* =========================
 * Utils
 * ========================= */

function _timestamp_() {
  const d = new Date();
  const pad = (n) => (n < 10 ? "0" + n : "" + n);
  return (
    d.getFullYear() +
    "-" + pad(d.getMonth() + 1) +
    "-" + pad(d.getDate()) +
    " " + pad(d.getHours()) +
    "." + pad(d.getMinutes())
  );
}
