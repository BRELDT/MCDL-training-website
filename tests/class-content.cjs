const vm = require("node:vm"),
  fs = require("node:fs"),
  assert = require("node:assert/strict");
class Sheet {
  constructor() {
    this.rows = [];
  }
  getLastRow() {
    return this.rows.length;
  }
  getLastColumn() {
    return Math.max(0, ...this.rows.map((r) => r.length));
  }
  appendRow(row) {
    this.rows.push(Array.from(row));
  }
  getRange(r, c, h = 1, w = 1) {
    const rows = this.rows;
    return {
      getValues: () =>
        Array.from({ length: h }, (_, i) =>
          Array.from(
            { length: w },
            (_, j) => rows[r - 1 + i]?.[c - 1 + j] ?? "",
          ),
        ),
      getFormulas: () => [Array(w).fill("")],
      setValues(data) {
        data.forEach((row, i) =>
          row.forEach((v, j) => {
            (rows[r - 1 + i] ??= [])[c - 1 + j] = v;
          }),
        );
      },
      setValue(v) {
        this.setValues([[v]]);
      },
    };
  }
}
const sheets = {},
  book = {
    getSheetByName: (n) => sheets[n],
    insertSheet: (n) => (sheets[n] = new Sheet()),
  };
let emails = 0;
const ctx = vm.createContext({
  SpreadsheetApp: { openById: () => book, flush() {} },
  MailApp: {
    sendEmail() {
      emails++;
    },
  },
  Utilities: { getUuid: () => require("node:crypto").randomUUID() },
  LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
  ContentService: {
    MimeType: { JSON: "json" },
    createTextOutput: (s) => ({ setMimeType: () => JSON.parse(s) }),
  },
});
vm.runInContext(
  fs.readFileSync(require("node:path").join(__dirname, "..", "app.js"), "utf8"),
  ctx,
);
const post = (action, p = {}) =>
  ctx.doPost({ postData: { contents: JSON.stringify({ action, ...p }) } });
const get = (action, p = {}) => ctx.doGet({ parameter: { action, ...p } });
function ok(result) {
  assert.equal(result.ok, true, result.error);
  return result;
}
const user = "city-fixture",
  cid = "fixture-course";
function setup() {
  ok(get("setupSheets"));
  ok(post("saveClass", { id: cid, title: "Fixture course" }));
  ok(
    post("saveModule", {
      id: "1",
      classId: cid,
      title: "Fixture video",
      youtubeId: "-qXt8htJ9h4",
    }),
  );
  for (let i = 1; i <= 5; i++)
    ok(
      post("saveTestQuestion", {
        id: "q" + i,
        classId: cid,
        question: "Fixture question " + i,
        optionA: "Yes",
        optionB: "No",
        correctIndex: 0,
        sortOrder: i,
      }),
    );
  ok(
    post("addStudent", {
      username: user,
      password: "fixture",
      classes: [cid, "hazmat", "class-a-b"],
    }),
  );
  sheets.Admins.appendRow(["fixture-admin", "fixture"]);
}
setup();
const snapshot = () =>
  JSON.stringify([
    sheets.Progress.rows,
    sheets.Status.rows,
    sheets.TestResults.rows,
    sheets.StudentClasses.rows,
  ]);
{
  const student = { username: user, classId: cid },
    key = { classId: cid, originalClassId: cid };
  const before = snapshot(),
    defaults = () =>
      JSON.stringify([
        get("listModules", { classId: "class-a-b" }),
        get("listTestQuestions", { classId: "class-a-b" }),
      ]);
  const other = defaults();
  ok(
    post("saveModule", {
      ...key,
      id: "1",
      title: "Updated fixture",
      youtubeId: "-qXt8htJ9h4",
    }),
  );
  ok(
    post("saveTestQuestion", {
      ...key,
      id: "q1",
      question: "Updated fixture",
      optionA: "Yes",
      optionB: "No",
    }),
  );
  for (const [action, id] of [
    ["deactivateModule", "1"],
    ["deactivateTestQuestion", "q1"],
  ]) {
    assert.equal(post(action, { id }).ok, false);
    ok(post(action, { id, classId: cid }));
  }
  assert.equal(
    post("saveModule", { id: "1", classId: "class-a-b", originalClassId: cid })
      .ok,
    false,
  );
  assert.equal(post("saveModule", { id: "1", classId: cid }).ok, false);
  assert.equal(defaults(), other);
  ok(get("setupSheets"));
  assert.equal(defaults(), other);
  assert.equal(snapshot(), before);
  const m = {
    ...key,
    id: "1",
    title: "Updated fixture",
    youtubeId: "-qXt8htJ9h4",
    active: true,
  };
  ok(post("saveModule", m));
  const row = sheets.Modules.rows.find((r) => r[1] === cid);
  sheets.Modules.appendRow(row);
  assert.equal(post("saveModule", m).ok, false);
  assert.equal(post("deactivateModule", { classId: cid, id: "1" }).ok, false);
  sheets.Modules.rows.pop();
  assert.equal(
    ok(get("getStudentDashboard", { username: user })).classes.length,
    3,
  );
  assert.equal(
    get("getStatus", { username: user, classId: "tanker" }).ok,
    false,
  );
  assert.equal(
    post("logTest", { ...student, complete: true, score: 100 }).ok,
    false,
  );
  assert.equal(
    post("logTest", {
      username: user,
      classId: "hazmat",
      complete: true,
      score: 100,
    }).ok,
    false,
  );
  ok(post("logModule", { ...student, moduleId: "1" }));
  assert.equal(ok(get("getStatus", student)).modules[0].complete, true);
  assert.equal(
    ok(get("getStatus", { ...student, classId: "class-a-b" })).modules[0]
      .complete,
    false,
  );
  for (const score of [79, 80])
    assert.equal(
      ok(post("logTest", { ...student, complete: true, score })).testPassed,
      score >= 80,
    );
  const beforeArchive = snapshot();
  for (let i = 1; i <= 5; i++)
    ok(post("deactivateTestQuestion", { classId: cid, id: "q" + i }));
  assert.equal(ok(get("getStatus", student)).hasTestQuestions, false);
  assert.equal(
    post("logTest", { ...student, complete: true, score: 100 }).ok,
    false,
  );
  ok(post("deactivateModule", { classId: cid, id: "1" }));
  assert.equal(snapshot(), beforeArchive);
  assert.equal(defaults(), other);
  assert.equal(emails, 2);
  // A different class owns ID 1. Seed the missing default record once.
  sheets.Modules.rows = sheets.Modules.rows.filter(
    (r) => !(r[1] === "class-a-b" && String(r[0]) === "1"),
  );
  ok(get("setupSheets"));
  ok(get("setupSheets"));
  assert.equal(get("listModules", { classId: "class-a-b" }).modules.length, 4);
  console.log(
    "PASS scoped edits, deactivation, ambiguous and stale identities, seeding, assignments, history, empty curriculum and 79/80 boundaries",
  );
}
