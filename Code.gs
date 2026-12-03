// Change module names or days here BEFORE anyone votes
const MODULES = ["Research Methodology","Writing the Dissertation","Communication and Practice","Language Teaching Approaches","Educational Psychology","French","Curriculum Design and Syllabuses","Socio-didactics","Reflective Practice of Teachers"];
const DAYS = ["Wed 6 Jan","Thu 7 Jan","Sat 9 Jan","Sun 10 Jan","Mon 11 Jan","Wed 13 Jan","Thu 14 Jan","Sat 16 Jan","Sun 17 Jan"];

function doGet(e) {
  const file = e && e.parameter && e.parameter.page === "results" ? "Results" : "Vote";
  const page = HtmlService.createTemplateFromFile(file);
  page.setup = JSON.stringify({ modules: MODULES, days: DAYS });
  return page.evaluate().setTitle("Exam Order Vote")
    .addMetaTag("viewport", "width=device-width, initial-scale=1");
}

function getSheet() {
  const book = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = book.getSheetByName("Votes");
  if (!sheet) {
    sheet = book.insertSheet("Votes");
    sheet.appendRow(["Name"].concat(DAYS, ["Time"]));
  }
  return sheet;
}

// Saves one vote. The same name replaces the earlier vote.
function saveVote(name, order) {
  name = String(name).replace(/\s+/g, " ").replace(/^[\s=+\-@']+/, "").trim().slice(0, 60);
  const valid = Array.isArray(order) && order.length === MODULES.length &&
    new Set(order).size === MODULES.length &&
    order.every(m => Number.isInteger(m) && m >= 0 && m < MODULES.length);
  if (!name || !valid) throw new Error("Write your name and choose a different module for every day.");
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getSheet();
    const names = sheet.getDataRange().getValues().map(r => String(r[0]).toLowerCase());
    const found = names.indexOf(name.toLowerCase(), 1);
    const row = [name].concat(order.map(m => MODULES[m]), [new Date()]);
    sheet.getRange(found > 0 ? found + 1 : names.length + 1, 1, 1, row.length).setValues([row]);
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}

// One module per day: the most voters get the day they chose;
// ties go to the timetable closest to everyone's choices
function bestPlan(votes) {
  const n = MODULES.length, memo = new Map();
  const score = DAYS.map((_, day) => MODULES.map((_, m) => votes.reduce(
    (sum, v) => sum + (v[day] === m ? 1e6 : 0) - Math.abs(v.indexOf(m) - day), 0)));
  const solve = (day, used) => {
    if (day === n) return { total: 0, plan: [] };
    if (memo.has(used)) return memo.get(used);
    let best = null;
    for (let m = 0; m < n; m++) {
      if (used & (1 << m)) continue;
      const rest = solve(day + 1, used | (1 << m));
      const total = score[day][m] + rest.total;
      if (!best || total > best.total) best = { total: total, plan: [m].concat(rest.plan) };
    }
    memo.set(used, best);
    return best;
  };
  return solve(0, 0).plan;
}

function getResults() {
  const rows = getSheet().getDataRange().getValues().slice(1);
  const names = [], votes = [];
  rows.forEach(r => {
    const order = DAYS.map((_, d) => MODULES.indexOf(r[d + 1]));
    if (r[0] && order.indexOf(-1) < 0 && new Set(order).size === MODULES.length) {
      names.push(String(r[0]));
      votes.push(order);
    }
  });
  const plan = votes.length ? bestPlan(votes).map((m, day) => ({
    day: DAYS[day], module: MODULES[m],
    chose: votes.filter(v => v[day] === m).length
  })) : [];
  return { names: names, plan: plan };
}
