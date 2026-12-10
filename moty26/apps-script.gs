/**
 * MOTY 26 · The preliminary round · Google Apps Script
 *
 * Paste this whole file into Extensions > Apps Script of a NEW Google Sheet
 * (not the MOTY 25 one), then deploy it as a web app. Steps are in SETUP.md.
 *
 * Sheets it keeps:
 *   Votes    one row per voter (re-sending from the same browser replaces the row)
 *   Results  points per meme, ranked; the top 32 are marked. Rebuilt on every vote.
 *
 * Menu "MOTY 26" in the sheet: Close voting / Reopen voting / Rebuild results.
 */

// Same ids and names as the page, in the same order. Don't edit one without the other.
const MEMES = [["beer-keys","Beer keys"],["autism-con","Autism-con"],["oops-sorry","Oops sorry"],["gar-licked-bread","Gar licked bread"],["bands-that-suck","Bands that suck"],["zen-garden","Zen garden"],["wmd","WMD"],["british-dudes","British dudes"],["2","\"2\""],["lemme-get-uhhhhh","Lemme get uhhhhh"],["art","Art"],["nuclear-family","Nuclear family"],["the-gun-gromit","The gun Gromit"],["it-s-complicated","It's complicated"],["no-crisps","No crisps"],["pro-life-chuck","Pro-life Chuck"],["partners","Partners"],["efficiency","Efficiency"],["sheepdog","Sheepdog"],["chemosynthetic-life","Chemosynthetic life"],["basswood-tree","Basswood tree"],["test-of-strength","Test of strength"],["multiple-causes","Multiple causes"],["hantavirus-cycle","Hantavirus cycle"],["stuart-executed","Stuart executed"],["my-canvas","My canvas"],["sergeant-pecker","Sergeant Pecker"],["kneel-for-the-cross","Kneel for the Cross"],["postal-service","Postal service"],["hyperlink-puppy","Hyperlink puppy"],["bosnian","Bosnian"],["i-ain-t-exactly","I ain't exactly"],["balkan-uncle-summer","Balkan uncle summer"],["prevent-a-recession","Prevent a recession"],["screw-stripping-machine","Screw-stripping machine"],["about-to-vacuum","About to vacuum"],["trump-recursion","Trump recursion"],["silence-ai-overview","Silence, AI Overview"],["kermit-s-spell","Kermit's spell"],["offside","Offside"],["chess-meta","Chess meta"],["oregon-trail","Oregon Trail"],["data-center","Data center"],["thames-water","Thames Water"],["offensive-boy","Offensive boy"],["warhammer-figure","Warhammer figure"],["daddy-s-heroin","Daddy's heroin"],["cheerleader","Cheerleader"],["master-and-commander","Master and Commander"],["larp","Larp"],["liver-success","Liver success"],["unpleasant-gradient","Unpleasant gradient"],["we-re-not-ready","We're not ready"],["opposite-of-ai","Opposite of AI"],["the-rory-stewart","The Rory Stewart"],["blind-spot","Blind spot"],["pen-machine","Pen machine"]];
const QUALIFY = 32;
const FIXED = ["Voter", "First sent", "Last sent"];

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}
function isOpen_() {
  return PropertiesService.getScriptProperties().getProperty("CLOSED") !== "1";
}

function votesSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName("Votes");
  if (!sh) {
    sh = ss.insertSheet("Votes", 0);
    sh.getRange(1, 1, 1, FIXED.length + MEMES.length)
      .setValues([FIXED.concat(MEMES.map(m => m[1]))]).setFontWeight("bold");
    sh.setFrozenRows(1);
    sh.setFrozenColumns(1);
  }
  return sh;
}

// The page asks this on load to know whether the round is still open.
function doGet() {
  return json_({ open: isOpen_() });
}

// The page sends {voter, scores: {memeId: 0..3, ...}} with every meme rated.
function doPost(e) {
  if (!isOpen_()) return json_({ ok: false, reason: "closed" });
  let data;
  try { data = JSON.parse(e.postData.contents); } catch (err) { return json_({ ok: false, reason: "bad" }); }
  const voter = String(data && data.voter || "").slice(0, 64);
  const scores = data && data.scores;
  if (!/^[a-z0-9-]{8,64}$/.test(voter) || !scores || typeof scores !== "object") return json_({ ok: false, reason: "bad" });
  const row = [];
  for (const [id] of MEMES) {
    const v = scores[id];
    if (![0, 1, 2, 3].includes(v)) return json_({ ok: false, reason: "incomplete" });
    row.push(v);
  }

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = votesSheet_();
    const now = new Date();
    const last = sh.getLastRow();
    const ids = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => r[0]) : [];
    const i = ids.indexOf(voter);
    if (i >= 0) {
      const r = i + 2;
      sh.getRange(r, 3).setValue(now);
      sh.getRange(r, FIXED.length + 1, 1, row.length).setValues([row]);
    } else {
      sh.appendRow([voter, now, now].concat(row));
    }
    tally_();
  } finally {
    lock.releaseLock();
  }
  return json_({ ok: true });
}

// Rebuilds the Results sheet from Votes: rank, meme, points, average, count of each rating.
function tally_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sh = votesSheet_();
  const last = sh.getLastRow();
  const rows = last > 1 ? sh.getRange(2, FIXED.length + 1, last - 1, MEMES.length).getValues() : [];
  const res = MEMES.map(([, name], j) => {
    const c = [0, 0, 0, 0];
    let pts = 0;
    rows.forEach(r => { const v = Number(r[j]); if (v >= 0 && v <= 3) { c[v]++; pts += v; } });
    return { name, pts, avg: rows.length ? pts / rows.length : 0, c };
  });
  // Most points first; ties broken by more Excellent, then more Good, then fewer Shit.
  res.sort((a, b) => b.pts - a.pts || b.c[3] - a.c[3] || b.c[2] - a.c[2] || a.c[0] - b.c[0]);

  let out = ss.getSheetByName("Results");
  if (!out) out = ss.insertSheet("Results");
  out.clear();
  const head = ["Rank", "Meme", "Points", "Average", "Excellent meme (3)", "Good meme (2)", "Ok (1)", "Shit (0)", "Through?"];
  const tie = res.length > QUALIFY && res[QUALIFY - 1].pts === res[QUALIFY].pts ? res[QUALIFY].pts : null;
  const body = res.map((m, i) => [i + 1, m.name, m.pts, Math.round(m.avg * 100) / 100, m.c[3], m.c[2], m.c[1], m.c[0],
    (i < QUALIFY ? "Yes" : "No") + (m.pts === tie ? " (tied on points at the cut, check)" : "")]);
  out.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight("bold");
  out.getRange(2, 1, 1, 2).setValues([["", `${rows.length} voter${rows.length === 1 ? "" : "s"}`]]).setFontStyle("italic");
  if (body.length) out.getRange(3, 1, body.length, head.length).setValues(body);
  out.getRange(3, 1, Math.min(QUALIFY, body.length), head.length).setBackground("#fff3c4");
  out.setFrozenRows(2);
}

function closeVoting() {
  PropertiesService.getScriptProperties().setProperty("CLOSED", "1");
  tally_();
  SpreadsheetApp.getUi().alert("The preliminary round is closed. The page now shows it as closed and refuses new ratings.");
}
function reopenVoting() {
  PropertiesService.getScriptProperties().deleteProperty("CLOSED");
  SpreadsheetApp.getUi().alert("Voting is open again.");
}
function rebuildResults() { tally_(); }

function onOpen() {
  SpreadsheetApp.getUi().createMenu("MOTY 26")
    .addItem("Close voting", "closeVoting")
    .addItem("Reopen voting", "reopenVoting")
    .addSeparator()
    .addItem("Rebuild results", "rebuildResults")
    .addToUi();
}
