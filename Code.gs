// Pulttibois biisit: hands the song list and its recordings to the web page.
// It only reads, and only gives out files that are linked in the sheet below.
const SHEET_ID = "1HYNfK12QY54T9WrSdJzE7q0DxG4XnPaYjuJcH9h4MD8";
const MAX_MB = 35;

function doGet(e) {
  let out;
  try {
    const id = (e && e.parameter && e.parameter.file) || "";
    out = id ? readFile(id) : { songs: readSongs() };
  } catch (err) {
    out = { error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

// Run this once in the editor to approve access and check that everything works.
function test() {
  const songs = readSongs();
  const first = songs.find(s => fileId(s.demo));
  const file = readFile(fileId(first.demo));
  console.log("Works: " + songs.length + " songs. First recording: " + file.name);
}

function readSongs() {
  const range = SpreadsheetApp.openById(SHEET_ID).getSheets()[0].getDataRange();
  const text = range.getDisplayValues(), fill = range.getBackgrounds(), rich = range.getRichTextValues();
  const head = text[0].map(t => t.trim().toUpperCase());
  const col = { name: "NIMI", work: "TYÖNIMI", status: "TILA", demo: "DEMO", latest: "VIIMEISIN VETO", lyrics: "TEKSTI" };
  Object.keys(col).forEach(k => { col[k] = head.indexOf(col[k]); });
  if (col.demo < 0 || (col.name < 0 && col.work < 0)) throw new Error("The sheet's column headings have changed. The page needs NIMI, TYÖNIMI and DEMO.");
  const cell = (r, k) => (col[k] < 0 ? "" : text[r][col[k]].trim());
  const link = (r, k) => {
    if (col[k] < 0) return "";
    const t = rich[r][col[k]], u = (t && t.getLinkUrl()) || cell(r, k);
    return /^https:\/\//.test(u) ? u : "";
  };
  const songs = [];
  for (let r = 1; r < text.length; r++) {
    const s = { row: r + 1, name: cell(r, "name"), work: cell(r, "work"), status: cell(r, "status"), fill: col.status < 0 ? "" : fill[r][col.status],
      demo: link(r, "demo"), latest: link(r, "latest"), lyrics: link(r, "lyrics") };
    if (s.name || s.work || s.demo || s.latest) songs.push(s);
  }
  const ids = [];
  songs.forEach(s => [s.demo, s.latest, s.lyrics].forEach(u => { if (fileId(u)) ids.push(fileId(u)); }));
  CacheService.getScriptCache().put("ids", JSON.stringify(ids), 600);
  return songs;
}

function fileId(url) {
  const m = String(url).match(/\/d\/([\w-]{10,})/) || String(url).match(/[?&]id=([\w-]{10,})/);
  return m ? m[1] : "";
}

function readFile(id) {
  const cache = CacheService.getScriptCache(), ids = () => JSON.parse(cache.get("ids") || "[]");
  if (ids().indexOf(id) < 0) {
    readSongs(); // the sheet may have a new link
    if (ids().indexOf(id) < 0) throw new Error("That file isn't linked in the sheet.");
  }
  const file = DriveApp.getFileById(id);
  if (file.getSize() > MAX_MB * 1024 * 1024) throw new Error("That file is over " + MAX_MB + " MB. Use an MP3 or M4A version.");
  const blob = file.getBlob();
  return { name: file.getName(), type: blob.getContentType(), data: Utilities.base64Encode(blob.getBytes()) };
}
