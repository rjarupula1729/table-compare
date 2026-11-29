// Node smoke test for the compare engine — runs the SHIPPED (minified)
// engine.js through the same message protocol the page uses, so a broken
// build or minification bug can't slip through.
// Run: node test/engine.test.js
"use strict";
const fs = require("fs"), path = require("path"), crypto = require("crypto");

const read = f => { try { return fs.readFileSync(path.join(__dirname, "..", f), "utf8"); } catch { return null; } };
const wsrc = read("engine.js");
if (!wsrc) { console.error("engine.js not found — run: python3 build.py"); process.exit(1); }

const replies = [];
const selfObj = { postMessage: m => replies.push(m) };
new Function("self", wsrc)(selfObj);
const onmsg = selfObj.onmessage;
async function call(payload) {
  replies.length = 0;
  await onmsg({ data: Object.assign({ id: 1 }, payload) });
  const term = replies.find(m => m.type !== "progress");
  if (!term) throw new Error("no terminal reply");
  if (term.type === "error") throw new Error(term.message);
  return term;
}

/* minimal .xlsx builder (stored zip) so xlsx parsing is covered too */
const CRC_T = (() => { const t = new Uint32Array(256);
  for (let n = 0; n < 256; n++) { let c = n;
    for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1;
    t[n] = c >>> 0; } return t; })();
const crc32 = u8 => { let c = 0xFFFFFFFF;
  for (let i = 0; i < u8.length; i++) c = CRC_T[(c ^ u8[i]) & 255] ^ (c >>> 8);
  return (c ^ 0xFFFFFFFF) >>> 0; };
function zip(entries) {
  const enc = new TextEncoder(), out = [], cds = []; let off = 0;
  for (const e of entries) {
    const nm = enc.encode(e.name), n = e.data.length, crc = crc32(e.data);
    const lh = new DataView(new ArrayBuffer(30));
    lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true);
    lh.setUint32(14, crc, true); lh.setUint32(18, n, true); lh.setUint32(22, n, true);
    lh.setUint16(26, nm.length, true);
    out.push(lh.buffer, nm, e.data);
    const cd = new DataView(new ArrayBuffer(46));
    cd.setUint32(0, 0x02014b50, true); cd.setUint16(4, 20, true); cd.setUint16(6, 20, true);
    cd.setUint32(16, crc, true); cd.setUint32(20, n, true); cd.setUint32(24, n, true);
    cd.setUint16(28, nm.length, true); cd.setUint32(42, off, true);
    cds.push(cd.buffer, nm); off += 30 + nm.length + n;
  }
  const cdSize = cds.reduce((a, b) => a + b.byteLength, 0);
  const eocd = new DataView(new ArrayBuffer(22));
  eocd.setUint32(0, 0x06054b50, true); eocd.setUint16(8, entries.length, true);
  eocd.setUint16(10, entries.length, true); eocd.setUint32(12, cdSize, true);
  eocd.setUint32(16, off, true);
  return new Blob([...out, ...cds, eocd.buffer]);
}
const DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
function tinyXlsx() {
  const enc = new TextEncoder();
  const sheet = `<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>` +
    `<row r="1"><c r="A1" t="inlineStr"><is><t>id</t></is></c><c r="B1" t="inlineStr"><is><t>amt</t></is></c></row>` +
    `<row r="2"><c r="A2"><v>1</v></c><c r="B2"><v>10.5</v></c></row>` +
    `<row r="3"><c r="A3"><v>2</v></c><c r="B3"><v>20</v></c></row></sheetData></worksheet>`;
  const wb = `<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>`;
  return zip([
    { name: "[Content_Types].xml", data: enc.encode(DECL +
      `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>`) },
    { name: "_rels/.rels", data: enc.encode(DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>`) },
    { name: "xl/workbook.xml", data: enc.encode(DECL + wb) },
    { name: "xl/_rels/workbook.xml.rels", data: enc.encode(DECL +
      `<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>`) },
    { name: "xl/worksheets/sheet1.xml", data: enc.encode(DECL + sheet) },
  ]);
}

let pass = 0, fail = 0;
const ok = (name, cond, extra = "") =>
  cond ? (pass++, console.log("  ok  " + name)) : (fail++, console.log("FAIL  " + name + " " + extra));

/* split-build files must be regenerated from compare.html (build.py) —
   the build stamps .build-hash with the source's sha256; drift = stale
   outputs = someone edited the page without rebuilding */
const html = read("compare.html");
const stamp = (read(".build-hash") || "").trim();
ok("split build in sync (run build.py)",
   !!html && crypto.createHash("sha256").update(html).digest("hex") === stamp);
const idx = read("index.html");
ok("index.html is the thin shell", !!idx && idx.includes('<script src="app.js"></script>'));
const eq = (a, b) => JSON.stringify(a) === JSON.stringify(b);

(async () => {
  /* CSV load */
  const csv = 'id,name,qty\n1,Apple,10\n2,Banana,20\n3,"Pear, big",30\n';
  const m1 = await call({ cmd: "load", file: new File([csv], "t.csv") });
  ok("csv headers", eq(m1.tables[0].headers, ["id", "name", "qty"]));
  ok("csv rows incl. quoted comma", m1.tables[0].rows.length === 3 &&
     m1.tables[0].rows[2][1] === "Pear, big");

  /* xlsx load */
  const m2 = await call({ cmd: "load", file: new File([await tinyXlsx().arrayBuffer()], "t.xlsx") });
  ok("xlsx sheet+headers", m2.tables[0].name === "Data" && eq(m2.tables[0].headers, ["id", "amt"]));
  ok("xlsx numeric cells", m2.tables[0].rows.length === 2 && m2.tables[0].rows[0][1] === 10.5);

  /* compare: basic + duplicate keys + ignore-case severity */
  const mk = rows => ({ name: "S", hasHeader: true, headers: ["id", "v"], rows });
  const cmp = async (L, R, o = {}) => (await call({ cmd: "compare",
    jobs: [{ l: L, r: R, cfg: { pairs: [[0, 0, false], [1, 1, false]], keys: [[0, 0]] } }],
    o: { numTol: 0, dateTol: 0, unimportantCols: new Set(), ignoreCase: false, ignoreWs: false, noHeader: false, ...o } })).results[0];

  let sr = await cmp(mk([[1, "a"], [2, "b"]]), mk([[1, "a"], [2, "B"]]));
  ok("compare important diff", sr.stats.different === 1 && sr.stats.important === 1, JSON.stringify(sr.stats));
  sr = await cmp(mk([[1, "a"], [2, "b"]]), mk([[1, "a"], [2, "B"]]), { ignoreCase: true });
  ok("ignore-case -> unimportant", sr.stats.unimportant === 1 && sr.stats.important === 0);
  sr = await cmp(mk([[1, "a"], [1, "dup"], [2, "b"]]), mk([[1, "a"], [2, "b"], [4, "x"]]));
  ok("dup keys detected", sr.stats.dupKeyL === 1 && sr.stats.dupKeyR === 0 && sr.stats.leftOnly === 1, JSON.stringify(sr.stats));

  /* group agg */
  const m3 = await call({ cmd: "agg", table: { name: "S", hasHeader: true,
    headers: ["g", "amt"], rows: [["x", 1], ["y", 2], ["x", 3]] }, keys: [0], nums: [1] });
  ok("groupAgg sums", eq(m3.entries, [["x", { n: 2, sums: [4] }], ["y", { n: 1, sums: [2] }]]));

  /* error path */
  try { await call({ cmd: "bogus" }); ok("unknown command errors", false); }
  catch (e) { ok("unknown command errors", /unknown command/.test(e.message)); }

  console.log(`\n${pass} passed, ${fail} failed`);
  process.exit(fail ? 1 : 0);
})().catch(e => { console.error("FAIL:", e); process.exit(1); });
