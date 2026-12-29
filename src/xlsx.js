"use strict";

function splitCSV(text, sep, sourceLines) {
  const source = text.replace(/^\uFEFF/, "").replace(/\r\n?/g, "\n") + "\n";
  const rows = [];
  let fields = [], field = "", quoted = false, closed = false, line = 0, start = 1;
  for (let i = 0; i < source.length; i++) {
    const ch = source[i];
    if (quoted) {
      if (ch === "\n") line++;
      if (ch !== '"') field += ch;
      else if (source[i+1] === '"') { field += '"'; i++; }
      else { quoted = false; closed = true; }
    } else if (ch === sep || ch === "\n") {
      fields.push(sourceLines ? field : field.trim());
      field = "";
      closed = false;
      if (ch !== "\n") continue;
      line++;
      if (fields.some(s => s.trim())) {
        rows.push(fields);
        sourceLines?.push(start);
      }
      start = line+1;
      fields = [];
    } else if (ch === '"' && !field.trim() && !closed) { field = ""; quoted = true; }
    else if (closed && /\s/.test(ch)) continue;
    else if (closed) throw Error("Aspas inválidas na linha " + (line+1) + ".");
    else field += ch;
  }
  if (quoted) throw Error("Faltam aspas de fecho.");
  return rows;
}

// Read only workbook metadata and cell values. Never follow external relationships.
function openArchive(buffer, budget = 64 * 1024 * 1024) {
  const view = new DataView(buffer);
  const u16 = i => view.getUint16(i, true);
  const u32 = i => view.getUint32(i, true);
  const decoder = new TextDecoder("utf-8", {fatal:true});
  const files = new Map();
  let end = buffer.byteLength - 22;
  while (end >= 0 && u32(end) !== 0x06054b50) end--;
  if (end < 0) throw Error();
  let offset = u32(end + 16);
  for (let count = u16(end + 10); count--; ) {
    if (u32(offset) !== 0x02014b50) throw Error();
    const length = u16(offset + 28);
    const name = decoder.decode(new Uint8Array(buffer, offset + 46, length));
    if (files.has(name)) throw Error();
    files.set(name, offset);
    offset += 46 + length + u16(offset + 30) + u16(offset + 32);
  }

  async function read(path, binary = false) {
    const pos = files.get(path);
    if (pos === undefined) throw Error();
    const local = u32(pos + 42), method = u16(pos + 10);
    if (u32(local) !== 0x04034b50 || ![0,8].includes(method)) throw Error();
    const start = local + 30 + u16(local + 26) + u16(local + 28);
    let stream = new Blob([new Uint8Array(buffer, start, u32(pos + 20))]).stream();
    if (method) stream = stream.pipeThrough(new DecompressionStream("deflate-raw"));
    const reader = stream.getReader();
    const chunks = [];
    let text = "", size = 0;
    for (;;) {
      const {value, done} = await reader.read();
      if (done) break;
      size += value.length;
      budget -= value.length;
      if (budget < 0) { await reader.cancel(); throw Error(); }
      if (binary) chunks.push(value);
      else text += decoder.decode(value, {stream:true});
    }
    if (size !== u32(pos + 24)) throw Error();
    if (binary) return new Blob(chunks);
    return (text + decoder.decode()).replace(/<!--[\s\S]*?-->/g, "").replace(/<(\/?)[\w.-]+:/g, "<$1");
  }

  return {files, read};
}

async function readWorkbook(buffer, sourceLines, numeric) {
  const {files, read:xml} = openArchive(buffer);
  const entities = {amp:"&", lt:"<", gt:">", apos:"'", quot:'"'};
  const decode = s => s.replace(/&(amp|lt|gt|apos|quot|#x[\da-f]+|#\d+);/gi,
    (_, key) => entities[key] ?? String.fromCodePoint(Number(key.slice(1).replace(/^x/, "0x"))));
  const attr = (s, key) => decode(new RegExp('\\s' + key + '\\s*=\\s*(["\x27])(.*?)\\1').exec(s)?.[2] || "");
  const strings = s => [...s.matchAll(/<t(?:\s[^>]*)?>([^<]*)<\/t>/g)].map(m => decode(m[1])).join("");
  const workbook = await xml("xl/workbook.xml");
  const mac = /date1904=["'](?:true|1)["']/.test(workbook);
  const targets = new Map();
  for (const [tag] of (await xml("xl/_rels/workbook.xml.rels")).matchAll(/<Relationship\s[^>]*>/g)) {
    if (attr(tag,"TargetMode") !== "External")
      targets.set(attr(tag,"Id"), attr(tag,"Target").replace(/^\//, "").replace(/^(?!xl\/)/,"xl/"));
  }
  const shared = [];
  if (files.has("xl/sharedStrings.xml")) {
    for (const [,si] of (await xml("xl/sharedStrings.xml")).matchAll(/<si\b[^>]*>([\s\S]*?)<\/si>/g))
      shared.push(strings(si));
  }
  for (const [sheet] of workbook.matchAll(/<sheet\s[^>]*>/g)) {
    const path = targets.get(attr(sheet,"[\\w.-]+:id"));
    if (path?.includes("chartsheets/")) continue;
    const rows = [];
    let line = 0;
    for (const [,rowAttrs,content] of (await xml(path)).matchAll(/<row\b([^>]*?)(?:\/>|>([\s\S]*?)<\/row>)/g)) {
      const row = [], numbers = [];
      if (sourceLines) line = Number(attr(rowAttrs,"r")) || line+1;
      for (const [,attrs,body=""] of (content || "").matchAll(/<c\b([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g)) {
        const letters = attr(attrs,"r").match(/^[A-Z]+/)?.[0];
        const col = letters ? [...letters].reduce((n,c) => n*26 + c.charCodeAt(0)-64,0)-1 : row.length;
        if (col >= 16384) throw Error();
        const v = decode(/<v>([^<]*)<\/v>/.exec(body)?.[1] || "");
        const type = attr(attrs,"t");
        const value = type === "inlineStr" ? strings(body) : type === "s" ? shared[Number(v)] : v;
        if (value === undefined) throw Error();
        if (numeric && (!type || type==="n")) numbers.push(col);
        row[col] = sourceLines ? value : value.trim();
      }
      if (row.some(s => s.trim())) {
        rows.push(Array.from(row, s => s || ""));
        sourceLines?.push(line);
        numeric?.push(numbers);
      }
    }
    if (rows.length) return {rows, mac, excel:true};
  }
  throw Error();
}
if (typeof module !== "undefined") module.exports = Object.assign(readWorkbook, {openArchive,splitCSV});
