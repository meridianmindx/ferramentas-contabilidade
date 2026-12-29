"use strict";

const entities = {amp:"&",lt:"<",gt:">",apos:"'",quot:'"'};
const unescapeXML = s => s.replace(/&(amp|lt|gt|apos|quot|#x[\da-fA-F]+|#\d+);/g,
  (_,key) => entities[key] ?? String.fromCodePoint(Number(key.slice(1).replace(/^x/,"0x"))));

// Só se conservam os campos do registo em curso. Nunca se resolvem entidades externas.
async function scan(file, close, rootName = "AuditFile", rawFields = false) {
  const prefix = await file.slice(0,1024).text();
  const encoding = /^\s*<\?xml\s[^?]*encoding\s*=\s*["'](?:windows-|cp)1252/i.test(prefix) ? "windows-1252" : "utf-8";
  const decoder = new TextDecoder(encoding,{fatal:true});
  const stack = [];
  let line = 1;
  let pending = "", root = false;
  const reader = file.stream().getReader();
  for (;;) {
    const {value,done} = await reader.read();
    const text = pending + decoder.decode(value,{stream:!done});
    let i = 0, counted = 0;
    while (i < text.length) {
      const start = text.indexOf("<",i);
      const current = stack.at(-1);
      const raw = text.slice(i,start < 0 ? text.length : start);
      if (current) { if (rawFields || raw.trim() || current.text) current.text += raw; }
      else if (raw.trim()) throw Error();
      i = start < 0 ? text.length : start;
      if (start < 0) break;
      const cdata = text.startsWith("<![CDATA[",i);
      const stop = cdata ? "]]>" : text.startsWith("<!--",i) ? "-->" : text.startsWith("<?",i) ? "?>" : ">";
      const end = text.indexOf(stop,i+1);
      if (end < 0) break;
      const tag = text.slice(i+1,end);
      i = end + stop.length;
      if (cdata) current.text += tag.slice(8).replaceAll("&","&amp;");
      if (stop !== ">") continue;
      const match = /^(\/?)([\w.:-]+)(?:\s|\/|$)/.exec(tag);
      if (!match || stack.length > 128) throw Error();
      const [,closing,key] = match;
      if (!closing) {
        const name = key.split(":").pop();
        if (!stack.length) {
          if (root || name !== rootName) throw Error();
          root = true;
        }
        if (rawFields) {
          for (; counted < start; counted++) if (text[counted] === "\n") line++;
        }
        stack.push({name,key,line,text:"",fields:Object.create(null)});
      }
      if (closing || tag.endsWith("/")) {
        const node = stack.pop();
        if (node.key !== key) throw Error();
        const parent = stack.at(-1);
        if (parent) {
          const data = unescapeXML(rawFields ? node.text : node.text.trim());
          if (data) parent.fields[node.name] = data;
          close(node.name,node.fields,parent,stack,node.line);
        }
      }
    }
    if (rawFields) for (; counted < i; counted++) if (text[counted] === "\n") line++;
    pending = text.slice(i);
    if (done) break;
  }
  if (stack.length || pending || !root) throw Error();
}

if (typeof module !== "undefined") module.exports = {scan};
