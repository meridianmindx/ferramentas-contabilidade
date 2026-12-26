"use strict";

function tableCSV(rows) {
  function cell(value) {
    if (typeof value === "number") return String(value).replace(".", ",");
    let s = String(value ?? "");
    if (/^[\s\p{C}]*[=+@\-＝＋＠－]/u.test(s)) s = "'" + s;
    return '"' + s.replaceAll('"','""') + '"';
  }
  return "\uFEFF" + rows.map(row => row.map(cell).join(";")).join("\r\n") + "\r\n";
}

function downloadTable(blob, name) {
  const link = document.createElement("a");
  link.href = URL.createObjectURL(blob);
  link.download = name;
  link.click();
  setTimeout(() => URL.revokeObjectURL(link.href), 5000);
}

function showTable(target, headers, rows) {
  const head = document.createElement("thead"), body = document.createElement("tbody");
  for (const value of headers) {
    const th = document.createElement("th");
    th.scope = "col";
    th.textContent = value;
    (head.rows[0] || head.insertRow()).append(th);
  }
  for (const row of rows) {
    const tr = body.insertRow();
    for (const value of row) {
      const td = tr.insertCell();
      if (typeof value === "number") {
        td.className = "amount";
        td.textContent = String(value).replace(".", ",");
      } else td.textContent = value ?? "";
    }
  }
  target.replaceChildren(head, body);
  target.parentNode.scrollTop = 0;
}
if (typeof module !== "undefined") module.exports = {tableCSV};
