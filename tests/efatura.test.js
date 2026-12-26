"use strict";
const test = require("node:test");
const assert = require("node:assert/strict");
const {execFileSync} = require("node:child_process");
const {fileGrid,csvGrid,detect,readRows,mergeInvoices,beforeDeadline,day,reconcile,exportCSV} = require("../src/reconcile");
const {purchaseTables} = require("../src/efatura");
const {workbook} = require("../src/book");
const {tableCSV} = require("../src/tables");

const headers = ["Emitente","Nº Fatura / ATCUD","Tipo","Data Emissão","Total","IVA","Base Tributável","Situação"];
const invoice = ["123456789 - Café","FT 1","Fatura","2026-12-28","1.234,56 €","0,00 €","1234,56","Registado"];
const credit = ["123456789 - Café","NC 2","Nota de crédito","2026-12-29","12,30","2,30","10","Registado"];
const cancelled = [...invoice];
cancelled[1] = "FT 3";
cancelled[7] = "Documento Anulado pelo Emitente";
const csv = rows => tableCSV([headers,...rows]);
function read(grid,clean=false) {
  return readRows(grid,detect(grid,true),{keepCancelled:true,clean});
}

test("Junta CSV e Excel por NIF, número e total e mantém valores diferentes",async () => {
  const files = [new File([csv([invoice,credit])],"a.csv"),
    new File([workbook([{name:"Dados",headers,dates:[3],rows:[
      ["123456789 - Outro nome",...invoice.slice(1)],
      [...invoice.slice(0,4),99,...invoice.slice(5)],
      ["987654321 - Café",...invoice.slice(1)],cancelled
    ]}])],"b.xlsx")];
  const parts = await Promise.all(files.map(async file => read(await fileGrid(file))));
  const result = mergeInvoices(parts);
  assert.equal(result.duplicates,1);
  assert.equal(result.conflicts,1);
  assert.deepEqual(result.rows.map(r=>r.cents),[-123456,1230,-9900,-123456]);
  assert.equal(result.excluded["documentos anulados"],1);
  assert.doesNotThrow(()=>reconcile([],result.rows));
});

test("Conta os anulados antes de retirar duplicados e verifica o limite por ficheiro", () => {
  const part = n => read(csvGrid(csv([...Array(n-1).fill(invoice),cancelled])));
  assert.equal(mergeInvoices([part(299),part(299)]).limited,false);
  for (const n of [300,301]) assert.equal(mergeInvoices([part(n)]).limited,true);
  const duplicate = [...invoice];
  duplicate[7] = "Anulado";
  assert.equal(mergeInvoices([read(csvGrid(csv([invoice,duplicate])))]).rows.length,0);
});

test("Inclui o dia 5, mesmo na mudança de ano e em fevereiro de ano bissexto",()=>{
  for (const [end,fifth] of [["2026-12-28","2027-01-05"],["2024-02-29","2024-03-05"],["2026-04-01","2026-05-05"]]) {
    for (const delta of [-1,0,1]) assert.equal(beforeDeadline(day(end),day(fifth)+delta),delta<=0);
  }
  assert.equal(beforeDeadline(day("2026-01-31"),-Infinity),false);
});

test("A nota no CSV mantém a largura das linhas e não altera a leitura dos movimentos",()=>{
  const bank = [{name:"Loja",day:20000,cents:-123}];
  const results = reconcile(bank,[]);
  const parse = limited => {
    const grid = csvGrid(exportCSV(results,[],limited));
    assert.ok(grid.rows.every(row => row.length === 13));
    assert.equal(grid.rows.length,limited ? 3 : 2);
    if (limited) assert.match(grid.rows.at(-1)[4],/300/);
    return readRows(grid,{start:1,date:0,name:1,value:2});
  };
  assert.deepEqual(parse(true),parse(false));
});

test("Excel com datas, montantes numéricos e totais sem anulados. CSV com notas de crédito negativas",async()=>{
  const result = mergeInvoices([read(csvGrid(csv([invoice,credit,cancelled,credit])),true)],true);
  const tables = purchaseTables(result.rows);
  const grid = csvGrid(tableCSV([tables[0].headers,...tables[0].rows]));
  assert.equal(grid.rows[2][5],"-12,3");
  assert.deepEqual(readRows(grid,detect(grid,true)).rows.map(r=>[r.nif,r.cents]),[["123456789",-123456],["123456789",1230]]);
  execFileSync("python3",["-c",`
import sys,io,datetime,openpyxl
w = openpyxl.load_workbook(io.BytesIO(sys.stdin.buffer.read()))
s,t = w.worksheets
assert s.max_row == 4 and s["A2"].value == "123456789" and s["B2"].value == "Café"
assert s["E2"].value == datetime.datetime(2026,12,28)
assert s["F2"].value == 1234.56 and s["F3"].value == -12.30
assert s["G3"].value == -2.30 and s["H3"].value == -10
assert "Anulado" in s["I4"].value and t["C2"].value == 1222.26
`],{input:Buffer.from(await workbook(tables).arrayBuffer())});
});
