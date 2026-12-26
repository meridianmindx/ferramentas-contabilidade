const test = require("node:test");
const assert = require("node:assert/strict");
const {parseCSV, cents, day, reconcile, bankExample, invoiceExample} = require("../src/reconcile.js");
const bank = parseCSV(bankExample);
const docs = parseCSV(invoiceExample, true);
const sample = reconcile(bank, docs);
const find = name => sample.find(r => r.movement.name.includes(name));

test("signed amounts are parsed as integer cents", () => {
  for (const value of ["1.234,56", "1234.56", "1234,56"]) assert.equal(cents(value), 123456);
  assert.equal(cents("-0,01"), -1);
  assert.equal(cents("+123.4"), 12340);
  assert.throws(() => cents("1.23.45"));
});
test("dates are calendar days, with invalid dates rejected", () => {
  for (const value of ["02-03-2026", "02/03/2026", "2026-03-02"]) assert.equal(day(value), Date.UTC(2026,2,2)/86400000);
  assert.throws(() => day("31/02/2026"));
});
test("semicolon and comma CSV with BOM, escaped quotes, embedded separators and CRLF", () => {
  const [invoice] = parseCSV('\uFEFF"data","entidade","valor","fatura"\r\n02-03-2026,"Luz, ""Sul""","-1.234,56",FT01', true);
  assert.deepEqual(invoice,{name:'Luz, "Sul"', day:day("2026-03-02"), cents:-123456, id:"FT01"});
  assert.equal(parseCSV('data;descricao;valor\n2026-01-01;"A;B";1234.56')[0].name, "A;B");
  assert.throws(() => parseCSV('data;descricao;valor\n"broken'));
  assert.throws(() => parseCSV(bankExample, true));
});
test("exact match ignores case, accents and token order and checks direction", () => {
  const m = {...bank[1],name:"DD FAISCORA LUZ"};
  assert.equal(reconcile([m],docs)[0].status,"conciliado");
  assert.equal(reconcile([{...m,cents:-m.cents}],docs)[0].status,"falta documento");
  assert.equal(find("TPA").status,"conciliado");
});
test("date gap and small fee require explicit review", () => {
  for (const [name, reason] of [["Fibrotália", /5 dias/],["Eixólia", /0,01/]]) {
    assert.equal(find(name).status,"a rever");
    assert.match(find(name).reason,reason);
  }
});
test("two invoices from one supplier cover one transfer", () => {
  const r = find("Tintaluxo");
  assert.equal(r.status,"conciliado");
  assert.deepEqual(r.invoices.map(d=>d.id),["FT 62","FT 63"]);
  assert.equal(r.invoices.reduce((n,d)=>n+d.cents,0),r.movement.cents);
});
test("equal amounts at different suppliers stay ambiguous, name and date rank candidates", () => {
  assert.equal(find("FORNECEDOR").status,"a rever");
  assert.match(find("FORNECEDOR").reason,/várias/);
  assert.equal(find("FORNECEDOR").invoices[0].id,"FT 12");
  const [r] = reconcile([{...bank[9],name:"TRF CEDROVITREO"}],docs);
  assert.equal(r.invoices[0].id,"FT 91");
  assert.equal(r.status,"a rever");
});
test("stronger claim wins even when later, and no document is reused", () => {
  const rows = reconcile([{...bank[1], name:"TRF"},...bank],docs);
  assert.equal(rows[0].invoices.length,0);
  assert.equal(rows[2].status,"a rever");
  const assigned = rows.flatMap(r=>r.invoices);
  assert.equal(new Set(assigned).size,assigned.length);
});
test("fees and taxes are exempt and four other payments lack documents", () => {
  assert.equal(sample.length,22);
  assert.equal(docs.length,17);
  for (const name of ["COMISSÃO","IMPOSTO","IVA"]) assert.equal(find(name).status,"sem documento necessário");
  assert.deepEqual(sample.filter(r=>r.status==="falta documento").map(r=>r.movement.cents),[-1870,-6418,-4780,-7490]);
});
test("alternative invoice pairs are never silently reconciled", () => {
  const transfer = find("Tintaluxo").movement;
  const [first,second] = find("Tintaluxo").invoices;
  const [r] = reconcile([transfer],[first,{...first,id:"FT 99"},second]);
  assert.equal(r.status,"a rever");
  assert.match(r.reason,/várias/);
});
test("a repeated invoice row cannot cover a second payment", () => {
  assert.throws(() => reconcile([bank[0],bank[0]],[docs[0],{...docs[0]}]), /repetida/);
  assert.doesNotThrow(() => reconcile(bank,[docs[0],{...docs[1],id:docs[0].id}]));
});
