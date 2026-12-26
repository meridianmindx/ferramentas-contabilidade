"""Generate local CSVs and Excel workbooks, including a shared string cell."""
import csv
import sys
from datetime import date
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
from openpyxl import Workbook, load_workbook

HEADER = "Setor;Emitente;Nº Fatura / ATCUD;Tipo;Data Emissão;Total;IVA;Base Tributável;Situação;Comunicação  Emitente;Comunicação  Adquirente".split(";")
BANK = ["Data Mov.", "Data Valor", "Descritivo", "Débito", "Crédito", "Saldo"]


def generate(folder):
    d = date(2026, 3, 2)
    docs = [HEADER]
    for i, kind in enumerate(["Fatura", "Fatura simplificada", "Fatura-recibo", "Nota de crédito", "Fatura"]):
        docs.append(["Geral", "999999999 - Café & Luz", f"FT {i}", kind, d,
                     [1234.56, 20, 30, -40, 50][i], "", "",
                     "Registado" if i < 4 else "Documento Anulado pelo Emitente", "", ""])
    bank = [BANK, [d, d, "TRF 999999999", -1234.56, 0, 300],
            [d, d, "Loja do Norte", 20, None, 280], [d, d, "Café & Luz", None, 40, 320],
            [d, d, "=2+3", 97, None, 223], ["Totais", "", "", 1351.56, 40, ""]]
    for key, rows in [("bank", bank), ("invoice", docs)]:
        wb = Workbook()
        sheet = wb.create_sheet("Dados")
        for row in rows:
            sheet.append(row)
        if key == "bank":
            sheet["C5"].data_type = "s"
        path = folder / (key + ".xlsx")
        wb.save(path)
        with ZipFile(path) as z:
            parts = {name:z.read(name) for name in z.namelist()}
        name = 'xl/worksheets/sheet2.xml'
        parts[name] = parts[name].replace(
            b'<c r="A1" t="inlineStr"><is><t>' + rows[0][0].encode() + b'</t></is></c>',
            b'<c r="A1" t="s"><v>0</v></c>')
        parts['xl/sharedStrings.xml'] = ('<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                                        f'<si><t>{rows[0][0]}</t></si></sst>').encode()
        parts['[Content_Types].xml'] = parts['[Content_Types].xml'].replace(
            b'</Types>', b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/></Types>')
        rels = 'xl/_rels/workbook.xml.rels'
        parts[rels] = parts[rels].replace(b'</Relationships>', b'<Relationship Id="rId99" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/></Relationships>')
        with ZipFile(path, 'w', ZIP_DEFLATED) as z:
            for name, content in parts.items():
                z.writestr(name, content)
        assert load_workbook(path)["Dados"]["A1"].value == rows[0][0]
        for encoding in ("utf-8-sig", "cp1252"):
            with (folder / f"{key}-{encoding}.csv").open("w", encoding=encoding, newline="") as f:
                f.write("Período de março\n")
                writer = csv.writer(f, delimiter=";", quoting=csv.QUOTE_ALL)
                for row in rows:
                    writer.writerow(["1.234,56\xa0€" if x == 1234.56 else x for x in row])


if __name__ == "__main__":
    generate(Path(sys.argv[1]))
