# Ferramentas de contabilidade para Portugal

Código das ferramentas grátis da [HarborKit](https://harborkit.shop/contabilidade/). Funcionam no navegador, sem registo. Os ficheiros são lidos no seu computador e não são enviados.

| Ferramenta | O que faz | Código |
|---|---|---|
| [Comunicação de inventários à AT](https://harborkit.shop/comunicacao-inventarios/) | Cria e verifica o ficheiro de stock de fim de ano, em CSV ou XML, nas versões 1_02 e 2_01 | [`src/inventario.js`](src/inventario.js) |
| [Conciliação bancária com o e-Fatura](https://harborkit.shop/conciliacao-bancaria/) | Cruza o extrato do banco com o CSV de compras do e-Fatura e mostra os pagamentos sem fatura | [`src/reconcile.js`](src/reconcile.js) |
| [Limpar o ficheiro do e-Fatura](https://harborkit.shop/exportar-faturas-e-fatura/) | Junta vários CSV do e-Fatura sem duplicados e cria um Excel com totais por fornecedor | [`src/efatura.js`](src/efatura.js) |
| [Abrir ficheiro SAF-T (PT)](https://harborkit.shop/ficheiro-saft/) | Lê o XML e passa vendas, IVA, clientes e lançamentos para Excel ou CSV | [`src/saft-worker.js`](src/saft-worker.js), [`src/book.js`](src/book.js) |
| [Validar NIF](https://harborkit.shop/validar-nif/) | Confere o dígito de controlo de um número ou de uma lista | [`src/nif.js`](src/nif.js) |

## Como confirmar que os ficheiros não saem do computador

1. Abra uma das ferramentas e as ferramentas de programador do navegador (F12), no separador Rede.
2. Escolha um ficheiro. Não aparece nenhum pedido com o conteúdo.
3. Ou procure por `fetch`, `XMLHttpRequest` e `sendBeacon` na pasta `src`. Não há nenhum.

As páginas carregam um contador de visitas da Cloudflare, sem cookies. O formulário de contacto do site é separado e só envia o que escrever nele.

## Formatos lidos

- **Extratos:** CSV e `.xlsx` com colunas de data, descrição e valor, ou débito e crédito. Reconhece nomes de colunas habituais e deixa escolher as colunas quando não tem a certeza.
- **e-Fatura:** o CSV de faturas do adquirente, com as colunas Setor, Emitente, Nº Fatura / ATCUD, Tipo, Data Emissão, Total, IVA, Base Tributável e Situação. Os documentos anulados ficam de fora e as notas de crédito contam ao contrário.
- **Inventários:** Excel, CSV, TXT ou XML. O CSV e o XML criados a partir dos exemplos da AT são iguais aos originais, e o XML é validado com os esquemas oficiais nos testes.
- **SAF-T (PT):** versão 1.04_01, em Windows-1252 ou UTF-8, incluindo ZIP com um XML. Testado com ficheiros públicos criados pelo Primavera, TOConline e KeyInvoice. Também abre outras versões, mas essas só foram testadas com ficheiros de exemplo nossos.

## Regras da conciliação

- Uma fatura nunca é usada em dois pagamentos.
- Pode juntar vários ficheiros do e-Fatura. Os documentos repetidos contam uma vez e há um aviso quando um ficheiro tem 300 ou mais documentos, porque a pesquisa do portal pode ter sido cortada.
- Os casos com várias faturas possíveis, nome diferente, datas afastadas mais de três dias ou diferença de cêntimos ficam a rever. Nada é aceite em silêncio.
- Um pagamento pode liquidar duas faturas do mesmo fornecedor.

Não trata pagamentos parciais nem moeda estrangeira.

## Usar o código

Não há dependências. As funções servem no navegador e no Node 20 ou mais recente.

```js
const {parseCSV, reconcile, bankExample, invoiceExample} = require("./src/reconcile.js");
const resultados = reconcile(parseCSV(bankExample), parseCSV(invoiceExample, true));
console.log(resultados.map(r => [r.movement.name, r.status, r.reason]));
```

```js
const {checkNumbers} = require("./src/nif.js");
```

Testes: `node --test` (alguns usam Python 3 para criar ficheiros de exemplo).

## Encontrou um ficheiro que não abre?

Abra um [issue](../../issues) com o nome do programa que o criou e a mensagem de erro. **Não anexe o ficheiro.** Pode ter dados pessoais e fiscais.

## Aviso

Projeto independente, sem ligação à Autoridade Tributária, aos bancos ou aos programas referidos. As ferramentas ajudam a conferir dados. Não validam o SAF-T pelo esquema oficial e não são aconselhamento fiscal.

Licença: [MIT](LICENSE).
