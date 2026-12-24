# PPFR

Versão web do PPFR (Programa Prático para Formulação de Ração), do Prof. Manoel Garcia Neto (FMVA Araçatuba, Unesp). Formula a ração de custo mínimo para suínos (v2.0, exigências de Rostagno et al., 2017) e para frangos de corte (v3.0, Rostagno et al., 2024 e NRC). A pessoa escolhe o animal na primeira tela (`?a=suinos` ou `?a=frango`).

- O site é estático: abra `index.html` por um servidor (por exemplo, `python3 -m http.server`).
- `engine/` contém as fórmulas da planilha original (`book.json`), um avaliador de fórmulas do Excel (`xl.js`) e o modelo do Solver (`ppfr.js`); o frango tem as suas em `frango.json` e `frango.js` (a dose de fitase, única parte não linear, é buscada por grade + seção áurea). A cor da pele (aba CorPele) dá os mínimos de carotenoide amarelo e vermelho da fórmula. A otimização usa o HiGHS (`vendor/`, licença MIT).
- `js/species.js` reúne o que muda entre as duas planilhas (tabelas, calculadoras, células, nomes).
- `js/run.js` faz uma formulação a partir das escolhas do app e as contas da aba Custos (cada número é uma nova formulação).
- Salvar fórmula e copiar link não enviam nada a servidor: as fórmulas ficam no navegador e o link leva os dados no próprio endereço (depois do `#`).
- Os dados são lidos ao vivo das planilhas Google do autor (suínos em `js/sheet.js`, frango em `js/sheet-frango.js`). Se elas não abrirem, o app usa a cópia embutida do Excel. Só as células com números são lidas; as fórmulas são sempre as do Excel. `tests/test_sheet.mjs` e `tests/test_sheet_frango.mjs` conferem que cada valor da planilha é igual ao do Excel.
- Testes contra o Excel: `node tests/test_engine.mjs`, `node tests/test_sheet.mjs` e `node tests/test_sheet_frango.mjs`.
- Fonte Archivo (Omnibus-Type), licença SIL Open Font License.

Versão web: Victor Ulian.
