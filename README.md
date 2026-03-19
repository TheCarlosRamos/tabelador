# Tabelas — 2026 e 2027 (Web + PDF)

Este pacote entrega uma interface web que:

- Lê **duas planilhas** `.xlsx` (por exemplo META 2026 e META 2027);
- Exibe tabelas com o **layout** do seu mock (cabeçalho cinza, zebra, largura fixa, texto com ellipsis);
- Converte para **PDF** com **quebra de página entre as duas tabelas** e cabeçalhos repetidos em cada página via `autoTable`.

## Como usar
1. Abra `index.html` no navegador (duplo clique).
2. Selecione as planilhas no topo (Planilha 1 = 2026, Planilha 2 = 2027).
3. Revise a visualização.
4. Clique em **Exportar PDF** para baixar `tabelas_2026_2027.pdf`.

## Dependências (via CDN)
- [SheetJS/xlsx 0.18.5](https://cdn.jsdelivr.net/npm/xlsx@0.18.5/dist/xlsx.full.min.js)
- [jsPDF 2.5.1](https://cdn.jsdelivr.net/npm/jspdf@2.5.1/dist/jspdf.umd.min.js)
- [jsPDF-AutoTable 3.8.2](https://cdn.jsdelivr.net/npm/jspdf-autotable@3.8.2/dist/jspdf.plugin.autotable.min.js)

> **Observações**
> - Colunas utilizadas e ordem: **EMPREENDIMENTO**, **INTERVENÇÃO AFETADA**, **INTERFERÊNCIA**, **PRINCIPAL**, **ALERTA**, **Nº PROCESSO**, **DATA DO PROTOCOLO**.
> - Mapeamento de **ALERTA**: `0=OK (verde)`, `1=Atenção (amarelo)`, `2=Crítico (vermelho)`.
> - O código é tolerante a variações de acentuação (ex.: `INTERFERENCIA` → `INTERFERÊNCIA`).
> - O PDF insere quebra entre as tabelas; para imprimir direto do navegador o CSS já inclui `page-break` entre os cartões.

## Personalizações
- Ajuste larguras de colunas em `styles.css`.
- Para alterar o mapeamento de alerta ou ícones, edite `alertaBadge()` em `app.js` e o tratamento no `willDrawCell`.
- Para ordenar/filtrar, podemos integrar DataTables sob demanda.

---

Feito por M365 Copilot para o Carlos. 🙂
