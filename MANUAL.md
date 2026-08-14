# Analisador de Tributos Recolhidos (DARF/DAS) — HEC Assessoria Contabil

Programa para conferir, em lote, os **tributos recolhidos** (DARF e
DAS/Simples Nacional) a partir dos PDFs de "Comprovante de
Arrecadacao" baixados do e-CAC/Receita Federal.

## O que ele extrai

Para cada codigo de tributo listado no campo "Composicao do Documento
de Arrecadacao" de cada comprovante:

- Codigo e descricao do tributo (ex.: `1004 COFINS - SIMPLES NACIONAL`)
- Valor Principal, Valor da Multa e Valor dos Juros
- Total calculado (Principal + Multa + Juros) — **conferido
  automaticamente** contra o total que o proprio documento informa
  naquela linha (tolerancia de R$ 0,01 por arredondamento). Se nao
  bater, a linha aparece destacada em **vermelho** na tabela.

Tambem traz, por documento:

- Competencia (DAS) ou Periodo de Apuracao (DARF) — o rotulo muda
  conforme o tipo de documento, mas ambos aparecem no inicio do
  comprovante.
- Data de Vencimento e Numero do Documento
- CNPJ e Razao Social
- Data de Arrecadacao (data em que o tributo foi efetivamente pago),
  que fica no rodape da folha, ao lado do banco/forma de pagamento.

## Como usar

1. Abra o programa (`AnalisadorTributos_HEC_vX.Y.exe` ou, via
   servidor, o atalho `Abrir_AnalisadorTributos.bat`).
2. **Anexe os PDFs** — comprovantes avulsos ou uma pasta inteira. Um
   mesmo PDF pode conter varios comprovantes (um por pagina), como
   nos relatorios anuais/mensais do e-CAC.
3. Clique em **ANALISAR COMPROVANTES**.
4. A tabela mostra uma linha por codigo de tributo encontrado, com a
   conferencia automatica. Linhas em **vermelho** = divergencia entre
   o total calculado e o total informado no documento (raro, mas pode
   indicar erro de leitura ou layout diferente — confira manualmente).
5. Clique em **Exportar Excel** para gerar a planilha completa.

## Instalacao (rodando o .py direto, sem o executavel)

```
pip install pdfplumber pandas openpyxl customtkinter pillow pyinstaller
python AnalisadorTributosHEC.py
```

## Gerar o executavel / publicar uma nova versao

Rode `ATUALIZAR.bat` — ele pergunta o numero da versao, gera o
`.exe`, abre para voce conferir e ja sobe o codigo-fonte para o
GitHub. Os comandos do PyInstaller usados estao documentados em
`COMANDO_GERAR.txt`, para quem preferir rodar manualmente.

## Arquivos do projeto

- `AnalisadorTributosHEC.py` — interface grafica (customtkinter).
- `motor_tributos.py` — motor de extracao (regex sobre o texto do PDF).
- `DESIGN_BASE_HEC.py` — base de design padrao HEC (menu, tema
  claro/escuro, paleta), reaproveitada dos demais programas HEC.
- `logo.png` / `logo_hec.ico` — identidade visual HEC (alta resolucao).
- `ATUALIZAR.bat` — gera o executavel e publica no GitHub.
- `Abrir_AnalisadorTributos.bat` — atalho para rodar via servidor.
- `COMANDO_GERAR.txt` — comandos do PyInstaller documentados.
- `Historico_de_versoes.txt` — changelog.
