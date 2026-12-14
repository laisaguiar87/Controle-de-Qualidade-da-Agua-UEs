# Dashboard Interativo — Qualidade da Água (SACs Palmas/TO)

Projeto em **Google Apps Script** conectado à planilha **`Controle de Qualidade SACs.xlsx`** (ID Drive: `1YjvXnfAauWdV-icBF9WKfA4se3PS4sJf`) para acompanhamento das análises **Semanais**, **Mensais** e **Semestrais** das **6 Unidades Educacionais (7 poços em operação)** da Rede Municipal de Ensino de Palmas/TO (SEMED), em conformidade com a **Portaria GM/MS nº 888/2021**.

---

## Arquivos do Projeto (`AppsScript_Dashboard_SAC_Palmas/`)

| Arquivo | Tipo no Apps Script | Função |
| --- | --- | --- |
| `appsscript.json` | Manifesto (`Configurações do projeto > Mostrar arquivo de manifesto`) | Define fuso `America/Sao_Paulo`, runtime `V8` e permissões de Web App |
| `Codigo.gs` | Script (`.gs`) | `onOpen()`, `doGet()`, `abrirDashboardModal()`, `obterDadosDashboard()`, cache e resolução da planilha |
| `LeitoresPlanilha.gs` | Script (`.gs`) | Leitura das abas `Leia-me`, `Parâmetros VMP`, `Semanal AT..ML`, `Mensal AT..ML` e `Semestral` |
| `Dashboard.html` | HTML | Interface completa e autônoma (4 abas, CSS institucional e gráficos Chart.js) |

---

## Passo a Passo para Implantação no Google Apps Script

### ⚠️ Passo Pré-requisito (Converter `.xlsx` para Planilha Google nativa)
A planilha vinculada (`1YjvXnfAauWdV-icBF9WKfA4se3PS4sJf`) foi enviada originalmente como arquivo Excel (`.xlsx`). O `SpreadsheetApp` do Google Apps Script só lê planilhas nativas do Google Sheets:

1. Abra o arquivo no Google Drive / Google Sheets.
2. Clique em **Arquivo > Salvar como Planilha Google**.
3. Use a **nova Planilha Google salva** como base:
   - **Opção A (Recomendada — Script Vinculado):** Dentro da planilha convertida, acesse **Extensões > Apps Script**. O script detectará a planilha ativa automaticamente via `SpreadsheetApp.getActiveSpreadsheet()`.
   - **Opção B (Web App Independente):** Crie um projeto em [script.google.com](https://script.google.com) e atualize `SPREADSHEET_ID` em `Codigo.gs` com o ID da planilha convertida.

### Passo 1 — Criar os Arquivos no Editor do Apps Script
1. No editor do Apps Script, renomeie ou substitua o conteúdo de `Código.gs` pelo conteúdo de **`Codigo.gs`**.
2. Clique em **+** (Adicionar arquivo) > **Script** e crie **`LeitoresPlanilha`** com o conteúdo de **`LeitoresPlanilha.gs`**.
3. Clique em **+** > **HTML** e crie o arquivo **`Dashboard`** (sem `.html` no campo de criação, pois o editor adiciona automaticamente) com o conteúdo de **`Dashboard.html`**.
4. *(Opcional)* Em **Configurações do projeto** (engrenagem), marque **"Mostrar o arquivo de manifesto appsscript.json"** e cole o conteúdo de **`appsscript.json`**.

### Passo 2 — Implantar como Web App
1. Clique em **Implantar > Nova implantação**.
2. Em **Tipo**, selecione **App da Web**.
3. Em **Executar como**: `Eu (seu e-mail)`.
4. Em **Quem pode acessar**: `Qualquer pessoa na organização` (ou `Qualquer pessoa`, conforme necessidade da equipe).
5. Clique em **Implantar**, autorize as permissões solicitadas e abra a URL gerada.

> Se utilizar a **Opção A (Script Vinculado)**, ao reabrir a planilha também aparecerá o menu **💧 Dashboard SAC Palmas > 📊 Abrir Dashboard Interativo** diretamente na barra superior do Google Sheets.
