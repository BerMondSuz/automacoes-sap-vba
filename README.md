# 🤖 Automações SAP com VBA

Macros em VBA (Excel) que automatizam tarefas no **SAP ERP** usando o **SAP GUI Scripting**. As macros leem os dados de planilhas e preenchem as transações do SAP sozinhas, sem precisar digitar linha por linha.

## 📂 Projetos

### 1. [`lancamento-dacte/`](lancamento-dacte) – Lançamento de DACTE (CT-e) na MIRO
Planilha de origem: *Lançamento DACTE VBA – Cliente/Transferência*

| Módulo | O que faz |
|---|---|
| [`Login_SAP.bas`](lancamento-dacte/Login_SAP.bas) | Abre o SAP Logon, conecta ao sistema e faz login com usuário e senha lidos da aba **Login** (células `D6` e `D8`). |
| [`Lancar_Docs.bas`](lancamento-dacte/Lancar_Docs.bas) | Percorre a aba **Lançar** e, para cada linha, lança a fatura de frete na transação **MIRO**: data, referência, valor, IVA, local de negócio, fornecedor, tipo de NF, conta contábil, centro de custo, material, CFOP e número da NF-e. Se o CFOP der erro, troca entre `1352/AA` e `2352/AA` automaticamente. No final, marca a linha como **"Lançado"**. |

### 2. [`extrair-relatorio-sap/`](extrair-relatorio-sap) – Extração de relatório e renomeação de PDFs
Planilha de origem: *Extrair Relatório – SAP*

| Módulo | O que faz |
|---|---|
| [`Extrair_Relatorio.bas`](extrair-relatorio-sap/Extrair_Relatorio.bas) | Abre a transação **SQ00** (SAP Query), executa a consulta filtrando pela data da célula `M2`, exporta o resultado para arquivo e atualiza a consulta *"Protocolo Lançamentos"* da planilha. |
| [`Renomear_PDFs.bas`](extrair-relatorio-sap/Renomear_PDFs.bas) | Na aba **Protocolo**, usa a chave de acesso do CT-e (coluna `K`) para encontrar o PDF numa pasta, copia o arquivo com o novo nome (coluna `J`) e marca **"Encontrado"** ou **"Não Encontrado"** na coluna `L`. |

## 🧰 Requisitos e bibliotecas

| Item | Para quê |
|---|---|
| **Microsoft Excel** (com macros habilitadas, arquivo `.xlsm`) | Rodar o VBA |
| **SAP GUI for Windows** (`saplgpad.exe`) | Cliente SAP usado pelas macros |
| **SAP GUI Scripting** habilitado (no servidor e no cliente: *Opções → Acessibilidade e Scripts → Scripts*) | Permite controlar o SAP via `GetObject("SAPGUI")` |
| **SAP GUI Scripting API** (`sapfewse.ocx`) *(referência opcional)* | Autocompletar/early binding dos objetos `GuiApplication`, `GuiSession` etc. |
| **Windows Script Host Object Model** (`WScript.Shell`) | Esperar/ativar a janela do SAP Logon |
| **Microsoft Scripting Runtime** (`Scripting.FileSystemObject`) | Verificar e copiar os PDFs |

> As macros usam *late binding* (`CreateObject` / `GetObject`), então as referências em **Ferramentas → Referências** do editor VBA são opcionais.

## ▶️ Como usar

1. Abra o Excel e pressione `Alt + F11` para abrir o editor VBA.
2. Vá em **Arquivo → Importar arquivo...** e selecione os arquivos `.bas`.
3. Crie as abas esperadas (`Login`, `Lançar`, `Protocolo`) com as colunas descritas acima.
4. Ajuste os caminhos de pastas e códigos fixos do SAP no código para o seu ambiente.
5. Execute a macro (`Alt + F8`).

> ⚠️ O código depende do ambiente SAP onde foi gravado (IDs de tela, sistema, mandante e caminhos de pastas), então não funciona “de primeira” em outro ambiente sem ajustes.

## 🛠️ Tecnologias

`VBA` · `Excel` · `SAP GUI Scripting` · `SAP ERP (MIRO, SQ00)`

## Autor

Feito por [Bernardo Pereira Monico De Souza](https://github.com/BerMondSuz).
