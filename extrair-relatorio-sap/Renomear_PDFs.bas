Attribute VB_Name = "Renomear_PDFs"
Sub Renomear()
'Criando variaveis.
Dim ExcelApp, wb, st, fso, n

' Atribuindo
Set ExcelApp = CreateObject("Excel.Application")
Set fso = CreateObject("Scripting.FileSystemObject")

'Localizando a Pasta aonde está a planilha
Dim Caminho_Planilha
Caminho_Planilha = "C:\Users\bsouza1\OneDrive\Desktop\Relatorio_Geral"

'Localizando a Planilha
Dim Nome_Planilha
Nome_Planilha = "Extrair Relatório - SAP.xlsm"

'Localizando a aba da planilha
Dim Nome_Aba
Set Nome_Aba = Sheets("Protocolo")

'Localizando Colunas que irei utilizar
Dim Coluna_Chave, Coluna_Renomear
Coluna_Chave = "K"
Coluna_Renomear = "J"

'Localizando Pasta de PDF
Dim Pasta_Pdf
Pasta_Pdf = "C:\Users\bsouza1\Gestão de Transportes\CTEs\PDF\07.Julho\"

'Conferindo Número de Linhas que tem na coluna K
Dim Num_Linhas
Num_Linhas = Nome_Aba.Range("K2").End(xlDown).Row

'Criando a pasta que vai ir os pdfs encontrados.
Dim Pasta_Destino
Pasta_Destino = "C:\Users\bsouza1\OneDrive\Desktop\VBA_Renomear\PDF_Encontrado\"

'Concatenando Chave de acesso com .pdf para poder efetuar a busca
For i = 2 To Num_Linhas

Chave = Replace(Trim(Nome_Aba.Range(Coluna_Chave & i).Value), vbCrLf, "")
Chave = Replace(Chave, Chr(160), "")
Chave = Replace(Chave, " ", "")

If Chave <> "" Then
ArquivoPDF = Pasta_Pdf & Chave & ".pdf"
ArquivoPDF_m1 = Pasta_Pdf & Chave & "-m1.pdf"
NovoNome = Trim(Nome_Aba.Range("J" & i).Value)
    
If fso.FileExists(ArquivoPDF) Then
Nome_Aba.Range("L" & i).Value = "Encontrado"
fso.CopyFile ArquivoPDF, Pasta_Destino & NovoNome & ".pdf", True
ElseIf fso.FileExists(ArquivoPDF_m1) Then
Nome_Aba.Range("L" & i).Value = "Encontrado"
fso.CopyFile ArquivoPDF_m1, Pasta_Destino & NovoNome & ".pdf", True
Else
Nome_Aba.Range("L" & i).Value = "Não Encontrado"
End If
End If
Next i

MsgBox "Verificação Completa"
End Sub