Attribute VB_Name = "SepararPorColuna"
Option Explicit

' Separa a aba ativa em vários arquivos, um para cada valor de uma coluna.
' Exemplo: uma base de vendas com a coluna "Vendedor" vira um arquivo por vendedor.
' A primeira linha precisa ser o cabeçalho.
'
' Como usar: Alt+F11 > Arquivo > Importar arquivo > escolha este .bas
' Abra a aba que quer separar e rode a macro SepararAbaPorColuna (Alt+F8).

Sub SepararAbaPorColuna()
    Dim ws As Worksheet, wbNovo As Workbook
    Dim colTxt As String, col As Long, ultLin As Long, ultCol As Long, r As Long
    Dim valores As Object, k As Variant, pasta As String, nomeArq As String
    Dim qtd As Long

    Set ws = ActiveSheet
    If ws.AutoFilterMode Then ws.AutoFilterMode = False

    ultLin = ws.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row
    ultCol = ws.Cells.Find("*", SearchOrder:=xlByColumns, SearchDirection:=xlPrevious).Column
    If ultLin < 2 Then MsgBox "A aba não tem dados abaixo do cabeçalho.", vbExclamation: Exit Sub

    colTxt = InputBox("Separar por qual coluna? Digite a letra (ex.: C) ou o nome do cabeçalho.", "Separar planilha")
    If colTxt = "" Then Exit Sub
    col = AcharColuna(ws, colTxt, ultCol)
    If col = 0 Then MsgBox "Não achei a coluna """ & colTxt & """.", vbExclamation: Exit Sub

    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = "Onde salvar os arquivos?"
        If .Show <> -1 Then Exit Sub
        pasta = .SelectedItems(1)
    End With
    If Right(pasta, 1) <> Application.PathSeparator Then pasta = pasta & Application.PathSeparator

    Set valores = CreateObject("Scripting.Dictionary")
    For r = 2 To ultLin
        k = CStr(ws.Cells(r, col).Value)
        If Not valores.Exists(k) Then valores.Add k, 1
    Next r

    Application.ScreenUpdating = False
    Application.DisplayAlerts = False

    For Each k In valores.Keys
        ws.Range(ws.Cells(1, 1), ws.Cells(ultLin, ultCol)).AutoFilter Field:=col, _
            Criteria1:=IIf(k = "", "=", k)
        Set wbNovo = Workbooks.Add(xlWBATWorksheet)
        ws.Range(ws.Cells(1, 1), ws.Cells(ultLin, ultCol)).SpecialCells(xlCellTypeVisible).Copy
        wbNovo.Sheets(1).Range("A1").PasteSpecial xlPasteValuesAndNumberFormats
        wbNovo.Sheets(1).Range("A1").PasteSpecial xlPasteColumnWidths
        wbNovo.Sheets(1).Rows(1).Font.Bold = True
        Application.CutCopyMode = False

        nomeArq = LimparNome(IIf(k = "", "(vazio)", CStr(k)))
        wbNovo.SaveAs pasta & nomeArq & ".xlsx", FileFormat:=xlOpenXMLWorkbook
        wbNovo.Close False
        qtd = qtd + 1
    Next k

    ws.AutoFilterMode = False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
    MsgBox qtd & " arquivo(s) criados em:" & vbCrLf & pasta, vbInformation
End Sub

Private Function AcharColuna(ws As Worksheet, ByVal txt As String, ultCol As Long) As Long
    Dim c As Long
    txt = Trim(txt)
    If Len(txt) <= 3 And Not IsNumeric(txt) Then
        On Error Resume Next
        AcharColuna = ws.Range(txt & "1").Column
        On Error GoTo 0
        If AcharColuna > 0 And AcharColuna <= ultCol Then Exit Function
        AcharColuna = 0
    End If
    For c = 1 To ultCol
        If LCase(Trim(ws.Cells(1, c).Value)) = LCase(txt) Then AcharColuna = c: Exit Function
    Next c
End Function

Private Function LimparNome(ByVal s As String) As String
    Dim ch As Variant
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, ch, "-")
    Next ch
    LimparNome = Left(Trim(s), 100)
End Function
