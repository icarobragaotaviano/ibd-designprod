Attribute VB_Name = "IBD_ExportarCorte"
' @ibd-id coreldraw/exportar-corte
' @ibd-titulo Exportar corte
' @ibd-descricao Exporta a seleção de curvas fechadas em SVG ou DXF.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, exportar corte
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ExportarCorte()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim formato As String
    If Not Escolher("Formato de corte", "svg|dxf", formato) Then Exit Sub
    Dim pasta As String
    Validar ActiveSelectionRange
    pasta = NovaPasta(doc)
    Select Case formato
        Case "svg": doc.Export pasta & "corte.svg", cdrSVG, cdrSelection
        Case "dxf": doc.Export pasta & "corte.dxf", cdrDXF, cdrSelection
        Case Else: Err.Raise 5, , "Formato desconhecido."
    End Select
    MsgBox "Corte salvo em " & pasta, vbInformation, "IBD"
    Exit Sub
Falha:
    MsgBox "ExportarCorte: " & Err.Description, vbExclamation, "IBD"
End Sub

Private Sub Validar(ByVal itens As ShapeRange)
    Dim s As Shape, caminho As SubPath
    If itens.Count = 0 Then Err.Raise 5, , "Selecione curvas fechadas."
    For Each s In itens
        If s.Type <> cdrCurveShape Then Err.Raise 5, , "Converta a selecao em curvas."
        For Each caminho In s.Curve.SubPaths
            If Not caminho.Closed Then Err.Raise 5, , "Curva aberta."
        Next caminho
    Next s
End Sub
Private Function NovaPasta(ByVal doc As Document) As String
    Dim fs As Object, pasta As String, nome As String, i As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Len(doc.FilePath) = 0 Then Err.Raise 5, , "Salve o CDR antes de exportar."
    nome = fs.BuildPath(doc.FilePath, "IBD-" & Format$(Now, "yyyymmdd-hhnnss"))
    pasta = nome
    Do While fs.FolderExists(pasta)
        i = i + 1
        pasta = nome & "-" & i
    Loop
    fs.CreateFolder pasta
    NovaPasta = pasta & "\"
End Function

Private Function Escolher(ByVal pergunta As String, ByVal opcoes As String, ByRef valor As String) As Boolean
    Dim itens As Variant, i As Long, menu As String, entrada As String
    itens = Split(opcoes, "|")
    For i = 0 To UBound(itens)
        menu = menu & vbCrLf & (i + 1) & " - " & itens(i)
    Next i
    Do
        entrada = Trim$(InputBox(pergunta & menu, "IBD", "1"))
        If entrada = "" Then Exit Function
        For i = 0 To UBound(itens)
            If entrada = CStr(i + 1) Or StrComp(entrada, itens(i), vbTextCompare) = 0 Then
                valor = itens(i)
                Escolher = True
                Exit Function
            End If
        Next i
        MsgBox "Escolha um numero da lista.", vbExclamation, "IBD"
    Loop
End Function
