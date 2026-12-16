Attribute VB_Name = "IBD_ExportarPaginas"
' @ibd-id coreldraw/exportar-pranchetas
' @ibd-titulo Exportar páginas
' @ibd-descricao Salva cada página em PNG, JPG ou PDF em uma pasta nova ao lado do CDR.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, exportar pranchetas
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ExportarPaginas()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim formato As String
    If Not Escolher("Formato das paginas", "png|jpg|pdf", formato) Then Exit Sub
    Dim dpi As Double, todas As Boolean
    If formato <> "pdf" Then
        If Not PedirNumero("Resolucao em dpi", dpi, 300, 1, 2400, True) Then Exit Sub
    End If
    If doc.Pages.Count > 1 Then
        If Not PedirSimNao("Exportar todas as paginas? Nao = apenas a ativa.", todas) Then Exit Sub
    End If
    Dim pasta As String, arquivo As String, p As Page, filtro As ExportFilter
    Dim nome As String, caractere As Variant, intervaloAnterior As Long
    pasta = NovaPasta(doc)
    intervaloAnterior = doc.PDFSettings.PublishRange
    On Error GoTo Restaurar
    For Each p In doc.Pages
        If Not todas And p.Index <> pg.Index Then GoTo Proxima
        p.Activate
        nome = p.Name
        For Each caractere In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
            nome = Replace(nome, caractere, "_")
        Next caractere
        arquivo = pasta & Format$(p.Index, "000") & "-" & nome & "." & formato
        Select Case formato
            Case "png"
                Set filtro = doc.ExportBitmap(arquivo, cdrPNG, cdrCurrentPage, cdrRGBColorImage, 0, 0, CLng(dpi), CLng(dpi), cdrNormalAntiAliasing, False, True)
                filtro.Finish
            Case "jpg"
                Set filtro = doc.ExportBitmap(arquivo, cdrJPEG, cdrCurrentPage, cdrRGBColorImage, 0, 0, CLng(dpi), CLng(dpi), cdrNormalAntiAliasing)
                filtro.Finish
            Case "pdf"
                doc.PDFSettings.PublishRange = pdfCurrentPage
                doc.PublishToPDF arquivo
            Case Else
                Err.Raise 5, , "Formato desconhecido."
        End Select
Proxima:
    Next p
    MsgBox "Paginas salvas em " & pasta, vbInformation, "IBD"
Restaurar:
    If Err.Number <> 0 Then MsgBox Err.Description, vbExclamation, "IBD"
    On Error Resume Next
    doc.PDFSettings.PublishRange = intervaloAnterior
    pg.Activate
    Exit Sub
Falha:
    MsgBox "ExportarPaginas: " & Err.Description, vbExclamation, "IBD"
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

Private Function PedirNumero(ByVal pergunta As String, ByRef valor As Double, ByVal inicial As Double, _
    ByVal minimo As Double, ByVal maximo As Double, Optional ByVal inteiro As Boolean = False) As Boolean
    Dim entrada As String, sep As String
    sep = Mid$(CStr(1.5), 2, 1)
    entrada = CStr(inicial)
    Do
        entrada = Trim$(InputBox(pergunta, "IBD", entrada))
        If entrada = "" Then Exit Function
        entrada = Replace(Replace(entrada, ".", sep), ",", sep)
        If Not entrada Like "*[!0-9.,+-]*" And IsNumeric(entrada) Then
            valor = CDbl(entrada)
            If valor >= minimo And valor <= maximo And (Not inteiro Or Fix(valor) = valor) Then
                PedirNumero = True
                Exit Function
            End If
        End If
        MsgBox "Digite um numero " & IIf(inteiro, "inteiro ", "") & "entre " & minimo & " e " & maximo & ".", vbExclamation, "IBD"
    Loop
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

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
