Attribute VB_Name = "IBD_ExportarPaginas"
' @ibd-id coreldraw/exportar-pranchetas
' @ibd-titulo Exportar páginas
' @ibd-descricao Salva cada página em PNG, JPG ou PDF em uma pasta nova ao lado do CDR.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, exportar pranchetas
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ExportarPaginas()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Const formato As String = "png"
    Dim pasta As String, arquivo As String, p As Page, filtro As ExportFilter
    Dim nome As String, caractere As Variant, intervaloAnterior As Long
    pasta = NovaPasta(doc)
    intervaloAnterior = doc.PDFSettings.PublishRange
    On Error GoTo Restaurar
    For Each p In doc.Pages
        p.Activate
        nome = p.Name
        For Each caractere In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
            nome = Replace(nome, caractere, "_")
        Next caractere
        arquivo = pasta & Format$(p.Index, "000") & "-" & nome & "." & formato
        Select Case formato
            Case "png"
                Set filtro = doc.ExportBitmap(arquivo, cdrPNG, cdrCurrentPage, cdrRGBColorImage, 0, 0, 300, 300, cdrNormalAntiAliasing, False, True)
                filtro.Finish
            Case "jpg"
                Set filtro = doc.ExportBitmap(arquivo, cdrJPEG, cdrCurrentPage, cdrRGBColorImage, 0, 0, 300, 300, cdrNormalAntiAliasing)
                filtro.Finish
            Case "pdf"
                doc.PDFSettings.PublishRange = pdfCurrentPage
                doc.PublishToPDF arquivo
            Case Else
                Err.Raise 5, , "Formato desconhecido."
        End Select
    Next p
Restaurar:
    If Err.Number <> 0 Then Debug.Print Err.Description
    On Error Resume Next
    doc.PDFSettings.PublishRange = intervaloAnterior
    pg.Activate
    Exit Sub
Falha:
    Debug.Print "ExportarPaginas: " & Err.Description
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
    Debug.Print pasta
End Function
