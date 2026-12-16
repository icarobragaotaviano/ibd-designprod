Attribute VB_Name = "IBD_FecharPDF"
' @ibd-id coreldraw/fechar-pdf
' @ibd-titulo Fechar PDF
' @ibd-descricao Publica o documento inteiro em PDF com texto em curvas e sem marcas.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, fechar pdf
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub FecharPDF()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim pasta As String
    pasta = NovaPasta(doc)
    With doc.PDFSettings
        .PublishRange = pdfWholeDocument
        .TextAsCurves = True
        .CropMarks = False
        .RegistrationMarks = False
        .DensitometerScales = False
        .FileInformation = False
    End With
    doc.PublishToPDF pasta & "arte-fechada.pdf"
    Exit Sub
Falha:
    Debug.Print "FecharPDF: " & Err.Description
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
