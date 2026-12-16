Attribute VB_Name = "IBD_FecharPDF"
' @ibd-id coreldraw/fechar-pdf
' @ibd-titulo Fechar PDF
' @ibd-descricao Publica o documento inteiro em PDF com opções de texto em curvas e marcas.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, fechar pdf
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub FecharPDF()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim curvas As Boolean
    If Not PedirSimNao("Converter textos em curvas no PDF?", curvas) Then Exit Sub
    Dim marcas As Boolean
    If Not PedirSimNao("Incluir marcas de corte e registro?", marcas) Then Exit Sub
    Dim pasta As String
    pasta = NovaPasta(doc)
    With doc.PDFSettings
        .PublishRange = pdfWholeDocument
        .TextAsCurves = curvas
        .CropMarks = marcas
        .RegistrationMarks = marcas
        .DensitometerScales = False
        .FileInformation = False
    End With
    doc.PublishToPDF pasta & "arte-fechada.pdf"
    MsgBox "PDF salvo em " & pasta, vbInformation, "IBD"
    Exit Sub
Falha:
    MsgBox "FecharPDF: " & Err.Description, vbExclamation, "IBD"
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

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
