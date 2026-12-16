Attribute VB_Name = "IBD_AbrirGabarito"
' @ibd-id coreldraw/abrir-gabarito
' @ibd-titulo Abrir gabarito SVG
' @ibd-descricao Abre gabarito.svg ao lado do documento ou na pasta Documentos.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, abrir gabarito
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub AbrirGabarito()
    On Error GoTo Falha
    Dim pasta As String, arquivo As String, fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Documents.Count > 0 Then pasta = ActiveDocument.FilePath
    If pasta = "" Then pasta = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    arquivo = fs.BuildPath(pasta, "gabarito.svg")
    If Not fs.FileExists(arquivo) Then Err.Raise 53, , arquivo
    Application.OpenDocument arquivo
    Exit Sub
Falha:
    Debug.Print "AbrirGabarito: " & Err.Description
End Sub
