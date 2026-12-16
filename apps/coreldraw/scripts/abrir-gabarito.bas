Attribute VB_Name = "IBD_AbrirGabarito"
' @ibd-id coreldraw/abrir-gabarito
' @ibd-titulo Abrir gabarito SVG
' @ibd-descricao Escolha um arquivo SVG no seletor de arquivos do CorelDRAW.
' @ibd-app coreldraw
' @ibd-versao 3.0.1
' @ibd-tags coreldraw, vba, abrir gabarito
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub AbrirGabarito()
    On Error GoTo Falha
    Dim pasta As String, arquivo As String, fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Documents.Count > 0 Then pasta = ActiveDocument.FilePath
    If pasta = "" Then pasta = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    arquivo = CorelScriptTools.GetFileBox("SVG (*.svg)|*.svg", "IBD - Abrir gabarito", 0, "", "svg", pasta)
    If arquivo = "" Then Exit Sub
    arquivo = Replace(arquivo, """", "")
    If LCase$(Right$(arquivo, 4)) <> ".svg" Then Err.Raise 5, , "Escolha um SVG."
    If Not fs.FileExists(arquivo) Then Err.Raise 53, , arquivo
    Application.OpenDocument arquivo
    Exit Sub
Falha:
    MsgBox "AbrirGabarito: " & Err.Description, vbExclamation, "IBD"
End Sub
