Attribute VB_Name = "IBD_AbrirPastaScripts"
' @ibd-id coreldraw/abrir-pasta-scripts
' @ibd-titulo Abrir pasta de macros
' @ibd-descricao Abre a pasta GMS do perfil do CorelDRAW no Explorer.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, abrir pasta scripts
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub AbrirPastaScripts()
    On Error GoTo Falha
    Dim pasta As String, fs As Object
    Set fs = CreateObject("Scripting.FileSystemObject")
    pasta = fs.BuildPath(Application.UserDataPath, "GMS")
    If Not fs.FolderExists(pasta) Then Err.Raise 76, , pasta
    CreateObject("Shell.Application").Open pasta
    Exit Sub
Falha:
    MsgBox "AbrirPastaScripts: " & Err.Description, vbExclamation, "IBD"
End Sub
