Attribute VB_Name = "IBD_PreflightRapido"
' @ibd-id coreldraw/preflight-express
' @ibd-titulo Preflight rápido
' @ibd-descricao Corrige pretos compostos finos e converte textos em curvas numa cópia CDR.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, preflight express
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub PreflightRapido()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim pasta As String, copia As Document, p As Page, arquivo As String
    If doc.Dirty Or LCase$(Right$(doc.FullFileName, 4)) <> ".cdr" Then Err.Raise 5, , "Salve o CDR primeiro."
    pasta = NovaPasta(doc)
    arquivo = pasta & "preflight.cdr"
    FileCopy doc.FullFileName, arquivo
    Set copia = Application.OpenDocument(arquivo)
    For Each p In copia.Pages
        p.Activate
        Corrigir p.Shapes
    Next p
    copia.Save
    Exit Sub
Falha:
    Debug.Print "PreflightRapido: " & Err.Description
End Sub

Private Function Composto(ByVal c As Color) As Boolean
    If c.Type <> cdrColorCMYK Then Exit Function
    Composto = c.CMYKBlack >= 85 And c.CMYKCyan + c.CMYKMagenta + c.CMYKYellow > 0
End Function

Private Sub Corrigir(ByVal itens As Shapes)
    Dim i As Long, s As Shape, pc As PowerClip
    For i = itens.Count To 1 Step -1
        Set s = itens(i)
        If s.Layer.Editable And Not s.Locked Then
            If s.Type = cdrGroupShape Then
                Corrigir s.Shapes
            Else
                Set pc = Nothing
                On Error Resume Next
                Set pc = s.PowerClip
                On Error GoTo 0
                If Not pc Is Nothing Then Corrigir pc.Shapes
                If s.CanHaveOutline Then
                    If s.Outline.Type <> cdrNoOutline Then
                        If Application.ConvertUnits(s.Outline.Width, ActiveDocument.Unit, cdrPoint) <= 0.5 Then
                            If Composto(s.Outline.Color) Then s.Outline.Color.CMYKAssign 0, 0, 0, 100
                        End If
                    End If
                End If
                If s.Type = cdrTextShape Then
                    If s.Text.Story.Size > 0 And s.Text.Story.Size <= 10 And s.Fill.Type = cdrUniformFill Then
                        If Composto(s.Fill.UniformColor) Then s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100)
                    End If
                    s.ConvertToCurves
                End If
            End If
        End If
    Next i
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
