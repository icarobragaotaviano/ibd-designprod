Attribute VB_Name = "IBD_GuiasSelecao"
' @ibd-id coreldraw/guias-selecao-margem
' @ibd-titulo Guias da seleção
' @ibd-descricao Cria quatro guias externas com margem de 3 mm.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, guias selecao margem
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub GuiasSelecao()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "GuiasSelecao"
    iniciou = True
    doc.Unit = cdrMillimeter
    Const margem As Double = 3
    Dim x As Double, y As Double, w As Double, h As Double
    If ActiveSelectionRange.Count = 0 Then GoTo Fim
    ActiveSelectionRange.GetBoundingBox x, y, w, h, True
    With pg.GuidesLayer
        .CreateGuide x - margem, y, x - margem, y + h
        .CreateGuide x + w + margem, y, x + w + margem, y + h
        .CreateGuide x, y - margem, x + w, y - margem
        .CreateGuide x, y + h + margem, x + w, y + h + margem
    End With
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    Debug.Print "GuiasSelecao: " & Err.Description
    Resume Fim
End Sub
