Attribute VB_Name = "IBD_MascaraObjeto"
' @ibd-id coreldraw/mascara-objeto
' @ibd-titulo Máscara da seleção
' @ibd-descricao Cria um PowerClip retangular nos limites visíveis da seleção.
' @ibd-app coreldraw
' @ibd-versao 3.0.1
' @ibd-tags coreldraw, vba, mascara objeto
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub MascaraObjeto()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "MascaraObjeto"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim arte As ShapeRange, quadro As Shape
    Dim x As Double, y As Double, w As Double, h As Double
    Set arte = ActiveSelectionRange
    If arte.Count = 0 Then Err.Raise 5, , "Nenhuma arte editavel encontrada."
    arte.GetBoundingBox x, y, w, h, True
    If w <= 0 Or h <= 0 Then Err.Raise 5, , "O recorte precisa de largura e altura."
    Set quadro = arte(1).Layer.CreateRectangle2(x, y, w, h)
    quadro.Fill.ApplyNoFill
    quadro.Outline.SetNoOutline
    arte.AddToPowerClip quadro, cdrFalse
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "MascaraObjeto: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
End Sub
