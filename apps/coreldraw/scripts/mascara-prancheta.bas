Attribute VB_Name = "IBD_MascaraPagina"
' @ibd-id coreldraw/mascara-prancheta
' @ibd-titulo Máscara da página
' @ibd-descricao Envolve os objetos editáveis da página em um PowerClip.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, mascara prancheta
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub MascaraPagina()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "MascaraPagina"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim arte As ShapeRange, quadro As Shape, s As Shape
    Dim x As Double, y As Double, w As Double, h As Double
    Set arte = Application.CreateShapeRange
    For Each s In pg.Shapes
        If s.Layer.Editable And s.Layer.Visible And s.Layer.Printable And Not s.Locked Then
            If s.Type <> cdrGuidelineShape Then arte.Add s
        End If
    Next s
    If arte.Count = 0 Then GoTo Fim
    x = pg.LeftX: y = pg.BottomY: w = pg.SizeWidth: h = pg.SizeHeight
    If w <= 0 Or h <= 0 Then GoTo Fim
    Set quadro = arte(1).Layer.CreateRectangle2(x, y, w, h)
    quadro.Fill.ApplyNoFill
    quadro.Outline.SetNoOutline
    If arte.Count = 1 Then
        arte(1).AddToPowerClip quadro, cdrFalse
    Else
        arte.Group.AddToPowerClip quadro, cdrFalse
    End If
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    Debug.Print "MascaraPagina: " & Err.Description
    Resume Fim
End Sub
