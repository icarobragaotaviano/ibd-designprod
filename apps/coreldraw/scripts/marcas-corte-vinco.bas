Attribute VB_Name = "IBD_MarcasCorteVinco"
' @ibd-id coreldraw/marcas-corte-vinco
' @ibd-titulo Corte e vinco
' @ibd-descricao Marca os cantos e a dobra central fora da sangria da seleção.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, marcas corte vinco
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub MarcasCorteVinco()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "MarcasCorteVinco"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim x As Double, y As Double, w As Double, h As Double, a As Long, b As Long
    Dim cx As Double, cy As Double, marcas As Layer
    If ActiveSelectionRange.Count = 0 Then GoTo Fim
    ActiveSelectionRange.GetBoundingBox x, y, w, h, False
    Set marcas = pg.CreateLayer("Marcas")
    For a = -1 To 1 Step 2
        cx = x + (a + 1) * w / 2
        For b = -1 To 1 Step 2
            cy = y + (b + 1) * h / 2
            Linha marcas, cx + 4 * a, cy, cx + 9 * a, cy
            Linha marcas, cx, cy + 4 * b, cx, cy + 9 * b
        Next b
        cy = y + (a + 1) * h / 2
        Linha marcas, x + w / 2, cy + 4 * a, x + w / 2, cy + 7 * a
    Next a
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    Debug.Print "MarcasCorteVinco: " & Err.Description
    Resume Fim
End Sub

Private Sub Linha(ByVal camada As Layer, ByVal x As Double, ByVal y As Double, ByVal xf As Double, ByVal yf As Double)
    Dim s As Shape
    Set s = camada.CreateLineSegment(x, y, xf, yf)
    s.Outline.SetProperties Width:=0.08, Color:=CreateCMYKColor(0, 0, 0, 100)
End Sub
