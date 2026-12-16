Attribute VB_Name = "IBD_RetanguloPagina"
' @ibd-id coreldraw/retangulo-prancheta
' @ibd-titulo Retângulo da página
' @ibd-descricao Desenha um retângulo sem preenchimento do tamanho da página.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, retangulo prancheta
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub RetanguloPagina()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "RetanguloPagina"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim quadro As Shape
    Set quadro = pg.ActiveLayer.CreateRectangle2(pg.LeftX, pg.BottomY, pg.SizeWidth, pg.SizeHeight)
    quadro.Fill.ApplyNoFill
    quadro.Outline.SetProperties Width:=0.1, Color:=CreateCMYKColor(0, 0, 0, 100)
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    Debug.Print "RetanguloPagina: " & Err.Description
    Resume Fim
End Sub
