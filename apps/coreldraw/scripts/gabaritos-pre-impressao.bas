Attribute VB_Name = "IBD_Gabaritos"
' @ibd-id coreldraw/gabaritos-pre-impressao
' @ibd-titulo Gabaritos de pré-impressão
' @ibd-descricao Cria moldes com sangria, margem de segurança e guias de lombada opcional.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, gabaritos pre impressao
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub Gabaritos()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "Gabaritos"
    iniciou = True
    doc.Unit = cdrMillimeter
    Const quantidade As Long = 1, lombada As Double = 0
    Dim pagina As Page, i As Long, m As Variant, quadro As Shape, camada As Layer
    Dim x As Double, y As Double, w As Double, h As Double
    For i = 1 To quantidade
        If i = 1 Then
            Set pagina = pg
        Else
            Set pagina = doc.AddPages(1)
            pagina.SetSize pg.SizeWidth, pg.SizeHeight
        End If
        pagina.Activate
        x = pagina.LeftX: y = pagina.BottomY: w = pagina.SizeWidth: h = pagina.SizeHeight
        Set camada = pagina.CreateLayer("Gabarito")
        camada.Printable = False
        For Each m In Array(-3, 0, 5)
            Set quadro = camada.CreateRectangle2(x + m, y + m, w - 2 * m, h - 2 * m)
            quadro.Fill.ApplyNoFill
            quadro.Outline.SetProperties Width:=0.1, Color:=CreateCMYKColor(100, 0, 0, 0)
        Next m
        If lombada > 0 Then
            x = pagina.CenterX
            pagina.GuidesLayer.CreateGuide x - lombada / 2, y, x - lombada / 2, y + h
            pagina.GuidesLayer.CreateGuide x + lombada / 2, y, x + lombada / 2, y + h
        End If
    Next i
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    Debug.Print "Gabaritos: " & Err.Description
    Resume Fim
End Sub
