Attribute VB_Name = "IBD_GerarCaderno"
' @ibd-id coreldraw/caderno-parametrico
' @ibd-titulo Caderno paramétrico
' @ibd-descricao Monta capa e miolo A5 numerado com pauta, grade, pontos ou páginas livres.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, caderno parametrico
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub GerarCaderno()
    On Error GoTo Falha
    Const paginas As Long = 16, passo As Double = 7, tipo As String = "pauta"
    Dim camada As Layer, marca As Shape
    If passo <= 0 Or paginas < 1 Then Exit Sub

    Dim doc As Document, pg As Page, i As Long, x As Double, y As Double
    Set doc = Application.CreateDocument
    doc.Unit = cdrMillimeter

    For i = 0 To paginas
        If i = 0 Then Set pg = doc.ActivePage Else Set pg = doc.AddPages(1)
        pg.Activate
        pg.SetSize 148, 210
        Set camada = pg.ActiveLayer
        If i = 0 Then
            pg.Name = "Capa"
            camada.CreateArtisticText pg.LeftX + 20, pg.CenterY, "Caderno"
        Else
            pg.Name = "Miolo " & i
            camada.CreateArtisticText pg.CenterX, pg.BottomY + 6, CStr(i), , , "Arial", 9
            For y = pg.BottomY + 15 To pg.TopY - 12 Step passo
                If tipo = "pauta" Or tipo = "grade" Then Linha camada, pg.LeftX + 12, y, pg.RightX - 12, y
                If tipo = "pontos" Then
                    For x = pg.LeftX + 12 To pg.RightX - 12 Step passo
                        Set marca = camada.CreateEllipse2(x, y, 0.2)
                        marca.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 40)
                        marca.Outline.SetNoOutline
                    Next x
                End If
            Next y
            If tipo = "grade" Then
                For x = pg.LeftX + 12 To pg.RightX - 12 Step passo
                    Linha camada, x, pg.BottomY + 15, x, pg.TopY - 12
                Next x
            End If
        End If
    Next i
    Exit Sub
Falha:
    Debug.Print "GerarCaderno: " & Err.Description
End Sub

Private Sub Linha(ByVal camada As Layer, ByVal x As Double, ByVal y As Double, ByVal xf As Double, ByVal yf As Double)
    Dim s As Shape
    Set s = camada.CreateLineSegment(x, y, xf, yf)
    s.Outline.SetProperties Width:=0.08, Color:=CreateCMYKColor(0, 0, 0, 100)
End Sub
