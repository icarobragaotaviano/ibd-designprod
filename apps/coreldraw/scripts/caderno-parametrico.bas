Attribute VB_Name = "IBD_GerarCaderno"
' @ibd-id coreldraw/caderno-parametrico
' @ibd-titulo Caderno paramétrico
' @ibd-descricao Monta capa e miolo A5 numerado com pauta, grade, pontos ou páginas livres.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, caderno parametrico
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub GerarCaderno()
    On Error GoTo Falha
    Dim paginas As Double
    If Not PedirNumero("Quantidade de paginas do miolo", paginas, 16, 1, 500, True) Then Exit Sub
    Dim tipo As String
    If Not Escolher("Tipo do miolo", "pauta|grade|pontos|livre", tipo) Then Exit Sub
    Dim passo As Double
    If tipo <> "livre" Then
        If Not PedirNumero("Espacamento em mm", passo, 7, 2, 100) Then Exit Sub
    Else
        passo = 7
    End If
    Dim camada As Layer, marca As Shape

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
    MsgBox "GerarCaderno: " & Err.Description, vbExclamation, "IBD"
End Sub

Private Sub Linha(ByVal camada As Layer, ByVal x As Double, ByVal y As Double, ByVal xf As Double, ByVal yf As Double)
    Dim s As Shape
    Set s = camada.CreateLineSegment(x, y, xf, yf)
    s.Outline.SetProperties Width:=0.08, Color:=CreateCMYKColor(0, 0, 0, 100)
End Sub

Private Function PedirNumero(ByVal pergunta As String, ByRef valor As Double, ByVal inicial As Double, _
    ByVal minimo As Double, ByVal maximo As Double, Optional ByVal inteiro As Boolean = False) As Boolean
    Dim entrada As String, sep As String
    sep = Mid$(CStr(1.5), 2, 1)
    entrada = CStr(inicial)
    Do
        entrada = Trim$(InputBox(pergunta, "IBD", entrada))
        If entrada = "" Then Exit Function
        entrada = Replace(Replace(entrada, ".", sep), ",", sep)
        If Not entrada Like "*[!0-9.,+-]*" And IsNumeric(entrada) Then
            valor = CDbl(entrada)
            If valor >= minimo And valor <= maximo And (Not inteiro Or Fix(valor) = valor) Then
                PedirNumero = True
                Exit Function
            End If
        End If
        MsgBox "Digite um numero " & IIf(inteiro, "inteiro ", "") & "entre " & minimo & " e " & maximo & ".", vbExclamation, "IBD"
    Loop
End Function

Private Function Escolher(ByVal pergunta As String, ByVal opcoes As String, ByRef valor As String) As Boolean
    Dim itens As Variant, i As Long, menu As String, entrada As String
    itens = Split(opcoes, "|")
    For i = 0 To UBound(itens)
        menu = menu & vbCrLf & (i + 1) & " - " & itens(i)
    Next i
    Do
        entrada = Trim$(InputBox(pergunta & menu, "IBD", "1"))
        If entrada = "" Then Exit Function
        For i = 0 To UBound(itens)
            If entrada = CStr(i + 1) Or StrComp(entrada, itens(i), vbTextCompare) = 0 Then
                valor = itens(i)
                Escolher = True
                Exit Function
            End If
        Next i
        MsgBox "Escolha um numero da lista.", vbExclamation, "IBD"
    Loop
End Function
