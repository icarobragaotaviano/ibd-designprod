Attribute VB_Name = "IBD_Gabaritos"
' @ibd-id coreldraw/gabaritos-pre-impressao
' @ibd-titulo Gabaritos de pré-impressão
' @ibd-descricao Cria moldes com sangria, margem de segurança e guias de lombada opcional.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, gabaritos pre impressao
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub Gabaritos()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim quantidade As Double
    If Not PedirNumero("Quantidade de paginas incluindo a ativa", quantidade, 1, 1, 500, True) Then Exit Sub
    Dim lombada As Double
    If Not PedirNumero("Lombada em mm (0 = sem lombada)", lombada, 0, 0, 10000) Then Exit Sub
    Dim sangria As Double
    If Not PedirNumero("Sangria em mm", sangria, 3, 0, 10000) Then Exit Sub
    Dim margem As Double
    If Not PedirNumero("Margem de seguranca em mm", margem, 5, 0, 10000) Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "Gabaritos"
    iniciou = True
    doc.Unit = cdrMillimeter
    If 2 * margem >= pg.SizeWidth Or 2 * margem >= pg.SizeHeight Or lombada >= pg.SizeWidth Then Err.Raise 5, , "Medidas maiores que a pagina."
    Dim pagina As Page, i As Long, camada As Layer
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
        DesenharQuadro camada, x, y, w, h, 0
        If sangria > 0 Then DesenharQuadro camada, x, y, w, h, -sangria
        If margem > 0 Then DesenharQuadro camada, x, y, w, h, margem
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
    MsgBox "Gabaritos: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
End Sub

Private Sub DesenharQuadro(ByVal camada As Layer, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal m As Double)
    Dim quadro As Shape
    Set quadro = camada.CreateRectangle2(x + m, y + m, w - 2 * m, h - 2 * m)
    quadro.Fill.ApplyNoFill
    quadro.Outline.SetProperties Width:=0.1, Color:=CreateCMYKColor(100, 0, 0, 0)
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
