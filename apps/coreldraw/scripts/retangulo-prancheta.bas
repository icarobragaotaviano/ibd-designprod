Attribute VB_Name = "IBD_RetanguloPagina"
' @ibd-id coreldraw/retangulo-prancheta
' @ibd-titulo Retângulo da página
' @ibd-descricao Desenha um retângulo sem preenchimento do tamanho da página.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, retangulo prancheta
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub RetanguloPagina()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim espessura As Double
    If Not PedirNumero("Espessura do contorno em mm (0 = sem contorno)", espessura, 0.1, 0, 100) Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "RetanguloPagina"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim quadro As Shape
    Set quadro = pg.ActiveLayer.CreateRectangle2(pg.LeftX, pg.BottomY, pg.SizeWidth, pg.SizeHeight)
    quadro.Fill.ApplyNoFill
    If espessura = 0 Then
        quadro.Outline.SetNoOutline
    Else
        quadro.Outline.SetProperties Width:=espessura, Color:=CreateCMYKColor(0, 0, 0, 100)
    End If
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "RetanguloPagina: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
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
