Attribute VB_Name = "IBD_EstruturaCalendario"
' @ibd-id coreldraw/estruturas-calendario
' @ibd-titulo Estrutura de calendário
' @ibd-descricao Desenha faca, vincos e encaixe de uma base de mesa com largura ajustável.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, estruturas calendario
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub EstruturaCalendario()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim w As Double
    If Not PedirNumero("Largura da face em mm", w, 210, 55, 10000) Then Exit Sub
    Dim face As Double
    If Not PedirNumero("Altura da face em mm", face, 150, 10, 10000) Then Exit Sub
    Dim baseMm As Double
    If Not PedirNumero("Profundidade da base em mm", baseMm, 60, 1, 10000) Then Exit Sub
    Dim aba As Double
    If Not PedirNumero("Altura da aba de encaixe em mm", aba, 15, 6, 10000) Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "EstruturaCalendario"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim faca As Layer, vinco As Layer, x As Double, y As Double, h As Double
    Dim s As Shape, nivel As Variant, curva As Curve, perfil As SubPath
    h = face * 2 + baseMm
    Set faca = pg.CreateLayer("Corte")
    Set vinco = pg.CreateLayer("Vinco")
    x = pg.CenterX - w / 2: y = pg.CenterY - (h + aba) / 2
    Set curva = doc.CreateCurve
    Set perfil = curva.CreateSubPath(x, y)
    perfil.AppendLineSegment x + w, y
    perfil.AppendLineSegment x + w, y + h
    perfil.AppendLineSegment x + w / 2 + 25, y + h
    perfil.AppendLineSegment x + w / 2 + 25, y + h + aba
    perfil.AppendLineSegment x + w / 2 - 25, y + h + aba
    perfil.AppendLineSegment x + w / 2 - 25, y + h
    perfil.AppendLineSegment x, y + h
    perfil.Closed = True
    Set s = faca.CreateCurve(curva)
    s.Fill.ApplyNoFill
    s.Outline.SetProperties Width:=0.08, Color:=CreateCMYKColor(0, 100, 0, 0)
    Set s = faca.CreateLineSegment(x + w / 2 - 26, y + 5, x + w / 2 + 26, y + 5)
    s.Outline.SetProperties Width:=0.08, Color:=CreateCMYKColor(0, 100, 0, 0)
    For Each nivel In Array(face, 2 * face, 2 * face + baseMm / 2)
        Linha vinco, x, y + nivel, x + w, y + nivel
    Next nivel
    Linha vinco, x + w / 2 - 25, y + h, x + w / 2 + 25, y + h
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "EstruturaCalendario: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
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
