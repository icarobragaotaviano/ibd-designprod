Attribute VB_Name = "IBD_MarcasCorteVinco"
' @ibd-id coreldraw/marcas-corte-vinco
' @ibd-titulo Corte e vinco
' @ibd-descricao Marca os cantos e a dobra central fora da sangria da seleção.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, marcas corte vinco
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub MarcasCorteVinco()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Selecione a arte primeiro."
    Dim recuo As Double
    If Not PedirNumero("Distancia entre arte e marcas em mm", recuo, 4, 0, 10000) Then Exit Sub
    Dim comprimento As Double
    If Not PedirNumero("Comprimento da marca em mm", comprimento, 5, 0.01, 10000) Then Exit Sub
    Dim dobra As Boolean
    If Not PedirSimNao("Marcar o vinco central?", dobra) Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "MarcasCorteVinco"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim x As Double, y As Double, w As Double, h As Double, a As Long, b As Long
    Dim cx As Double, cy As Double, marcas As Layer
    ActiveSelectionRange.GetBoundingBox x, y, w, h, False
    Set marcas = pg.CreateLayer("Marcas")
    For a = -1 To 1 Step 2
        cx = x + (a + 1) * w / 2
        For b = -1 To 1 Step 2
            cy = y + (b + 1) * h / 2
            Linha marcas, cx + recuo * a, cy, cx + (recuo + comprimento) * a, cy
            Linha marcas, cx, cy + recuo * b, cx, cy + (recuo + comprimento) * b
        Next b
        cy = y + (a + 1) * h / 2
        If dobra Then Linha marcas, x + w / 2, cy + recuo * a, x + w / 2, cy + (recuo + comprimento * 0.6) * a
    Next a
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "MarcasCorteVinco: " & Err.Description, vbExclamation, "IBD"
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

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
