Attribute VB_Name = "IBD_CriarRemendoAdesivo"
' @ibd-id coreldraw/remendo-adesivo
' @ibd-titulo Remendo de adesivo
' @ibd-descricao Recorta uma cópia da seleção em novo documento, incluindo margem.
' @ibd-app coreldraw
' @ibd-versao 3.0.1
' @ibd-tags coreldraw, vba, remendo adesivo
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub CriarRemendoAdesivo()
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim selecionados As ShapeRange
    Set selecionados = ActiveSelectionRange
    If selecionados.Count = 0 Then
        MsgBox "Selecione toda a arte da pagina que deve aparecer no remendo.", vbExclamation, "IBD"
        Exit Sub
    End If

    Dim medida(0 To 4) As Double
    If Not PedirNumero("X a partir da esquerda em mm", medida(0), 10, 0, 45000) Then Exit Sub
    If Not PedirNumero("Y a partir do topo em mm", medida(1), 10, 0, 45000) Then Exit Sub
    If Not PedirNumero("Largura em mm", medida(2), 50, 0.01, 45000) Then Exit Sub
    If Not PedirNumero("Altura em mm", medida(3), 30, 0.01, 45000) Then Exit Sub
    If Not PedirNumero("Margem em mm", medida(4), 3, 0, 45000) Then Exit Sub
    On Error GoTo Invalido
    Dim fonte As Document, pgFonte As Page, unidade As cdrUnit, w As Double, h As Double
    Set fonte = ActiveDocument
    Set pgFonte = ActivePage
    unidade = fonte.Unit
    w = EmMm(pgFonte.SizeWidth, unidade)
    h = EmMm(pgFonte.SizeHeight, unidade)
    If medida(0) + medida(2) > w + 0.000001 Or medida(1) + medida(3) > h + 0.000001 Then GoTo Invalido

    Dim x As Double, y As Double, finalW As Double, finalH As Double
    x = Maior(0, medida(0) - medida(4))
    y = Maior(0, medida(1) - medida(4))
    finalW = Menor(w, medida(0) + medida(2) + medida(4)) - x
    finalH = Menor(h, medida(1) + medida(3) + medida(4)) - y

    Dim originalX As Double, originalY As Double, bbW As Double, bbH As Double
    selecionados.GetBoundingBox originalX, originalY, bbW, bbH, False
    originalX = EmMm(originalX - pgFonte.LeftX, unidade)
    originalY = EmMm(originalY - pgFonte.BottomY, unidade)

    Dim copia As Document, folha As Page, arte As ShapeRange, clipe As Shape, px As Double, py As Double
    On Error GoTo Falha
    Set copia = selecionados.CreateDocumentFrom(False)
    copia.Unit = cdrMillimeter
    Set folha = copia.ActivePage
    folha.SetSize finalW, finalH
    Set arte = folha.Shapes.All
    If arte.Count = 0 Then Err.Raise 5, , "A copia ficou vazia."
    arte.GetBoundingBox px, py, bbW, bbH, False
    arte.Move folha.LeftX + originalX - x - px, folha.BottomY + originalY - (h - y - finalH) - py
    Set clipe = folha.ActiveLayer.CreateRectangle2(folha.LeftX, folha.BottomY, finalW, finalH)
    clipe.Fill.ApplyNoFill
    clipe.Outline.SetNoOutline
    arte.AddToPowerClip clipe, cdrFalse
    MsgBox "Remendo editavel criado. X " & Round(x, 3) & " / Y " & Round(y, 3) & " mm. Formato " & Round(finalW, 3) & " x " & Round(finalH, 3) & " mm.", vbInformation, "IBD"
    Exit Sub
Invalido:
    MsgBox "Revise os valores. O dano precisa caber na pagina de origem.", vbInformation, "IBD"
    Exit Sub
Falha:
    Dim aviso As String
    aviso = Err.Description
    On Error Resume Next
    If Not copia Is Nothing Then
        copia.Dirty = False
        copia.Close
    End If
    fonte.Activate
    MsgBox aviso, vbInformation, "IBD"
End Sub

Private Function EmMm(ByVal n As Double, ByVal u As cdrUnit) As Double
    EmMm = Application.ConvertUnits(n, u, cdrMillimeter)
End Function

Private Function Menor(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Menor = a Else Menor = b
End Function

Private Function Maior(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Maior = a Else Maior = b
End Function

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
