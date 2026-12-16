Attribute VB_Name = "IBD_DeslocarContorno"
' @ibd-id coreldraw/deslocamento-expandir-contorno
' @ibd-titulo Gerar contorno deslocado e expandido
' @ibd-descricao Aplica contorno vetorial deslocado (externo ou interno), separa o efeito em curvas editáveis, limpa preenchimento e aplica traço CMYK.
' @ibd-app coreldraw
' @ibd-versao 3.0.1
' @ibd-tags contorno, deslocamento, offset, separar, faca, coreldraw
' @ibd-doc docs/ferramentas-vetor.md

Option Explicit

Public Sub DeslocarExpandirContorno()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Selecione um objeto vetorial."
    Dim distancia As Double, traco As Double, canto As String, unir As Boolean
    Dim entrada As String, tinta(0 To 3) As Long, resultado As String
    Do
        If Not PedirNumero("Deslocamento em mm" & vbCrLf & "Positivo para fora, negativo para dentro (ex. -1,5).", distancia, 2, -10000, 10000) Then Exit Sub
        If distancia <> 0 Then Exit Do
        MsgBox "Informe uma distancia diferente de zero.", vbExclamation, "IBD"
    Loop
    If Not Escolher("Cantos do contorno", "Redondo|Chanfrado|Reto", canto) Then Exit Sub
    If canto = "Reto" Then canto = "M"
    If Not PedirNumero("Espessura do traco em pontos", traco, 0.25, 0.001, 1000) Then Exit Sub
    entrada = "0,100,0,0"
    Do
        entrada = Trim$(InputBox("Cor CMYK em porcentagem. Separe os quatro valores por virgulas.", "IBD - Contorno", entrada))
        If entrada = "" Then Exit Sub
        If LerCmyk(entrada, tinta) Then Exit Do
        MsgBox "Use quatro numeros inteiros de 0 a 100.", vbExclamation, "IBD"
    Loop
    If ActiveSelectionRange.Count > 1 Then
        If Not PedirSimNao("Criar um unico contorno para a selecao? Nao = um por objeto.", unir) Then Exit Sub
    End If
    resultado = ExecutarDeslocarContorno(distancia, Left$(canto, 1), traco, tinta(0), tinta(1), tinta(2), tinta(3), True, unir)
    If Left$(resultado, 4) = "ERRO" Then MsgBox resultado, vbExclamation, "IBD"
    Exit Sub
Falha:
    MsgBox Err.Description, vbExclamation, "IBD - Contorno"
End Sub

Public Function ExecutarDeslocarContorno( _
    ByVal offsetMm As Double, _
    ByVal codigoCanto As String, _
    ByVal strokePt As Double, _
    ByVal cC As Long, ByVal cM As Long, ByVal cY As Long, ByVal cK As Long, _
    ByVal manterOriginal As Boolean, _
    ByVal unificarFormas As Boolean) As String

    Dim doc As Document
    Dim origUnit As cdrUnit
    Dim srOrig As ShapeRange
    Dim srAlvos As ShapeRange
    Dim direcao As cdrContourDirection
    Dim cantoContorno As cdrContourCornerType
    Dim cantoTraco As cdrOutlineLineJoin
    Dim s As Shape
    Dim eff As Effect
    Dim sepRange As ShapeRange
    Dim outShapes As ShapeRange
    Dim colContorno As Color
    Dim grupoIniciado As Boolean
    Dim shapeUnificada As Shape
    Dim strokeMm As Double
    Dim gerados As Long, antes As Long, total As Long

    If Documents.Count = 0 Then
        ExecutarDeslocarContorno = "ERRO: Abra um documento antes de executar."
        Exit Function
    End If

    Set doc = ActiveDocument
    If ActiveSelectionRange.Count = 0 Then
        ExecutarDeslocarContorno = "ERRO: Selecione pelo menos um objeto vetorial."
        Exit Function
    End If
    If offsetMm = 0# Then
        ExecutarDeslocarContorno = "ERRO: Informe um deslocamento diferente de zero."
        Exit Function
    End If
    If strokePt <= 0# Then
        ExecutarDeslocarContorno = "ERRO: A espessura do contorno deve ser maior que zero."
        Exit Function
    End If

    direcao = IIf(offsetMm > 0#, cdrContourOutside, cdrContourInside)
    Select Case UCase$(Trim$(codigoCanto))
        Case "R"
            cantoContorno = cdrContourCornerRound
            cantoTraco = cdrOutlineRoundLineJoin
        Case "C"
            cantoContorno = cdrContourCornerBevel
            cantoTraco = cdrOutlineBevelLineJoin
        Case Else
            cantoContorno = cdrContourCornerMiteredOffsetBevel
            cantoTraco = cdrOutlineMiterLineJoin
    End Select

    origUnit = doc.Unit
    On Error GoTo ErrHandler
    doc.Unit = cdrMillimeter
    strokeMm = Application.ConvertUnits(strokePt, cdrPoint, cdrMillimeter)
    doc.BeginCommandGroup "IBD: Deslocamento + Contorno"
    grupoIniciado = True

    Set srOrig = ActiveSelectionRange
    Set outShapes = Application.CreateShapeRange
    Set colContorno = CreateCMYKColor(cC, cM, cY, cK)

    Set srAlvos = Application.CreateShapeRange
    If unificarFormas And srOrig.Count > 1 Then
        Set shapeUnificada = UnificarFormasSeguro(srOrig)
        If Not shapeUnificada Is Nothing Then
            srAlvos.Add shapeUnificada
        Else
            Err.Raise 5, , "Nao foi possivel unificar. Tente um contorno por objeto."
        End If
    Else
        For Each s In srOrig
            srAlvos.Add s
        Next s
    End If

    total = srAlvos.Count
    gerados = 0
    For Each s In srAlvos
        antes = outShapes.Count
        Set eff = CriarContornoSeguro(s, direcao, Abs(offsetMm), colContorno, cantoContorno)
        If Not eff Is Nothing Then
            Set sepRange = eff.Separate
            If Not sepRange Is Nothing Then
                ConfigurarContornosSep sepRange, s.StaticID, strokeMm, colContorno, cantoTraco, outShapes
            End If
        Else
            ' Se o efeito nao estiver disponivel, deslocar a curva mantendo os mesmos cantos.
            ContornarCurva s, direcao, Abs(offsetMm), cantoContorno, strokeMm, colContorno, cantoTraco, outShapes
        End If
        If outShapes.Count > antes Then gerados = gerados + 1
    Next s

    If Not shapeUnificada Is Nothing Then
        On Error Resume Next
        shapeUnificada.Delete
        On Error GoTo ErrHandler
    End If
    If Not manterOriginal And gerados = total And gerados > 0 Then
        srOrig.Delete
    End If

    If outShapes.Count > 0 Then
        outShapes.CreateSelection
    Else
        srOrig.CreateSelection
    End If

    doc.EndCommandGroup
    grupoIniciado = False
    doc.Unit = origUnit

    If gerados < total And gerados > 0 Then
        ExecutarDeslocarContorno = "ERRO: Apenas " & gerados & " de " & total & " objetos receberam contorno."
    ElseIf outShapes.Count = 0 Then
        ExecutarDeslocarContorno = "ERRO: Nenhum contorno pode ser gerado (verifique se o objeto e vetorial ou se o recuo negativo e maior que a forma)."
    Else
        ExecutarDeslocarContorno = outShapes.Count & " contorno(s) deslocado(s) gerado(s) (" & Format$(offsetMm, "0.0") & " mm)."
    End If
    Exit Function

ErrHandler:
    Dim descErro As String
    descErro = Err.Description
    On Error Resume Next
    If Not shapeUnificada Is Nothing Then shapeUnificada.Delete
    If grupoIniciado Then doc.EndCommandGroup
    doc.Unit = origUnit
    ExecutarDeslocarContorno = "ERRO: Erro ao gerar contorno deslocado: " & descErro
End Function

Private Function UnificarFormasSeguro(ByVal srOrig As ShapeRange) As Shape
    Dim dupRange As ShapeRange
    Dim unif As Shape
    Dim idxW As Long

    ' Primeiro tenta CreateBoundary (funciona inclusive com grupos e textos sem falhar)
    On Error Resume Next
    Dim fonte As Object
    Set fonte = srOrig
    Set unif = fonte.CreateBoundary(0#, 0#, True, False)
    If Err.Number = 0 And Not unif Is Nothing Then
        On Error GoTo 0
        Set UnificarFormasSeguro = unif
        Exit Function
    End If
    Err.Clear

    ' Fallback para versoes mais antigas: duplicar e Weld sequencial
    Set dupRange = srOrig.Duplicate(0#, 0#)
    If dupRange Is Nothing Then Exit Function
    If dupRange.Count = 0 Then
        On Error GoTo 0
        Exit Function
    End If
    Set unif = dupRange(1)
    For idxW = 2 To dupRange.Count
        Set unif = unif.Weld(dupRange(idxW))
        If Err.Number <> 0 Then
            Err.Clear
            dupRange.Delete
            Set unif = Nothing
            Exit For
        End If
    Next idxW
    On Error GoTo 0
    Set UnificarFormasSeguro = unif
End Function

Private Function CriarContornoSeguro( _
    ByVal s As Object, _
    ByVal direcao As cdrContourDirection, _
    ByVal distMm As Double, _
    ByVal colDummy As Color, _
    ByVal cantoContorno As cdrContourCornerType) As Effect

    On Error Resume Next
    Set CriarContornoSeguro = s.CreateContour(direcao, distMm, 1, cdrDirectFountainFillBlend, _
        colDummy, colDummy, , 0, 0, cdrContourSquareCap, cantoContorno, 4#)
End Function

Private Sub ContornarCurva(ByVal s As Shape, ByVal direcao As cdrContourDirection, _
    ByVal distancia As Double, ByVal canto As cdrContourCornerType, ByVal traco As Double, _
    ByVal cor As Color, ByVal juncao As cdrOutlineLineJoin, ByVal destino As ShapeRange)
    Dim fonte As Object, perfil As Curve, item As Shape
    On Error GoTo Falha
    Set fonte = s.DisplayCurve
    If fonte Is Nothing Then Exit Sub
    Set perfil = fonte.Contour(distancia, direcao, cdrContourSquareCap, canto, 4#)
    If perfil Is Nothing Then Exit Sub
    If perfil.SubPaths.Count = 0 Then Exit Sub
    Set item = s.Layer.CreateCurve(perfil)
    item.Fill.ApplyNoFill
    item.Outline.SetProperties Width:=traco, Color:=cor, LineJoin:=juncao
    destino.Add item
    Exit Sub
Falha:
    On Error Resume Next
    If Not item Is Nothing Then item.Delete
End Sub

Private Sub ConfigurarContornosSep( _
    ByVal rng As ShapeRange, _
    ByVal idOriginal As Long, _
    ByVal strokeMm As Double, _
    ByVal cor As Color, _
    ByVal cantoTraco As cdrOutlineLineJoin, _
    ByVal destino As ShapeRange)

    Dim item As Shape
    Dim subRng As ShapeRange

    For Each item In rng
        If item.StaticID <> idOriginal Then
            If item.Type = cdrGroupShape Then
                Set subRng = item.UngroupEx
                ConfigurarContornosSep subRng, idOriginal, strokeMm, cor, cantoTraco, destino
            Else
                If item.CanHaveFill Then item.Fill.ApplyNoFill
                If item.CanHaveOutline Then
                    item.Outline.SetProperties Width:=strokeMm, Color:=cor, LineJoin:=cantoTraco
                    destino.Add item
                End If
            End If
        End If
    Next item
End Sub

Private Function LerCmyk(ByVal texto As String, ByRef saida() As Long) As Boolean
    Dim partes As Variant
    Dim i As Long
    Dim v As Long

    partes = Split(Replace(texto, ";", ","), ",")
    If UBound(partes) <> 3 Then
        LerCmyk = False
        Exit Function
    End If
    For i = 0 To 3
        If Len(Trim$(partes(i))) = 0 Or Len(Trim$(partes(i))) > 3 Or Trim$(partes(i)) Like "*[!0-9]*" Then
            LerCmyk = False
            Exit Function
        End If
        v = CLng(Val(Trim$(partes(i))))
        If v < 0 Or v > 100 Then
            LerCmyk = False
            Exit Function
        End If
        saida(i) = v
    Next i
    LerCmyk = True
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

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
