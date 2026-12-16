Attribute VB_Name = "IBD_ImpressaoECorte"
' @ibd-id coreldraw/impressao-e-corte
' @ibd-titulo Impressão e corte
' @ibd-descricao Monta arte e faca, cria cruzes de registro e exporta PDF e PLT.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, impressao e corte
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ImpressaoECorte()
    On Error GoTo Falha
    Dim doc As Document, origem As Page, paginaArte As Page, paginaFaca As Page
    Dim unidade As cdrUnit, grupo As Boolean, mudouUnidade As Boolean
    Dim original As Shape, mestre As Shape, copia As Shape
    Dim camadaArte As Layer, camadaFaca As Layer, camadaMarcas As Layer
    Dim efeito As Effect, partes As ShapeRange, parte As Shape, direcao As cdrContourDirection
    Dim n As Long, i As Long, j As Long
    Dim w As Double, h As Double, margem As Double, intervalo As Double, afastamento As Double
    Dim cruzes As Boolean, retangular As Boolean, pt As Double, vermelho As Color, preto As Color
    Dim ax As Double, ay As Double, ar As Double, ab As Double
    Dim fx As Double, fy As Double, fr As Double, fb As Double
    Dim ux As Double, uy As Double, largura As Double, altura As Double
    Dim colunas As Double, linhas As Double, capacidade As Double
    Dim tx As Double, ty As Double, mx As Double, my As Double, cw As Double, ch As Double, mensagem As String

    If Documents.Count = 0 Then Err.Raise 5, , "Abra um documento no CorelDRAW."
    If ActiveSelectionRange.Count <> 1 Then Err.Raise 5, , "Selecione um objeto ou grupo."
    Set doc = ActiveDocument
    Set origem = ActivePage
    Set original = ActiveSelectionRange(1)
    Dim quantidade As Double
    If Not PedirNumero("Largura da folha em mm", w, 328, 1, 45000) Then Exit Sub
    If Not PedirNumero("Altura da folha em mm", h, 478, 1, 45000) Then Exit Sub
    If Not PedirNumero("Margem em mm", margem, 10, 0, 22500) Then Exit Sub
    If Not PedirNumero("Intervalo entre pecas em mm", intervalo, 5, 0, 10000) Then Exit Sub
    If Not PedirNumero("Copias (0 = preencher a folha)", quantidade, 0, 0, 500, True) Then Exit Sub
    n = CLng(quantidade)
    If Not PedirNumero("Deslocamento da faca em mm (negativo para dentro)", afastamento, 0, -100, 100) Then Exit Sub
    If Not PedirSimNao("Incluir cruzes de registro? Exige margem minima de 8 mm.", cruzes) Then Exit Sub
    If Not PedirSimNao("Usar faca retangular? Nao = contorno de uma curva fechada.", retangular) Then Exit Sub
    If cruzes And margem < 8 Then Err.Raise 5, , "As cruzes exigem margem minima de 8 mm."

    Dim pasta As String
    pasta = NovaPasta(doc)
    unidade = doc.Unit
    doc.Unit = cdrMillimeter
    mudouUnidade = True
    doc.BeginCommandGroup "Imposicao de arte e corte"
    grupo = True
    pt = 0.25 * 25.4 / 72
    original.GetBoundingBox ax, ab, largura, altura, True
    ar = ax + largura: ay = ab + altura
    If retangular Then
        fx = ax - afastamento: fy = ay + afastamento
        fr = ar + afastamento: fb = ab - afastamento
    Else
        If original.Type <> cdrCurveShape Then Err.Raise 5, , "Converta o contorno externo em uma curva fechada ou use faca retangular."
        If Not original.Curve.Closed Or original.Curve.SubPaths.Count <> 1 Then Err.Raise 5, , "Use um traco fechado com um unico subcaminho."
        Set mestre = original.Layer.CreateCurve(original.Curve)
        mestre.Fill.ApplyUniformFill CreateCMYKColor(0, 100, 100, 0)
        mestre.Outline.SetNoOutline
        If afastamento <> 0 Then
            If afastamento > 0 Then direcao = cdrContourOutside Else direcao = cdrContourInside
            Set efeito = mestre.CreateContour(direcao, Abs(afastamento), 1)
            Set partes = efeito.Separate
            If partes.Count <> 1 Then
                partes.Delete
                Err.Raise 5, , "O deslocamento nao gerou uma faca unica."
            End If
            Set parte = partes(1)
            If parte.Type = cdrGroupShape Then
                Set partes = parte.UngroupEx
                If partes.Count <> 1 Then
                    partes.Delete
                    Err.Raise 5, , "O deslocamento fragmentou a faca."
                End If
                Set parte = partes(1)
            End If
            If parte Is mestre Then Err.Raise 5, , "A faca precisa ser independente da arte."
            mestre.Delete
            Set mestre = parte
        End If
        If mestre.Type <> cdrCurveShape Then Err.Raise 5, , "O resultado da faca precisa ser uma curva."
        If Not mestre.Curve.Closed Or mestre.Curve.SubPaths.Count <> 1 Then Err.Raise 5, , "O deslocamento dividiu ou eliminou a curva."
        fx = mestre.LeftX: fy = mestre.TopY: fr = mestre.RightX: fb = mestre.BottomY
    End If
    If fx >= fr Or fb >= fy Then Err.Raise 5, , "O recuo elimina a faca."
    ux = Minimo(ax, fx - pt / 2): uy = Maximo(ay, fy + pt / 2)
    largura = Maximo(ar, fr + pt / 2) - ux
    altura = uy - Minimo(ab, fb - pt / 2)
    colunas = Int((w - 2 * margem + intervalo + 0.00000001) / (largura + intervalo))
    linhas = Int((h - 2 * margem + intervalo + 0.00000001) / (altura + intervalo))
    If colunas < 1 Or linhas < 1 Then Err.Raise 5, , "A peca com a faca e a margem nao cabe nesta folha."
    capacidade = colunas * linhas
    If n > capacidade Then Err.Raise 5, , "Cabem ate " & capacidade & " pecas nesta folha."
    If n = 0 Then
        If capacidade > 500 Then Err.Raise 5, , "Informe uma quantidade manual de ate 500."
        n = CLng(capacidade)
    End If

    Set paginaArte = doc.AddPages(1)
    paginaArte.SetSize w, h
    paginaArte.Name = "ARTE " & paginaArte.Index
    Set paginaFaca = doc.AddPages(1)
    paginaFaca.SetSize w, h
    paginaFaca.Name = "FACA " & paginaFaca.Index
    Set camadaArte = paginaArte.CreateLayer("Arte")
    Set camadaFaca = paginaFaca.CreateLayer("Faca")
    Set vermelho = CreateCMYKColor(0, 100, 100, 0)
    Set preto = CreateCMYKColor(0, 0, 0, 100)

    For i = 0 To n - 1
        tx = margem - ux + (i - Int(i / colunas) * colunas) * (largura + intervalo)
        ty = uy + margem + Int(i / colunas) * (altura + intervalo)
        Set copia = original.CopyToLayer(camadaArte)
        paginaArte.Activate
        copia.GetBoundingBox mx, my, cw, ch, True
        copia.Move paginaArte.LeftX + ax + tx - mx, paginaArte.TopY + ay - ty - (my + ch)
        paginaFaca.Activate
        If retangular Then
            Set copia = camadaFaca.CreateRectangle2(paginaFaca.LeftX + fx + tx, paginaFaca.TopY + fb - ty, fr - fx, fy - fb)
        Else
            Set copia = mestre.CopyToLayer(camadaFaca)
            copia.Move paginaFaca.LeftX + fx + tx - copia.LeftX, paginaFaca.TopY + fy - ty - copia.TopY
        End If
        LinhaTecnica copia, pt, vermelho
    Next i

    If cruzes Then
        For j = 0 To 1
            Dim pagina As Page
            If j = 0 Then Set pagina = paginaArte Else Set pagina = paginaFaca
            pagina.Activate
            Set camadaMarcas = pagina.CreateLayer("Cruzes de registro")
            For i = 0 To 3
                mx = pagina.LeftX + IIf(i Mod 2 = 0, 5, w - 5)
                my = pagina.TopY - IIf(i < 2, 5, h - 5)
                Set copia = camadaMarcas.CreateLineSegment(mx - 2, my, mx + 2, my)
                LinhaTecnica copia, pt, preto
                Set copia = camadaMarcas.CreateLineSegment(mx, my - 2, mx, my + 2)
                LinhaTecnica copia, pt, preto
            Next i
        Next j
    End If

    If Not mestre Is Nothing Then mestre.Delete
    paginaArte.Activate
    doc.EndCommandGroup
    grupo = False
    doc.Unit = unidade
    Set mestre = Nothing
    On Error GoTo ErroSaida
    doc.PDFSettings.PublishRange = pdfCurrentPage
    doc.PublishToPDF pasta & "impressao.pdf"
    paginaFaca.Activate
    camadaFaca.Shapes.All.CreateSelection
    doc.Export pasta & "corte.plt", cdrPLT, cdrSelection
    paginaArte.Activate
    MsgBox "Arquivos salvos em " & pasta, vbInformation, "IBD"
    Exit Sub
ErroSaida:
    MsgBox Err.Description, vbExclamation, "IBD"
    Exit Sub

Falha:
    mensagem = Err.Description
    On Error Resume Next
    If Not mestre Is Nothing Then mestre.Delete
    If Not paginaFaca Is Nothing Then paginaFaca.Delete
    If Not paginaArte Is Nothing Then paginaArte.Delete
    If Not origem Is Nothing Then origem.Activate
    If grupo Then doc.EndCommandGroup
    If mudouUnidade Then doc.Unit = unidade
    MsgBox mensagem, vbInformation, "IBD"
End Sub

Private Sub LinhaTecnica(ByVal objeto As Shape, ByVal espessura As Double, ByVal cor As Color)
    objeto.Fill.ApplyNoFill
    objeto.Outline.SetProperties Width:=espessura, Color:=cor, LineCaps:=cdrOutlineButtLineCaps, LineJoin:=cdrOutlineRoundLineJoin
    objeto.OverprintOutline = False
End Sub

Private Function Minimo(ByVal a As Double, ByVal b As Double) As Double
    If a < b Then Minimo = a Else Minimo = b
End Function

Private Function Maximo(ByVal a As Double, ByVal b As Double) As Double
    If a > b Then Maximo = a Else Maximo = b
End Function

Private Function NovaPasta(ByVal doc As Document) As String
    Dim fs As Object, pasta As String, nome As String, i As Long
    Set fs = CreateObject("Scripting.FileSystemObject")
    If Len(doc.FilePath) = 0 Then Err.Raise 5, , "Salve o CDR antes de exportar."
    nome = fs.BuildPath(doc.FilePath, "IBD-" & Format$(Now, "yyyymmdd-hhnnss"))
    pasta = nome
    Do While fs.FolderExists(pasta)
        i = i + 1
        pasta = nome & "-" & i
    Loop
    fs.CreateFolder pasta
    NovaPasta = pasta & "\"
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

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
