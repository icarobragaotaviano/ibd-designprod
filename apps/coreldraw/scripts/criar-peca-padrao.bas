Attribute VB_Name = "IBD_CriarPecaPadrao"
' @ibd-id coreldraw/criar-peca-padrao
' @ibd-titulo Criar peça gráfica padrão
' @ibd-descricao Cria documento, página ou molde vetorial nas peças mais comuns (cartão 90×50, panfletos 140×100, 140×200, 100×150, A4, A5, tags, etiquetas e outras).
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags peca, cartao, panfleto, folder, etiqueta, pagina, documento, coreldraw

Option Explicit

Public Function ObterListaPecas() As Variant
    ObterListaPecas = Array( _
        "Cartao de visita BR|90|50", "Panfleto 140x100|140|100", "Panfleto vertical 100x140|100|140", "Panfleto 140x200|140|200", _
        "Panfleto / Postal 100x150|100|150", "Panfleto 150x210|150|210", "A4|210|297", "A5|148|210", _
        "A6|105|148", "A3|297|420", "Cartao de visita ISO|85|55", "Cartao duplo|180|50", _
        "Filipeta / Comanda|100|210", "DL|99|210", "Folder A4 aberto|297|210", "Folder 1 dobra aberto|200|210", _
        "Folder 3 paineis aberto|630|210", "Pasta executiva fechada|220|310", "Pasta aberta|450|310", "Cartaz pequeno|300|420", _
        "Cartaz A3+|310|450", "A7|74|105", "A8|52|74", "A2|420|594", _
        "A1|594|841", "A0|841|1189", "Quadrado 100x100|100|100", "Quadrado 148x148|148|148", _
        "Quadrado 200x200|200|200", "Quadrado 210x210|210|210", "Livro BR|160|230", "Livro tecnico|170|240", _
        "Livro romance|140|210", "Livro pocket|120|180", "Revista|205|275", "Apostila|200|275", _
        "Agenda / Caderno|145|205", "Tabloide|280|380", "Standard|320|520", "Etiqueta pequena 50x30|50|30", _
        "Etiqueta quadrada 50x50|50|50", "Etiqueta media 80x50|80|50", "Etiqueta envio 100x150|100|150", "Tag roupa 50x90|50|90", _
        "Tag pequena 40x85|40|85", "Marcador 50x180|50|180", "Marcador 50x210|50|210", "Ingresso|150|50", _
        "Rifa|200|70", "Talao|140|200", "Pulseira|250|20", "Door hanger|90|210", _
        "Ventarola|180|220", "Wobbler|120|120", "Jogo americano|420|300", "Solapa|100|80", _
        "Cinta|300|60", "Calendario mesa|210|150", "Folhinha|240|340", "Ima de geladeira|50|45", _
        "Envelope DL|229|114", "Envelope C5|162|229", "Envelope Saco A4|240|340")
End Function

Public Sub CriarPecaPadrao()
    On Error GoTo Falha
    Dim nome As String, w As Double, h As Double, margem As Double, sangria As Double
    Dim modo As String, sentido As String, resultado As String
    If Not SelecionarFormato(ObterListaPecas(), nome, w, h) Then Exit Sub
    modo = "Documento novo"
    If Documents.Count > 0 Then
        If Not Escolher(nome & " - Onde criar?", "Documento novo|Pagina nova|Redimensionar pagina atual|Molde na pagina atual", modo) Then Exit Sub
    End If
    If Not Escolher(nome & " (" & w & " x " & h & " mm) - Orientacao", "Original|Horizontal|Vertical", sentido) Then Exit Sub
    Do
        If Not PedirNumero("Margem interna em mm (0 = sem guias)", margem, 3, 0, 22500) Then Exit Sub
        If 2 * margem < w And 2 * margem < h Then Exit Do
        MsgBox "A margem precisa ser menor que a metade do menor lado.", vbExclamation, "IBD"
    Loop
    If Not PedirNumero("Sangria em mm (0 = sem guias)", sangria, 3, 0, 1000) Then Exit Sub
    resultado = ExecutarCriarPeca(nome, w, h, Left$(sentido, 1), Left$(modo, 1), margem, sangria)
    If Left$(resultado, 4) = "ERRO" Then MsgBox resultado, vbExclamation, "IBD"
    Exit Sub
Falha:
    MsgBox Err.Description, vbExclamation, "IBD - Peca"
End Sub

Public Function ExecutarCriarPeca( _
    ByVal nomeFormato As String, _
    ByVal larguraMm As Double, _
    ByVal alturaMm As Double, _
    ByVal orientacao As String, _
    ByVal modo As String, _
    ByVal margemMm As Double, _
    ByVal sangriaMm As Double) As String

    Dim doc As Document
    Dim pg As Page
    Dim origUnit As cdrUnit
    Dim w As Double, h As Double, tmp As Double
    Dim lyrGuias As Layer
    Dim lyrMolde As Layer
    Dim editAntes As Boolean
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    Dim ret As Shape
    Dim grupoIniciado As Boolean

    w = larguraMm
    h = alturaMm
    If w <= 0# Or h <= 0# Then
        ExecutarCriarPeca = "ERRO: Largura e altura precisam ser maiores que zero."
        Exit Function
    End If

    orientacao = UCase$(Trim$(orientacao))
    If orientacao = "V" Or orientacao = "RETRATO" Then
        If w > h Then tmp = w: w = h: h = tmp
    ElseIf orientacao = "H" Or orientacao = "PAISAGEM" Then
        If h > w Then tmp = w: w = h: h = tmp
    End If

    modo = UCase$(Trim$(modo))
    If modo = "" Then modo = "D"

    On Error GoTo ErrHandler
    If modo = "M" And Documents.Count > 0 Then
        Set doc = ActiveDocument
        origUnit = doc.Unit
        doc.Unit = cdrMillimeter
        doc.BeginCommandGroup "IBD: Molde " & nomeFormato
        grupoIniciado = True
        Set pg = doc.ActivePage
        xMin = pg.CenterX - (w / 2#)
        yMin = pg.CenterY - (h / 2#)
        xMax = xMin + w
        yMax = yMin + h
        Set lyrMolde = pg.ActiveLayer
        If lyrMolde Is Nothing Then Err.Raise 5, , "Escolha uma camada."
        If Not lyrMolde.Editable Then Err.Raise 5, , "Desbloqueie a camada ativa."
        Set ret = lyrMolde.CreateRectangle2(xMin, yMin, w, h)
        ret.Name = nomeFormato & " " & Format$(w, "0") & "x" & Format$(h, "0") & "mm"
        ret.Fill.ApplyNoFill
        ret.Outline.SetProperties Width:=0.2, Color:=CreateCMYKColor(0, 100, 0, 0)
        ret.CreateSelection
    ElseIf modo = "D" Or Documents.Count = 0 Then
        Set doc = Application.CreateDocument
        origUnit = doc.Unit
        doc.Unit = cdrMillimeter
        Set pg = doc.ActivePage
        pg.SetSize w, h
        pg.Name = nomeFormato & " " & Format$(w, "0") & "x" & Format$(h, "0") & "mm"
        xMin = pg.LeftX: xMax = pg.RightX: yMin = pg.BottomY: yMax = pg.TopY
    Else
        Set doc = ActiveDocument
        origUnit = doc.Unit
        doc.Unit = cdrMillimeter
        doc.BeginCommandGroup "IBD: Criar peca " & nomeFormato
        grupoIniciado = True
        If modo = "R" Then
            Set pg = doc.ActivePage
            pg.SetSize w, h
            pg.Name = nomeFormato & " " & Format$(w, "0") & "x" & Format$(h, "0") & "mm"
        Else
            Set pg = doc.AddPages(1)
            pg.SetSize w, h
            pg.Name = nomeFormato & " " & Format$(w, "0") & "x" & Format$(h, "0") & "mm"
            pg.Activate
        End If
        xMin = pg.LeftX: xMax = pg.RightX: yMin = pg.BottomY: yMax = pg.TopY
    End If

    If margemMm > 0# Or sangriaMm > 0# Then
        Set lyrGuias = pg.GuidesLayer
        editAntes = lyrGuias.Editable
        lyrGuias.Visible = True
        lyrGuias.Editable = True
        If margemMm > 0# And (2# * margemMm) < w And (2# * margemMm) < h Then
            lyrGuias.CreateGuide xMin + margemMm, yMin, xMin + margemMm, yMax
            lyrGuias.CreateGuide xMax - margemMm, yMin, xMax - margemMm, yMax
            lyrGuias.CreateGuide xMin, yMin + margemMm, xMax, yMin + margemMm
            lyrGuias.CreateGuide xMin, yMax - margemMm, xMax, yMax - margemMm
        End If
        If sangriaMm > 0# Then
            lyrGuias.CreateGuide xMin - sangriaMm, yMin, xMin - sangriaMm, yMax
            lyrGuias.CreateGuide xMax + sangriaMm, yMin, xMax + sangriaMm, yMax
            lyrGuias.CreateGuide xMin, yMin - sangriaMm, xMax, yMin - sangriaMm
            lyrGuias.CreateGuide xMin, yMax + sangriaMm, xMax, yMax + sangriaMm
        End If
        lyrGuias.Editable = editAntes
    End If

    If grupoIniciado Then
        doc.EndCommandGroup
        grupoIniciado = False
    End If
    If modo <> "D" Then doc.Unit = origUnit
    On Error Resume Next
    If modo <> "M" Then ActiveWindow.ActiveView.ToFitPage
    On Error GoTo 0
    ExecutarCriarPeca = "Peca criada: " & nomeFormato & " (" & Format$(w, "0.#") & " x " & Format$(h, "0.#") & " mm)."
    Exit Function

ErrHandler:
    Dim desc As String
    desc = Err.Description
    On Error Resume Next
    If Not lyrGuias Is Nothing Then lyrGuias.Editable = editAntes
    If grupoIniciado Then doc.EndCommandGroup
    If Not doc Is Nothing And modo <> "D" Then doc.Unit = origUnit
    ExecutarCriarPeca = "ERRO: Erro ao criar peca padrao: " & desc
End Function

Private Function SelecionarFormato(ByVal lista As Variant, ByRef nome As String, ByRef w As Double, ByRef h As Double) As Boolean
    Const limite As Long = 10
    Dim i As Long, inicio As Long, total As Long, indice As Long, itens As Variant
    Dim menu As String, filtro As String, resposta As String
    Do
        total = 0
        menu = "Digite o numero ou busque pelo nome. Medidas em mm." & vbCrLf
        For i = 0 To UBound(lista)
            itens = Split(lista(i), "|")
            If InStr(1, itens(0), filtro, vbTextCompare) > 0 Or filtro = "" Then
                If total >= inicio And total < inicio + limite Then
                    menu = menu & (i + 1) & ". " & itens(0) & "  (" & itens(1) & " x " & itens(2) & ")" & vbCrLf
                End If
                total = total + 1
            End If
        Next i
        If total = 0 Then
            MsgBox "Nenhum formato encontrado. Tente outra busca.", vbInformation, "IBD"
            filtro = ""
        Else
            menu = menu & vbCrLf & "0 - Personalizado     * - Todos"
            If inicio + limite < total Then menu = menu & "     + Avancar"
            If inicio > 0 Then menu = menu & "     - Voltar"
            resposta = Trim$(InputBox(menu, "IBD - Formatos (" & total & ")"))
            Select Case resposta
                Case "": Exit Function
                Case "+"
                    If inicio + limite < total Then inicio = inicio + limite
                Case "-"
                    If inicio >= limite Then inicio = inicio - limite
                Case "*"
                    inicio = 0: filtro = ""
                Case "0"
                    If Not PedirNumero("Largura em mm", w, 90, 0.01, 45000) Then Exit Function
                    If Not PedirNumero("Altura em mm", h, 50, 0.01, 45000) Then Exit Function
                    nome = "Personalizado"
                    SelecionarFormato = True
                    Exit Function
                Case Else
                    If resposta Like "*[!0-9]*" Then
                        filtro = resposta: inicio = 0
                    ElseIf Len(resposta) <= 3 Then
                        indice = CLng(resposta) - 1
                        If indice >= 0 And indice <= UBound(lista) Then
                            itens = Split(lista(indice), "|")
                            nome = itens(0): w = CDbl(itens(1)): h = CDbl(itens(2))
                            SelecionarFormato = True
                            Exit Function
                        End If
                        MsgBox "Numero fora da lista.", vbExclamation, "IBD"
                    End If
            End Select
        End If
    Loop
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
