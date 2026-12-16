Attribute VB_Name = "IBD_CriarPapelPadrao"
' @ibd-id coreldraw/criar-papel-padrao
' @ibd-titulo Criar documento ou página em papel padrão
' @ibd-descricao Cria novo documento, nova página ou ajusta a página ativa nos papéis padrão Nobel (T9, T8, T4) e formatos gráficos/ISO (A4, A5, A3, SRA3 e outros).
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags papel, nobel, pagina, documento, formato, a4, a5, t4, t8, t9, coreldraw

Option Explicit

Public Function ObterListaPapeis() As Variant
    ' Primeiro os padroes Nobel, seguidos pelos formatos presentes no app (ISO, graficos, Oficio, B, folhas).
    ObterListaPapeis = Array( _
        "Padrao Nobel T9|220|380", "Padrao Nobel T8|238|328", "Padrao Nobel T4|328|478", "A4|210|297", _
        "A5|148|210", "A6|105|148", "A7|74|105", "A3|297|420", _
        "SRA3|320|450", "Super A3 / A3+|330|480", "A4+ grafico 220x320|220|320", "A4+ grafico 225x320|225|320", _
        "A4+ grafico 230x330|230|330", "Super A4 sublimacao|230|350", "A2|420|594", "A1|594|841", _
        "A0|841|1189", "Carta (Letter)|216|279", "Oficio / Folio 216x320|216|320", "Oficio 2 / Folio 216x330|216|330", _
        "Oficio (Legal)|216|356", "Meio Oficio|165|216", "B4 (ISO)|250|353", "B5 (ISO)|176|250", _
        "B6 (ISO)|125|176", "Meia folha (1/2)|480|660", "Folha 64x88 cm|640|880", "Folha inteira (BB)|660|960", _
        "Formato 76x112 cm|760|1120")
End Function

Public Sub CriarPapelPadrao()
    On Error GoTo Falha
    Dim nome As String, w As Double, h As Double, margem As Double, sangria As Double
    Dim modo As String, sentido As String, resultado As String
    If Not SelecionarFormato(ObterListaPapeis(), nome, w, h) Then Exit Sub
    modo = "Documento novo"
    If Documents.Count > 0 Then
        If Not Escolher(nome & " - Onde criar?", "Documento novo|Pagina nova|Redimensionar pagina atual", modo) Then Exit Sub
    End If
    If Not Escolher(nome & " (" & w & " x " & h & " mm) - Orientacao", "Original|Horizontal|Vertical", sentido) Then Exit Sub
    Do
        If Not PedirNumero("Margem interna em mm (0 = sem guias)", margem, 5, 0, 22500) Then Exit Sub
        If 2 * margem < w And 2 * margem < h Then Exit Do
        MsgBox "A margem precisa ser menor que a metade do menor lado.", vbExclamation, "IBD"
    Loop
    If Not PedirNumero("Sangria em mm (0 = sem guias)", sangria, 3, 0, 1000) Then Exit Sub
    resultado = ExecutarCriarPapel(nome, w, h, Left$(sentido, 1), Left$(modo, 1), margem, sangria)
    If Left$(resultado, 4) = "ERRO" Then MsgBox resultado, vbExclamation, "IBD"
    Exit Sub
Falha:
    MsgBox Err.Description, vbExclamation, "IBD - Papel"
End Sub

Public Function ExecutarCriarPapel( _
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
    Dim editAntes As Boolean
    Dim xMin As Double, xMax As Double, yMin As Double, yMax As Double
    Dim grupoIniciado As Boolean

    w = larguraMm
    h = alturaMm
    If w <= 0# Or h <= 0# Then
        ExecutarCriarPapel = "ERRO: Largura e altura precisam ser maiores que zero."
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
    If modo = "D" Or Documents.Count = 0 Then
        Set doc = Application.CreateDocument
        origUnit = doc.Unit
        doc.Unit = cdrMillimeter
        Set pg = doc.ActivePage
        pg.SetSize w, h
        pg.Name = nomeFormato & " " & Format$(w, "0") & "x" & Format$(h, "0") & "mm"
    Else
        Set doc = ActiveDocument
        origUnit = doc.Unit
        doc.Unit = cdrMillimeter
        doc.BeginCommandGroup "IBD: Criar papel " & nomeFormato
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
    End If

    If margemMm > 0# Or sangriaMm > 0# Then
        xMin = pg.LeftX: xMax = pg.RightX: yMin = pg.BottomY: yMax = pg.TopY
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
    ActiveWindow.ActiveView.ToFitPage
    On Error GoTo 0
    ExecutarCriarPapel = "Papel criado: " & nomeFormato & " (" & Format$(w, "0.#") & " x " & Format$(h, "0.#") & " mm)."
    Exit Function

ErrHandler:
    Dim desc As String
    desc = Err.Description
    On Error Resume Next
    If Not lyrGuias Is Nothing Then lyrGuias.Editable = editAntes
    If grupoIniciado Then doc.EndCommandGroup
    If Not doc Is Nothing And modo <> "D" Then doc.Unit = origUnit
    ExecutarCriarPapel = "ERRO: Erro ao criar papel padrao: " & desc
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
