Attribute VB_Name = "IBD_Enobrecimento"
' @ibd-id coreldraw/enobrecimento
' @ibd-titulo Verniz e hot stamping
' @ibd-descricao Gera máscara em tinta especial, PDF da arte, prova e máscara K100.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, enobrecimento
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub Enobrecimento()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Selecione a arte primeiro."
    Dim nome As String
    If Not Escolher("Escolha a amostra de tinta especial", "Verniz|Hot Stamping|Outra", nome) Then Exit Sub
    If nome = "Outra" Then
        nome = Trim$(InputBox("Nome do objeto com preenchimento especial", "IBD"))
        If nome = "" Then Exit Sub
    End If
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "Enobrecimento"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim tinta As Color, camada As Layer, arte As ShapeRange, s As Shape, copia As Shape
    Dim pasta As String, prova As Document, mascara As Layer, alvo As Shape, p As Page
    Set arte = ActiveSelectionRange
    Validar arte
    Set tinta = TintaEspecial(pg, nome)
    pasta = NovaPasta(doc)
    doc.PDFSettings.PublishRange = pdfCurrentPage
    doc.PublishToPDF pasta & "arte.pdf"
    Set camada = pg.CreateLayer(nome)
    For Each s In arte
        Set copia = s.CopyToLayer(camada)
        copia.Outline.SetNoOutline
        copia.Fill.ApplyUniformFill tinta
        copia.OverprintFill = True
    Next s
    doc.PublishToPDF pasta & "prova.pdf"
    doc.EndCommandGroup
    iniciou = False
    Set prova = Application.CreateDocument
    prova.Unit = cdrMillimeter
    Set p = prova.ActivePage
    p.SetSize pg.SizeWidth, pg.SizeHeight
    Set mascara = p.ActiveLayer
    For Each s In camada.Shapes
        Set alvo = mascara.CreateCurve(s.Curve)
        alvo.Move p.LeftX - pg.LeftX, p.BottomY - pg.BottomY
        alvo.Outline.SetNoOutline
        alvo.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100)
    Next s
    prova.PDFSettings.PublishRange = pdfCurrentPage
    prova.PublishToPDF pasta & "mascara-k100.pdf"
    prova.Dirty = False
    prova.Close
    doc.Activate
    MsgBox "Arquivos salvos em " & pasta, vbInformation, "IBD"
Fim:
    On Error Resume Next
    If Not doc Is Nothing Then doc.Unit = anterior
    If iniciou Then doc.EndCommandGroup
    Exit Sub
Falha:
    MsgBox "Enobrecimento: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
End Sub

Private Sub Validar(ByVal itens As ShapeRange)
    Dim s As Shape, caminho As SubPath
    If itens.Count = 0 Then Err.Raise 5, , "Selecione curvas fechadas."
    For Each s In itens
        If s.Type <> cdrCurveShape Then Err.Raise 5, , "Converta a selecao em curvas."
        For Each caminho In s.Curve.SubPaths
            If Not caminho.Closed Then Err.Raise 5, , "Curva aberta."
        Next caminho
    Next s
End Sub
Private Function TintaEspecial(ByVal pagina As Page, ByVal nome As String) As Color
    Dim s As Shape
    For Each s In pagina.Shapes
        If StrComp(s.Name, nome, vbTextCompare) = 0 And s.CanHaveFill Then
            If s.Fill.Type = cdrUniformFill Then
                If s.Fill.UniformColor.Type = cdrColorSpot Then
                    Set TintaEspecial = s.Fill.UniformColor
                    Exit Function
                End If
            End If
        End If
    Next s
    Err.Raise 5, , "Falta amostra spot com nome de objeto " & nome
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
