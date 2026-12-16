Attribute VB_Name = "IBD_ImporLivretos"
' @ibd-id coreldraw/imposicao-livretos
' @ibd-titulo Livretos
' @ibd-descricao Impõe páginas para grampo canoa, incluindo brancos e marcas de dobra.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, imposicao livretos
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ImporLivretos()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim folga As Double
    If Not PedirNumero("Espaco para marcas acima e abaixo em mm (0 = sem marcas)", folga, 6, 0, 100) Then Exit Sub
    Dim saida As Document, folha As Page, p As Page, anterior As cdrUnit
    Dim w As Double, h As Double, i As Long, n As Long, j As Long
    anterior = doc.Unit
    On Error GoTo Restaurar
    doc.Unit = cdrMillimeter
    w = pg.SizeWidth: h = pg.SizeHeight
    For Each p In doc.Pages
        If Abs(p.SizeWidth - w) > 0.001 Or Abs(p.SizeHeight - h) > 0.001 Then Err.Raise 5, , "Paginas de tamanhos diferentes."
    Next p
    n = doc.Pages.Count
    Set saida = Application.CreateDocument
    saida.Unit = cdrMillimeter

    Dim esq As Long, dirPg As Long
    n = ((n + 3) \ 4) * 4
    For i = 0 To n \ 2 - 1
        If i = 0 Then Set folha = saida.ActivePage Else Set folha = saida.AddPages(1)
        folha.Activate
        folha.SetSize 2 * w, h + 2 * folga
        If i Mod 2 = 0 Then
            esq = n - i: dirPg = i + 1
        Else
            esq = i + 1: dirPg = n - i
        End If
        Posicionar doc, esq, saida, folha, folha.LeftX, folha.BottomY + folga
        Posicionar doc, dirPg, saida, folha, folha.CenterX, folha.BottomY + folga
        saida.Activate
        folha.Activate
        If folga > 0 Then Linha folha.ActiveLayer, folha.CenterX, folha.TopY, folha.CenterX, folha.TopY - folga * 0.8
        If folga > 0 Then Linha folha.ActiveLayer, folha.CenterX, folha.BottomY, folha.CenterX, folha.BottomY + folga * 0.8
    Next i
Restaurar:
    If Err.Number <> 0 Then MsgBox Err.Description, vbExclamation, "IBD"
    On Error Resume Next
    doc.Activate
    pg.Activate
    doc.Unit = anterior
    If Not saida Is Nothing Then saida.Activate
    Exit Sub
Falha:
    MsgBox "ImporLivretos: " & Err.Description, vbExclamation, "IBD"
End Sub

Private Sub Posicionar(ByVal origem As Document, ByVal indice As Long, ByVal saida As Document, ByVal destino As Page, ByVal x As Double, ByVal y As Double)
    If indice > origem.Pages.Count Then Exit Sub
    Dim fonte As Page, arte As ShapeRange, s As Shape, copia As ShapeRange
    Dim dx As Double, dy As Double
    origem.Activate
    Set fonte = origem.Pages(indice)
    fonte.Activate
    Set arte = Application.CreateShapeRange
    For Each s In fonte.Shapes
        If s.Layer.Visible And s.Layer.Printable And s.Layer.Editable And Not s.Locked Then arte.Add s
    Next s
    If arte.Count = 0 Then Exit Sub
    dx = arte.LeftX - fonte.LeftX
    dy = arte.BottomY - fonte.BottomY
    arte.Copy
    saida.Activate
    destino.Activate
    destino.ActiveLayer.Paste
    Set copia = ActiveSelectionRange
    If copia.Count = 0 Then Err.Raise 5, , "Falha ao colar pagina."
    copia.Move x + dx - copia.LeftX, y + dy - copia.BottomY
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
