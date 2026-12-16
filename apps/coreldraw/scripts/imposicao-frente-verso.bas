Attribute VB_Name = "IBD_ImporFrenteVerso"
' @ibd-id coreldraw/imposicao-frente-verso
' @ibd-titulo Frente e verso
' @ibd-descricao Repete cada par de páginas em grade com virada lateral ou pelo topo.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, imposicao frente verso
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ImporFrenteVerso()
    On Error GoTo Falha
    If Documents.Count = 0 Then Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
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

    Const colunas As Long = 2, linhas As Long = 2, topo As Boolean = False
    Dim col As Long, lin As Long, lado As Long, x As Double, y As Double
    For i = 1 To n Step 2
        For lado = 0 To 1
            saida.Activate
            If i = 1 And lado = 0 Then Set folha = saida.ActivePage Else Set folha = saida.AddPages(1)
            folha.Activate
            folha.SetSize colunas * w, linhas * h
            For j = 0 To colunas * linhas - 1
                col = j Mod colunas: lin = j \ colunas
                If lado = 1 Then
                    If topo Then lin = linhas - 1 - lin Else col = colunas - 1 - col
                End If
                x = folha.LeftX + col * w: y = folha.BottomY + lin * h
                Posicionar doc, i + lado, saida, folha, x, y
            Next j
            saida.Activate
            folha.Activate
            If lado = 1 And topo Then
                If folha.Shapes.Count > 0 Then folha.Shapes.All.RotateEx 180, folha.CenterX, folha.CenterY
            End If
        Next lado
    Next i
Restaurar:
    If Err.Number <> 0 Then Debug.Print Err.Description
    On Error Resume Next
    doc.Activate
    pg.Activate
    doc.Unit = anterior
    If Not saida Is Nothing Then saida.Activate
    Exit Sub
Falha:
    Debug.Print "ImporFrenteVerso: " & Err.Description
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
