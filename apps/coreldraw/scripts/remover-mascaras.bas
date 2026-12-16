Attribute VB_Name = "IBD_RemoverMascaras"
' @ibd-id coreldraw/remover-mascaras
' @ibd-titulo Remover máscaras de recorte
' @ibd-descricao Extrai PowerClips aninhados em todas as páginas e remove os recipientes vazios.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, remover mascaras
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub RemoverMascaras()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    If MsgBox("Extrair a arte e apagar os recipientes PowerClip editaveis de todas as paginas?", vbOKCancel + vbExclamation, "IBD") <> vbOK Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "RemoverMascaras"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim pagina As Page, total As Long
    For Each pagina In doc.Pages
        pagina.Activate
        Liberar pagina.Shapes, total
    Next pagina
    pg.Activate
    MsgBox "PowerClips removidos: " & total, vbInformation, "IBD"
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "RemoverMascaras: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
End Sub

Private Sub Liberar(ByVal itens As Shapes, ByRef total As Long)
    Dim i As Long, lista As New Collection, s As Shape
    For Each s In itens
        lista.Add s
    Next s
    For i = lista.Count To 1 Step -1
        Set s = lista(i)
        If s.Layer.Editable And Not s.Locked Then Extrair s, total
    Next i
End Sub

Private Sub Extrair(ByVal s As Shape, ByRef total As Long)
    Dim pc As PowerClip, arte As ShapeRange, quantidade As Long
    On Error Resume Next
    Set pc = s.PowerClip
    On Error GoTo Falha
    If Not pc Is Nothing Then
        quantidade = pc.Shapes.Count
        If quantidade = 0 Then Exit Sub
        Liberar pc.Shapes, total
        quantidade = pc.Shapes.Count
        Set arte = pc.ExtractShapes
        If arte.Count = quantidade And quantidade > 0 Then
            s.Delete
            total = total + 1
        End If
    ElseIf s.Type = cdrGroupShape Then
        Liberar s.Shapes, total
    End If
    Exit Sub
Falha:
    MsgBox Err.Description, vbExclamation, "IBD"
End Sub
