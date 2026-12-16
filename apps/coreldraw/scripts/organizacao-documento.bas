Attribute VB_Name = "IBD_OrganizarDocumento"
' @ibd-id coreldraw/organizacao-documento
' @ibd-titulo Organizar documento
' @ibd-descricao Renomeia páginas e separa textos, imagens e vetores em camadas.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, organizacao documento
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub OrganizarDocumento()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim renomear As Boolean
    If Not PedirSimNao("Renomear as paginas em sequencia?", renomear) Then Exit Sub
    Dim separar As Boolean
    If Not PedirSimNao("Separar objetos em camadas por tipo? Isso pode mudar a ordem visual.", separar) Then Exit Sub
    If Not separar And Not renomear Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "OrganizarDocumento"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim pagina As Page, itens As ShapeRange, s As Shape, i As Long
    Dim textos As Layer, imagens As Layer, vetores As Layer
    For Each pagina In doc.Pages
        pagina.Activate
        If renomear Then pagina.Name = "Pagina " & Format$(pagina.Index, "000")
        If Not separar Then GoTo Proxima
        Set itens = pagina.Shapes.All
        Set imagens = Camada(pagina, "03_IMAGENS")
        Set vetores = Camada(pagina, "02_VETORES")
        Set textos = Camada(pagina, "01_TEXTOS")
        For i = itens.Count To 1 Step -1
            Set s = itens(i)
            If s.Layer.Editable And s.Layer.Visible And s.Layer.Printable And Not s.Locked Then
                Select Case s.Type
                    Case cdrTextShape: s.MoveToLayer textos
                    Case cdrBitmapShape: s.MoveToLayer imagens
                    Case cdrCurveShape, cdrRectangleShape, cdrEllipseShape, cdrPolygonShape: s.MoveToLayer vetores
                End Select
            End If
        Next i
Proxima:
    Next pagina
    pg.Activate
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "OrganizarDocumento: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
End Sub

Private Function Camada(ByVal pagina As Page, ByVal nome As String) As Layer
    Dim atual As Layer
    For Each atual In pagina.Layers
        If atual.Name = nome Then
            Set Camada = atual
            Exit Function
        End If
    Next atual
    Set Camada = pagina.CreateLayer(nome)
End Function

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
