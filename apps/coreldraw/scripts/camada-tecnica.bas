Attribute VB_Name = "IBD_CamadaTecnica"
' @ibd-id coreldraw/camada-tecnica
' @ibd-titulo Camada técnica
' @ibd-descricao Duplica curvas fechadas em camada de corte, vinco ou branco com a tinta especial de referência.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, camada tecnica
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub CamadaTecnica()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Selecione a arte primeiro."
    Dim nome As String
    If Not Escolher("Escolha a amostra de tinta especial", "CutContour|PerfCutContour|Vinco|White_Ink|Outra", nome) Then Exit Sub
    If nome = "Outra" Then
        nome = Trim$(InputBox("Nome do objeto com preenchimento especial", "IBD"))
        If nome = "" Then Exit Sub
    End If
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "CamadaTecnica"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim tinta As Color, camada As Layer, arte As ShapeRange, s As Shape, copia As Shape
    Set arte = ActiveSelectionRange
    Validar arte
    Set tinta = TintaEspecial(pg, nome)
    Set camada = pg.CreateLayer(nome)
    For Each s In arte
        Set copia = s.CopyToLayer(camada)
        If nome = "White_Ink" Then
            copia.Outline.SetNoOutline
            copia.Fill.ApplyUniformFill tinta
            copia.OverprintFill = True
        Else
            copia.Fill.ApplyNoFill
            copia.Outline.SetProperties Width:=0.08, Color:=tinta
            copia.OverprintOutline = True
        End If
    Next s
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "CamadaTecnica: " & Err.Description, vbExclamation, "IBD"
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
