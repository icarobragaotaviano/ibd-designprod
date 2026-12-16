Attribute VB_Name = "IBD_GuiasSelecao"
' @ibd-id coreldraw/guias-selecao-margem
' @ibd-titulo Guias da seleção
' @ibd-descricao Cria quatro guias externas com margem definida pelo usuário em milímetros.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, guias selecao margem
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub GuiasSelecao()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Selecione a arte primeiro."
    Dim margem As Double
    If Not PedirNumero("Margem externa em mm (0 = limites da selecao)", margem, 3, 0, 10000) Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "GuiasSelecao"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim x As Double, y As Double, w As Double, h As Double
    ActiveSelectionRange.GetBoundingBox x, y, w, h, True
    Dim guias As Layer, editavel As Boolean
    Set guias = pg.GuidesLayer
    editavel = guias.Editable
    guias.Visible = True
    guias.Editable = True
    With guias
        .CreateGuide x - margem, y, x - margem, y + h
        .CreateGuide x + w + margem, y, x + w + margem, y + h
        .CreateGuide x, y - margem, x + w, y - margem
        .CreateGuide x, y + h + margem, x + w, y + h + margem
    End With
Fim:
    On Error Resume Next
    If Not guias Is Nothing Then guias.Editable = editavel
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "GuiasSelecao: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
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
