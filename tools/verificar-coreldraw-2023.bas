Attribute VB_Name = "IBD_VerificarCorel"
' Importe no mesmo projeto dos modulos de peca, margem e contorno.
' Cria uma pagina de teste em um documento novo. Nao salva nem fecha arquivos.
Option Explicit

Public Sub VerificarIBD2023()
    Dim teste As Document, pg As Page, camada As Layer, original As Shape
    Dim antes As Long, etapa As String, resumo As String, retorno As String
    Dim pecas As Variant, formato As Variant
    On Error GoTo Falha
    resumo = "CorelDRAW " & Application.Version & vbCrLf
    etapa = "Novo documento"
    Set teste = Application.CreateDocument
    teste.Unit = cdrMillimeter
    Set pg = teste.ActivePage
    Set camada = pg.ActiveLayer

    etapa = "Peca padrao"
    pecas = IBD_CriarPecaPadrao.ObterListaPecas()
    formato = Split(pecas(3), "|")
    retorno = IBD_CriarPecaPadrao.ExecutarCriarPeca(CStr(formato(0)), CDbl(formato(1)), CDbl(formato(2)), "O", "R", 0, 0)
    VerificarRetorno retorno
    Medir pg.SizeWidth, pg.SizeHeight, 140, 200
    resumo = resumo & "OK - Panfleto 140 x 200 mm" & vbCrLf

    etapa = "Margem interna"
    antes = pg.GuidesLayer.Shapes.Count
    retorno = IBD_MargemSegurancaGuias.ExecutarMargemSeguranca(3.5, False)
    VerificarRetorno retorno
    If pg.GuidesLayer.Shapes.Count <> antes + 4 Then Err.Raise 5, , "Esperava quatro novas guias."
    resumo = resumo & "OK - Quatro guias com margem solicitada de 3,5 mm" & vbCrLf

    etapa = "Retangulo de referencia"
    Set original = camada.CreateRectangle2(pg.CenterX - 50, pg.CenterY - 50, 100, 100)
    original.Outline.SetNoOutline
    original.Fill.ApplyUniformFill CreateCMYKColor(10, 0, 0, 0)
    etapa = "Contorno externo"
    TestarContorno original, 2, 104
    resumo = resumo & "OK - Externo 104 x 104 mm" & vbCrLf
    etapa = "Contorno interno"
    TestarContorno original, -1.5, 97
    resumo = resumo & "OK - Interno 97 x 97 mm"
    MsgBox resumo, vbInformation, "IBD - Verificacao"
    Exit Sub
Falha:
    MsgBox resumo & etapa & " - Erro " & Err.Number & vbCrLf & Err.Description, vbExclamation, "IBD - Verificacao"
End Sub

Private Sub TestarContorno(ByVal original As Shape, ByVal distancia As Double, ByVal lado As Double)
    Dim retorno As String, x As Double, y As Double, w As Double, h As Double
    original.CreateSelection
    retorno = IBD_DeslocarContorno.ExecutarDeslocarContorno(distancia, "R", 0.25, 0, 100, 0, 0, True, False)
    VerificarRetorno retorno
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Nenhum contorno selecionado."
    ActiveSelectionRange.GetBoundingBox x, y, w, h, False
    Medir w, h, lado, lado
    Medir original.SizeWidth, original.SizeHeight, 100, 100
End Sub

Private Sub VerificarRetorno(ByVal retorno As String)
    If Left$(retorno, 4) = "ERRO" Then Err.Raise 5, , retorno
End Sub

Private Sub Medir(ByVal w As Double, ByVal h As Double, ByVal esperadoW As Double, ByVal esperadoH As Double)
    If Abs(w - esperadoW) > 0.05 Or Abs(h - esperadoH) > 0.05 Then
        Err.Raise 5, , "Esperado " & esperadoW & " x " & esperadoH & " mm. Obtido " & Round(w, 3) & " x " & Round(h, 3) & " mm."
    End If
End Sub
