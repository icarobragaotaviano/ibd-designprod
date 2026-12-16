Attribute VB_Name = "IBD_PreflightDigital"
' @ibd-id coreldraw/preflight-digital
' @ibd-titulo Preflight digital
' @ibd-descricao Audita cores e resolução por página e publica com o estilo PDF/X configurado.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, preflight digital
' @ibd-doc docs/coreldraw.md

Option Explicit
Private ocorrencias As Collection
Public Sub PreflightDigital()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim limiteTinta As Double
    If Not PedirNumero("Cobertura maxima de tinta CMYK em %", limiteTinta, 300, 1, 400) Then Exit Sub
    Dim resolucao As Double
    If Not PedirNumero("Resolucao minima das imagens em ppi", resolucao, 300, 1, 10000) Then Exit Sub
    Dim estilo As String
    estilo = Trim$(InputBox("Nome do estilo PDF instalado", "IBD", "PDF/X-1a"))
    If estilo = "" Then Exit Sub
    Dim pasta As String, p As Page, registro As Variant, relatorio As Object
    Set ocorrencias = New Collection
    For Each p In doc.Pages
        Examinar p.Shapes, p.Index, limiteTinta, resolucao
    Next p
    pasta = NovaPasta(doc)
    Set relatorio = CreateObject("Scripting.FileSystemObject").CreateTextFile(pasta & "auditoria.txt", False, True)
    relatorio.WriteLine "Ocorrencias: " & ocorrencias.Count
    For Each registro In ocorrencias
        relatorio.WriteLine registro
    Next registro
    relatorio.Close
    Set ocorrencias = Nothing
    If Not doc.PDFSettings.Load(estilo) Then Err.Raise 5, , "Estilo PDF indisponivel. Relatorio em " & pasta
    doc.PDFSettings.PublishRange = pdfWholeDocument
    doc.PublishToPDF pasta & "digital.pdf"
    MsgBox "Resultado salvo em " & pasta, vbInformation, "IBD"
    Exit Sub
Falha:
    MsgBox "PreflightDigital: " & Err.Description, vbExclamation, "IBD"
End Sub

Private Sub Avisar(ByVal s As Shape, ByVal pg As Long, ByVal motivo As String)
    ocorrencias.Add "P" & pg & " - " & motivo

End Sub

Private Sub Cor(ByVal s As Shape, ByVal pg As Long, ByVal c As Color, ByVal over As Boolean, ByVal local As String, ByVal teto As Double)
    If c.Type = cdrColorRGB Then Avisar s, pg, "RGB em " & local
    If c.Type <> cdrColorCMYK Then Exit Sub
    Dim total As Double
    total = c.CMYKCyan + c.CMYKMagenta + c.CMYKYellow + c.CMYKBlack
    If total = 400 Then Avisar s, pg, "CMYK 400% em " & local
    If total > teto Then Avisar s, pg, "Excesso de tinta em " & local & " (" & total & "%)"
    If total = 0 And over Then Avisar s, pg, "Branco em sobreimpressao (" & local & ")"
End Sub

Private Sub Examinar(ByVal lista As Shapes, ByVal pg As Long, ByVal teto As Double, ByVal ppi As Double)
    Dim s As Shape, pc As PowerClip, c As Color, tam As Double
    For Each s In lista
        If s.Type = cdrGroupShape Then
            Examinar s.Shapes, pg, teto, ppi
        Else
            Set pc = Nothing
            On Error Resume Next
            Set pc = s.PowerClip
            On Error GoTo 0
            If Not pc Is Nothing Then Examinar pc.Shapes, pg, teto, ppi

            If s.Type = cdrBitmapShape Then
                On Error Resume Next
                If s.Bitmap.Mode = cdrRGBColorImage Then Avisar s, pg, "Bitmap RGB"
                If s.Bitmap.ResolutionX < ppi Or s.Bitmap.ResolutionY < ppi Then Avisar s, pg, "Bitmap abaixo da resolucao alvo"
                On Error GoTo 0
            End If

            If s.Type = cdrTextShape Then Avisar s, pg, "Texto editavel; confira a exigencia de curvas"

            If s.CanHaveFill Then
                If s.Fill.Type = cdrUniformFill Then
                    Set c = s.Fill.UniformColor
                    Cor s, pg, c, s.OverprintFill, "preenchimento", teto
                    If s.Type = cdrTextShape And c.Type = cdrColorCMYK Then
                        tam = 0#
                        On Error Resume Next
                        tam = s.Text.Story.Size
                        On Error GoTo 0
                        If tam > 0 And tam <= 10 And c.CMYKBlack >= 85 And c.CMYKCyan + c.CMYKMagenta + c.CMYKYellow > 0 Then
                            Avisar s, pg, "Texto pequeno com preto composto"
                        End If
                    End If
                End If
            End If

            If s.CanHaveOutline Then
                If s.Outline.Type <> cdrNoOutline Then
                    Cor s, pg, s.Outline.Color, s.OverprintOutline, "contorno", teto
                    If Application.ConvertUnits(s.Outline.Width, ActiveDocument.Unit, cdrPoint) < 0.25 Then
                        Avisar s, pg, "Filete abaixo de 0,25 pt"
                    End If
                End If
            End If
        End If
    Next s
End Sub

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
