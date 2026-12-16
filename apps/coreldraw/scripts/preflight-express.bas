Attribute VB_Name = "IBD_PreflightRapido"
' @ibd-id coreldraw/preflight-express
' @ibd-titulo Preflight rápido
' @ibd-descricao Corrige pretos compostos finos e permite converter textos em curvas numa cópia CDR.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, preflight express
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub PreflightRapido()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    Dim tamTexto As Double
    If Not PedirNumero("Limite de texto pequeno em pontos", tamTexto, 10, 0, 1000) Then Exit Sub
    Dim tamLinha As Double
    If Not PedirNumero("Limite de traco fino em pontos", tamLinha, 0.5, 0, 100) Then Exit Sub
    Dim curvas As Boolean
    If Not PedirSimNao("Converter os textos em curvas na copia?", curvas) Then Exit Sub
    Dim pasta As String, copia As Document, p As Page, arquivo As String
    If doc.Dirty Or LCase$(Right$(doc.FullFileName, 4)) <> ".cdr" Then Err.Raise 5, , "Salve o CDR primeiro."
    pasta = NovaPasta(doc)
    arquivo = pasta & "preflight.cdr"
    FileCopy doc.FullFileName, arquivo
    Set copia = Application.OpenDocument(arquivo)
    For Each p In copia.Pages
        p.Activate
        Corrigir p.Shapes, tamTexto, tamLinha, curvas
    Next p
    copia.Save
    MsgBox "Copia salva em " & arquivo, vbInformation, "IBD"
    Exit Sub
Falha:
    MsgBox "PreflightRapido: " & Err.Description, vbExclamation, "IBD"
End Sub

Private Function Composto(ByVal c As Color) As Boolean
    If c.Type <> cdrColorCMYK Then Exit Function
    Composto = c.CMYKBlack >= 85 And c.CMYKCyan + c.CMYKMagenta + c.CMYKYellow > 0
End Function

Private Sub Corrigir(ByVal itens As Shapes, ByVal tamTexto As Double, ByVal tamLinha As Double, ByVal curvas As Boolean)
    Dim i As Long, s As Shape, pc As PowerClip
    For i = itens.Count To 1 Step -1
        Set s = itens(i)
        If s.Layer.Editable And Not s.Locked Then
            If s.Type = cdrGroupShape Then
                Corrigir s.Shapes, tamTexto, tamLinha, curvas
            Else
                Set pc = Nothing
                On Error Resume Next
                Set pc = s.PowerClip
                On Error GoTo 0
                If Not pc Is Nothing Then Corrigir pc.Shapes, tamTexto, tamLinha, curvas
                If s.CanHaveOutline Then
                    If s.Outline.Type <> cdrNoOutline Then
                        If Application.ConvertUnits(s.Outline.Width, ActiveDocument.Unit, cdrPoint) <= tamLinha Then
                            If Composto(s.Outline.Color) Then s.Outline.Color.CMYKAssign 0, 0, 0, 100
                        End If
                    End If
                End If
                If s.Type = cdrTextShape Then
                    If s.Text.Story.Size > 0 And s.Text.Story.Size <= tamTexto And s.Fill.Type = cdrUniformFill Then
                        If Composto(s.Fill.UniformColor) Then s.Fill.ApplyUniformFill CreateCMYKColor(0, 0, 0, 100)
                    End If
                    If curvas Then s.ConvertToCurves
                End If
            End If
        End If
    Next i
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

Private Function PedirSimNao(ByVal pergunta As String, ByRef valor As Boolean) As Boolean
    Dim resposta As Long
    resposta = MsgBox(pergunta, vbYesNoCancel + vbQuestion, "IBD")
    If resposta = vbCancel Then Exit Function
    valor = (resposta = vbYes)
    PedirSimNao = True
End Function
