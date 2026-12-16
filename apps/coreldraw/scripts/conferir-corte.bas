Attribute VB_Name = "IBD_ConferirCorte"
' @ibd-id coreldraw/conferir-corte
' @ibd-titulo Conferir corte
' @ibd-descricao Relata curvas abertas, possíveis duplicatas e dimensões menores que a fresa.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, conferir corte
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub ConferirCorte()
    On Error GoTo Falha
    If Documents.Count = 0 Then MsgBox "Abra um documento no CorelDRAW.", vbExclamation, "IBD": Exit Sub
    Dim doc As Document, pg As Page
    Set doc = ActiveDocument
    Set pg = doc.ActivePage
    If ActiveSelectionRange.Count = 0 Then Err.Raise 5, , "Selecione a arte primeiro."
    Dim fresa As Double
    If Not PedirNumero("Diametro da fresa em mm (0 para plotter)", fresa, 3, 0, 10000) Then Exit Sub
    Dim anterior As cdrUnit, iniciou As Boolean
    anterior = doc.Unit
    doc.BeginCommandGroup "ConferirCorte"
    iniciou = True
    doc.Unit = cdrMillimeter
    Dim vistos As Object, relatorio As Object, chave As String, s As Shape, caminho As SubPath
    Dim i As Long, pasta As String
    pasta = NovaPasta(doc)
    Set relatorio = CreateObject("Scripting.FileSystemObject").CreateTextFile(pasta & "corte.txt", False, True)
    Set vistos = CreateObject("Scripting.Dictionary")
    For Each s In ActiveSelectionRange
        i = i + 1
        If s.Type = cdrCurveShape Then
            For Each caminho In s.Curve.SubPaths
                If Not caminho.Closed Then relatorio.WriteLine i & " - Aberto"
            Next caminho
            chave = Round(s.LeftX, 3) & "|" & Round(s.BottomY, 3) & "|" & Round(s.SizeWidth, 3) & "|" & Round(s.SizeHeight, 3) & "|" & Round(s.Curve.Length, 3)
            If vistos.Exists(chave) Then
                relatorio.WriteLine i & " - Possivel duplicata de " & vistos(chave)
            Else
                vistos.Add chave, i
            End If
            If s.SizeWidth < fresa Or s.SizeHeight < fresa Then relatorio.WriteLine i & " - Menor que a fresa"
        Else
            relatorio.WriteLine i & " - Objeto nao convertido em curva"
        End If
    Next s
    relatorio.WriteLine "Objetos examinados: " & i
    relatorio.Close
    MsgBox "Relatorio salvo em " & pasta & "corte.txt", vbInformation, "IBD"
Fim:
    On Error Resume Next
    If iniciou Then
        doc.Unit = anterior
        doc.EndCommandGroup
    End If
    Exit Sub
Falha:
    MsgBox "ConferirCorte: " & Err.Description, vbExclamation, "IBD"
    Resume Fim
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
