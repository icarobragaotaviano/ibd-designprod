Attribute VB_Name = "IBD_CalendarioAnual"
' @ibd-id coreldraw/calendario-anual
' @ibd-titulo Calendário anual
' @ibd-descricao Gera 12 páginas com datas editáveis, domingos e feriados nacionais fixos em destaque.
' @ibd-app coreldraw
' @ibd-versao 3.0.0
' @ibd-tags coreldraw, vba, calendario anual
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub CalendarioAnual()
    On Error GoTo Falha
    Dim ano As Double
    If Not PedirNumero("Ano do calendario", ano, Year(Date), 1900, 9998, True) Then Exit Sub
    Dim dia As Long, pos As Long, semana As Variant, t As Shape, camada As Layer
    semana = Array("Dom", "Seg", "Ter", "Qua", "Qui", "Sex", "Sab")

    Dim doc As Document, pg As Page, i As Long, x As Double, y As Double
    Set doc = Application.CreateDocument
    doc.Unit = cdrMillimeter

    For i = 1 To 12
        If i = 1 Then Set pg = doc.ActivePage Else Set pg = doc.AddPages(1)
        pg.Activate
        pg.SetSize 210, 150
        pg.Name = Format$(DateSerial(ano, i, 1), "mmmm yyyy")
        Set camada = pg.ActiveLayer
        camada.CreateArtisticText pg.LeftX + 12, pg.TopY - 18, pg.Name
        For dia = 0 To 6
            camada.CreateArtisticText pg.LeftX + 12 + dia * 28, pg.TopY - 34, semana(dia), , , "Arial", 14
        Next dia
        For dia = 1 To Day(DateSerial(ano, i + 1, 0))
            pos = Weekday(DateSerial(ano, i, 1), vbSunday) - 2 + dia
            x = pg.LeftX + 12 + (pos Mod 7) * 28
            y = pg.TopY - 50 - (pos \ 7) * 16
            Set t = camada.CreateArtisticText(x, y, CStr(dia), , , "Arial", 16)
            If pos Mod 7 = 0 Or InStr("|101|421|501|907|1012|1102|1115|1120|1225|", "|" & (i * 100 + dia) & "|") > 0 Then
                t.Fill.ApplyUniformFill CreateCMYKColor(0, 100, 100, 0)
            End If
        Next dia
        camada.CreateArtisticText pg.LeftX + 12, pg.BottomY + 6, "Anotacoes", , , "Arial", 9
    Next i
    Exit Sub
Falha:
    MsgBox "CalendarioAnual: " & Err.Description, vbExclamation, "IBD"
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
