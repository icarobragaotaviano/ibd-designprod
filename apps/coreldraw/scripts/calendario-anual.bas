Attribute VB_Name = "IBD_CalendarioAnual"
' @ibd-id coreldraw/calendario-anual
' @ibd-titulo Calendário anual
' @ibd-descricao Gera 12 páginas com datas editáveis, domingos e feriados nacionais fixos em destaque.
' @ibd-app coreldraw
' @ibd-versao 1.0.0
' @ibd-tags coreldraw, vba, calendario anual
' @ibd-doc docs/coreldraw.md

Option Explicit

Public Sub CalendarioAnual()
    On Error GoTo Falha
    Dim ano As Long, dia As Long, pos As Long, semana As Variant, t As Shape, camada As Layer
    ano = Year(Date)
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
    Debug.Print "CalendarioAnual: " & Err.Description
End Sub
