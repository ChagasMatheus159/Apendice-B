Attribute VB_Name = "Módulo1"
Option Explicit

' ============================================================================
' TCC – Pré-processamento em Excel
' Autor: Matheus Aquino Chagas
'
' Objetivo:
' 1) Unir OWID e OxCGRT em uma base diária (Base_Consolidada)
' 2) Agregar para painel semanal por país (PAINEL_FINAL_R)
' 3) Gerar diagnóstico de qualidade dos dados por país
'
' Observação:
' Este código foi escrito como ferramenta de aluno de graduação,
' não como pacote de produção.
' ============================================================================


' ---------------------------------------------------------------------------
' 1. Geração da base diária consolidada (OWID + Oxford)
'    Saída: aba "Base_Consolidada"
' ---------------------------------------------------------------------------
Sub GerarBaseConsolidada()

    Dim wsOWID As Worksheet, wsOxford As Worksheet, wsFinal As Worksheet
    Dim dictOxford As Object
    Dim lastRowOWID As Long, lastRowOxford As Long, i As Long
    Dim iso As String, dt As Date, key As String
    Dim arrEmergentes As Variant
    Dim outputRow As Long
    
    ' Colunas (mapeadas dinamicamente)
    Dim col_iso_owid As Long, col_date_owid As Long
    Dim col_cases As Long, col_vacc As Long, COL_TESTS As Long
    Dim col_iso_ox As Long, col_date_ox As Long
    Dim col_stringency As Long, COL_ESI As Long, col_masks As Long
    
    ' Auxiliares de data (Oxford às vezes vem como 20200101)
    Dim rawDate As Variant
    Dim y As Integer, m As Integer, d As Integer
    
    ' Abas de entrada
    Set wsOWID = ThisWorkbook.Sheets("OWID")
    Set wsOxford = ThisWorkbook.Sheets("Oxford")
    
    ' Mapeamento de colunas – OWID
    col_iso_owid = GetCol(wsOWID, "iso_code")
    col_date_owid = GetCol(wsOWID, "date")
    col_cases = GetCol(wsOWID, "new_cases")
    col_vacc = GetCol(wsOWID, "people_vaccinated_per_hundred")
    COL_TESTS = GetCol(wsOWID, "new_tests_per_thousand")
    
    ' Mapeamento de colunas – Oxford
    col_iso_ox = GetCol(wsOxford, "CountryCode")
    col_date_ox = GetCol(wsOxford, "Date")
    col_stringency = GetCol(wsOxford, "StringencyIndex_Average")
    COL_ESI = GetCol(wsOxford, "EconomicSupportIndex")
    col_masks = GetCol(wsOxford, "H6M_Facial Coverings")
    
    ' Checagem rápida
    If col_iso_owid = 0 Or col_iso_ox = 0 Or col_cases = 0 Or col_stringency = 0 Then
        MsgBox "Erro: Alguma coluna obrigatória não foi encontrada. Verifique cabeçalhos.", vbCritical
        Exit Sub
    End If
    
    ' Apaga saída anterior, se existir
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("Base_Consolidada").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsFinal = ThisWorkbook.Sheets.Add
    wsFinal.Name = "Base_Consolidada"
    
    ' Cabeçalhos
    wsFinal.Cells(1, 1).Value = "iso_code"
    wsFinal.Cells(1, 2).Value = "date"
    wsFinal.Cells(1, 3).Value = "epidemiological_week_start"
    wsFinal.Cells(1, 4).Value = "new_cases"
    wsFinal.Cells(1, 5).Value = "people_vaccinated_per_hundred"
    wsFinal.Cells(1, 6).Value = "new_tests_per_thousand"
    wsFinal.Cells(1, 7).Value = "StringencyIndex"
    wsFinal.Cells(1, 8).Value = "ESI"
    wsFinal.Cells(1, 9).Value = "Facial_Coverings"
    
    outputRow = 2
    
    ' Dicionário com Oxford por (ISO, Data)
    Set dictOxford = CreateObject("Scripting.Dictionary")
    lastRowOxford = wsOxford.Cells(wsOxford.Rows.Count, col_iso_ox).End(xlUp).Row
    
    For i = 2 To lastRowOxford
        
        iso = Trim(wsOxford.Cells(i, col_iso_ox).Value)
        rawDate = wsOxford.Cells(i, col_date_ox).Value
        
        ' Corrige data (número 20200101 ou data normal)
        If IsNumeric(rawDate) And Len(CStr(rawDate)) = 8 Then
            y = CInt(Left(CStr(rawDate), 4))
            m = CInt(Mid(CStr(rawDate), 5, 2))
            d = CInt(Right(CStr(rawDate), 2))
            dt = DateSerial(y, m, d)
        ElseIf IsDate(rawDate) Then
            dt = CDate(rawDate)
        Else
            On Error Resume Next
            dt = CDate(rawDate)
            If Err.Number <> 0 Then dt = 0
            On Error GoTo 0
        End If
        
        If dt > 0 Then
            key = iso & "|" & Format(dt, "yyyy-mm-dd")
            dictOxford(key) = wsOxford.Cells(i, col_stringency).Value & "|" & _
                              wsOxford.Cells(i, COL_ESI).Value & "|" & _
                              wsOxford.Cells(i, col_masks).Value
        End If
    Next i
    
    ' Cruzamento com OWID
    lastRowOWID = wsOWID.Cells(wsOWID.Rows.Count, col_iso_owid).End(xlUp).Row
    
    For i = 2 To lastRowOWID
        
        iso = Trim(wsOWID.Cells(i, col_iso_owid).Value)
        
        If IsInArray(iso, arrEmergentes) Then
            
            dt = wsOWID.Cells(i, col_date_owid).Value
            
            ' Janela da amostra
            If dt >= DateSerial(2020, 3, 1) And dt <= DateSerial(2021, 12, 31) Then
                
                key = iso & "|" & Format(dt, "yyyy-mm-dd")
                
                wsFinal.Cells(outputRow, 1).Value = iso
                wsFinal.Cells(outputRow, 2).Value = dt
                
                ' Semana epidemiológica simples (segunda-feira da semana)
                wsFinal.Cells(outputRow, 3).Value = dt - Weekday(dt, vbMonday) + 1
                
                ' Casos novos (0 se faltante ou não numérico)
                If IsNumeric(wsOWID.Cells(i, col_cases).Value) And _
                   Not IsEmpty(wsOWID.Cells(i, col_cases).Value) Then
                    wsFinal.Cells(outputRow, 4).Value = wsOWID.Cells(i, col_cases).Value
                Else
                    wsFinal.Cells(outputRow, 4).Value = 0
                End If
                
                wsFinal.Cells(outputRow, 5).Value = wsOWID.Cells(i, col_vacc).Value
                wsFinal.Cells(outputRow, 6).Value = wsOWID.Cells(i, COL_TESTS).Value
                
                If dictOxford.Exists(key) Then
                    Dim oxData As Variant
                    oxData = Split(dictOxford(key), "|")
                    wsFinal.Cells(outputRow, 7).Value = oxData(0)
                    wsFinal.Cells(outputRow, 8).Value = oxData(1)
                    wsFinal.Cells(outputRow, 9).Value = oxData(2)
                End If
                
                outputRow = outputRow + 1
            End If
        End If
    Next i
    
    MsgBox "Base_Consolidada gerada. Linhas: " & (outputRow - 2), vbInformation

End Sub


' ---------------------------------------------------------------------------
' 2. Agregação semanal por país
'    Saída: aba "PAINEL_FINAL_R" (usada pelo R)
' ---------------------------------------------------------------------------
Sub GerarPainelSemanal()

    Dim wsInput As Worksheet, wsOutput As Worksheet
    Dim lastRow As Long, r As Long, outRow As Long
    Dim currentISO As String, currentWeek As Date
    Dim nextISO As String, nextWeek As Date
    
    ' Acumuladores semanais
    Dim sumCases As Double
    Dim sumStringency As Double, countStringency As Long
    Dim sumESI As Double, countESI As Long
    Dim maxVacc As Double
    Dim sumTests As Double, countTests As Long
    
    Const C_ISO = 1
    Const C_WEEK = 3
    Const C_CASES = 4
    Const C_VACC = 5
    Const C_TESTS = 6
    Const C_STRINGENCY = 7
    Const C_ESI = 8
    
    Application.ScreenUpdating = False
    
    Set wsInput = ThisWorkbook.Sheets("Base_Consolidada")
    
    ' Ordena para garantir (ISO, Data)
    wsInput.Range("A1").CurrentRegion.Sort _
        Key1:=wsInput.Range("A1"), Order1:=xlAscending, _
        Key2:=wsInput.Range("B1"), Order2:=xlAscending, Header:=xlYes
    
    ' Limpa saída anterior
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("PAINEL_FINAL_R").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsOutput = ThisWorkbook.Sheets.Add
    wsOutput.Name = "PAINEL_FINAL_R"
    
    ' Cabeçalhos
    wsOutput.Cells(1, 1).Value = "iso_code"
    wsOutput.Cells(1, 2).Value = "week_date"
    wsOutput.Cells(1, 3).Value = "new_cases_week"
    wsOutput.Cells(1, 4).Value = "ln_cases"
    wsOutput.Cells(1, 5).Value = "d_ln_cases_y"
    wsOutput.Cells(1, 6).Value = "stringency_week"
    wsOutput.Cells(1, 7).Value = "esi_week"
    wsOutput.Cells(1, 8).Value = "vacc_week"
    wsOutput.Cells(1, 9).Value = "tests_week"
    
    lastRow = wsInput.Cells(wsInput.Rows.Count, 1).End(xlUp).Row
    outRow = 2
    
    currentISO = wsInput.Cells(2, C_ISO).Value
    currentWeek = wsInput.Cells(2, C_WEEK).Value
    
    ' Loop principal de agregação
    For r = 2 To lastRow
        
        sumCases = sumCases + val(wsInput.Cells(r, C_CASES).Value)
        
        If IsNumeric(wsInput.Cells(r, C_STRINGENCY).Value) Then
            sumStringency = sumStringency + wsInput.Cells(r, C_STRINGENCY).Value
            countStringency = countStringency + 1
        End If
        
        If IsNumeric(wsInput.Cells(r, C_ESI).Value) Then
            sumESI = sumESI + wsInput.Cells(r, C_ESI).Value
            countESI = countESI + 1
        End If
        
        If IsNumeric(wsInput.Cells(r, C_TESTS).Value) Then
            sumTests = sumTests + wsInput.Cells(r, C_TESTS).Value
            countTests = countTests + 1
        End If
        
        If val(wsInput.Cells(r, C_VACC).Value) > maxVacc Then
            maxVacc = val(wsInput.Cells(r, C_VACC).Value)
        End If
        
        ' Próxima linha para saber se fecho a semana
        If r < lastRow Then
            nextISO = wsInput.Cells(r + 1, C_ISO).Value
            nextWeek = wsInput.Cells(r + 1, C_WEEK).Value
        Else
            nextISO = ""
        End If
        
        If nextISO <> currentISO Or nextWeek <> currentWeek Then
            
            Dim lnVal As Double
            lnVal = Log(sumCases + 1)
            
            wsOutput.Cells(outRow, 1).Value = currentISO
            wsOutput.Cells(outRow, 2).Value = currentWeek
            wsOutput.Cells(outRow, 3).Value = sumCases
            wsOutput.Cells(outRow, 4).Value = lnVal
            
            If outRow > 2 And wsOutput.Cells(outRow - 1, 1).Value = currentISO Then
                wsOutput.Cells(outRow, 5).Value = lnVal - wsOutput.Cells(outRow - 1, 4).Value
            End If
            
            If countStringency > 0 Then
                wsOutput.Cells(outRow, 6).Value = sumStringency / countStringency
            End If
            
            If countESI > 0 Then
                wsOutput.Cells(outRow, 7).Value = sumESI / countESI
            End If
            
            wsOutput.Cells(outRow, 8).Value = maxVacc
            
            If countTests > 0 Then
                wsOutput.Cells(outRow, 9).Value = sumTests / countTests
            End If
            
            ' Reseta acumuladores
            sumCases = 0
            sumStringency = 0
            countStringency = 0
            sumESI = 0
            countESI = 0
            sumTests = 0
            countTests = 0
            maxVacc = 0
            
            outRow = outRow + 1
            currentISO = nextISO
            currentWeek = nextWeek
        End If
    Next r
    
    wsOutput.Columns.AutoFit
    Application.ScreenUpdating = True
    
    MsgBox "PAINEL_FINAL_R pronto. Use esta aba como entrada no R.", vbInformation

End Sub


' ---------------------------------------------------------------------------
' 3. Diagnóstico de qualidade da base semanal
'    Saída: "RELATORIO_QUALIDADE"
' ---------------------------------------------------------------------------
Sub DiagnosticoQualidadeDados()

    Dim wsInput As Worksheet, wsReport As Worksheet
    Dim dictData As Object
    Dim lastRow As Long, i As Long, r As Long
    Dim iso As String, dt As Date
    Dim arrMetrics As Variant
    Dim strVal As Variant, esiVal As Variant, testVal As Variant
    
    Const COL_ISO = 1
    Const COL_DATE = 2
    Const COL_STR = 6
    Const COL_ESI = 7
    Const COL_TESTS = 9
    
    Application.ScreenUpdating = False
    Set wsInput = ThisWorkbook.Sheets("PAINEL_FINAL_R")
    
    On Error Resume Next
    Application.DisplayAlerts = False
    ThisWorkbook.Sheets("RELATORIO_QUALIDADE").Delete
    Application.DisplayAlerts = True
    On Error GoTo 0
    
    Set wsReport = ThisWorkbook.Sheets.Add
    wsReport.Name = "RELATORIO_QUALIDADE"
    
    With wsReport
        .Range("A1:I1").Value = Array("País (ISO)", "Total Semanas", "Início", "Fim", _
                                      "Missing Stringency", "Missing ESI", "Missing Tests", _
                                      "% Falha Geral", "Status Sugerido")
        .Range("A1:I1").Font.Bold = True
    End With
    
    Set dictData = CreateObject("Scripting.Dictionary")
    lastRow = wsInput.Cells(wsInput.Rows.Count, 1).End(xlUp).Row
    
    ' Loop de auditoria
    For i = 2 To lastRow
        
        iso = wsInput.Cells(i, COL_ISO).Value
        dt = wsInput.Cells(i, COL_DATE).Value
        
        strVal = wsInput.Cells(i, COL_STR).Value
        esiVal = wsInput.Cells(i, COL_ESI).Value
        testVal = wsInput.Cells(i, COL_TESTS).Value
        
        If Not dictData.Exists(iso) Then
            ' Array: Total, MissStr, MissESI, MissTests, MinDate, MaxDate
            dictData(iso) = Array(0, 0, 0, 0, dt, dt)
        End If
        
        arrMetrics = dictData(iso)
        
        arrMetrics(0) = arrMetrics(0) + 1
        
        If dt < arrMetrics(4) Then arrMetrics(4) = dt
        If dt > arrMetrics(5) Then arrMetrics(5) = dt
        
        If IsEmpty(strVal) Or strVal = "" Then arrMetrics(1) = arrMetrics(1) + 1
        If IsEmpty(esiVal) Or esiVal = "" Then arrMetrics(2) = arrMetrics(2) + 1
        If IsEmpty(testVal) Or testVal = "" Or testVal = 0 Then arrMetrics(3) = arrMetrics(3) + 1
        
        dictData(iso) = arrMetrics
    Next i
    
    ' Impressão do relatório
    r = 2
    Dim key As Variant
    Dim totalWeeks As Long, missS As Long, missE As Long, missT As Long
    Dim pctFault As Double
    
    For Each key In dictData.Keys
        
        arrMetrics = dictData(key)
        totalWeeks = arrMetrics(0)
        missS = arrMetrics(1)
        missE = arrMetrics(2)
        missT = arrMetrics(3)
        
        wsReport.Cells(r, 1).Value = key
        wsReport.Cells(r, 2).Value = totalWeeks
        wsReport.Cells(r, 3).Value = arrMetrics(4)
        wsReport.Cells(r, 4).Value = arrMetrics(5)
        wsReport.Cells(r, 5).Value = missS
        wsReport.Cells(r, 6).Value = missE
        wsReport.Cells(r, 7).Value = missT
        
        If totalWeeks > 0 Then
            pctFault = (missS + missE + missT) / (3 * totalWeeks)
        Else
            pctFault = 1
        End If
        
        wsReport.Cells(r, 8).Value = pctFault
        wsReport.Cells(r, 8).NumberFormat = "0.0%"
        
        If pctFault < 0.15 And totalWeeks > 50 Then
            wsReport.Cells(r, 9).Value = "APROVADO"
        Else
            wsReport.Cells(r, 9).Value = "EXCLUIR"
        End If
        
        r = r + 1
    Next key
    
    wsReport.Columns.AutoFit
    wsReport.Range("A1").CurrentRegion.Sort _
        Key1:=wsReport.Range("I1"), Order1:=xlAscending, _
        Key2:=wsReport.Range("H1"), Order2:=xlAscending, Header:=xlYes
    
    Application.ScreenUpdating = True
    MsgBox "Diagnóstico concluído. Verifique a aba RELATORIO_QUALIDADE.", vbInformation

End Sub


' ---------------------------------------------------------------------------
' Funções auxiliares
' ---------------------------------------------------------------------------
Function GetCol(ws As Worksheet, colName As String) As Long
    Dim rng As Range
    Set rng = ws.Rows(1).Find(What:=colName, LookIn:=xlValues, LookAt:=xlWhole)
    If Not rng Is Nothing Then
        GetCol = rng.Column
    Else
        GetCol = 0
    End If
End Function

Function IsInArray(val As String, arr As Variant) As Boolean
    Dim element As Variant
    For Each element In arr
        If element = val Then
            IsInArray = True
            Exit Function
        End If
    Next element
    IsInArray = False
End Function


