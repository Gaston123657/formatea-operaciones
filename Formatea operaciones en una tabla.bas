Attribute VB_Name = "Módulo1"
Option Explicit

Private Const SRC_SHEET As String = "Estado de ordenes por Manager"
Private Const OUT_SHEET As String = "Consolidado"

Public Sub Consolidar_EstadoOrdenesPorManager()
    Dim wb As Workbook: Set wb = ThisWorkbook
    Dim wsS As Worksheet, wsO As Worksheet
    Dim lastRow As Long, r As Long, outR As Long
    Dim curTicker As String, curCcte As String, curApellido As String, curNombre As String
    Dim txt As String
    
    On Error GoTo EH
    
    Set wsS = wb.Worksheets(SRC_SHEET)
    Set wsO = GetOrCreateSheet(wb, OUT_SHEET)
    
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False
    
    ' 1) Descombinar toda la hoja (tu paso 1)
    wsS.Cells.UnMerge
    
    ' 2) Preparar salida
    wsO.Cells.Clear
    wsO.Range("A1:M1").Value = Array( _
        "CCTE", "Nombre", "Apellido", "Ticker", "Nominales", "Precio", "Cpte", _
        "Fecha", "Hora", "Número", "Plazo", "Validez", "Estado" _
    )
    outR = 2
    
    lastRow = wsS.Cells(wsS.Rows.Count, "A").End(xlUp).Row
    
    curTicker = "": curCcte = "": curApellido = "": curNombre = ""
    
    r = 1
    Do While r <= lastRow
        txt = Trim$(CStr(wsS.Cells(r, "A").Value))
        
        ' A) Header del cliente: "TICKER - CCTE APELLIDO, NOMBRE"
        If IsClientHeader(txt) Then
            ParseClientHeader txt, curTicker, curCcte, curApellido, curNombre
            r = r + 1
            GoTo ContinueLoop
        End If
        
        ' B) Fila de títulos: "Acción"
        If LCase$(txt) = "acción" Or LCase$(txt) = "accion" Then
            Dim rr As Long
            rr = r + 1
            
            ' Puede haber 1 o varias filas de datos consecutivas
            Do While rr <= lastRow And IsDataRow(wsS, rr)
                wsO.Cells(outR, 1).Value = curCcte
                wsO.Cells(outR, 2).Value = curNombre
                wsO.Cells(outR, 3).Value = curApellido
                wsO.Cells(outR, 4).Value = curTicker
                
                ' Layout real según tu imagen:
                ' B Cantidad, C Precio, D Cpte, E Fecha, F Hora, G Número, H Plazo, I Validez, J Estado
                wsO.Cells(outR, 5).Value = wsS.Cells(rr, "B").Value   ' Nominales
                wsO.Cells(outR, 6).Value = wsS.Cells(rr, "C").Value   ' Precio
                wsO.Cells(outR, 7).Value = wsS.Cells(rr, "D").Value   ' Cpte
                wsO.Cells(outR, 8).Value = wsS.Cells(rr, "E").Value   ' Fecha
                wsO.Cells(outR, 9).Value = wsS.Cells(rr, "F").Value   ' Hora
                wsO.Cells(outR, 10).Value = wsS.Cells(rr, "G").Value  ' Número
                wsO.Cells(outR, 11).Value = wsS.Cells(rr, "H").Value  ' Plazo
                wsO.Cells(outR, 12).Value = wsS.Cells(rr, "I").Value  ' Validez
                wsO.Cells(outR, 13).Value = wsS.Cells(rr, "J").Value  ' Estado
                
                outR = outR + 1
                rr = rr + 1
            Loop
            
            ' Saltamos a donde terminó el bloque de datos
            r = rr
            GoTo ContinueLoop
        End If
        
        r = r + 1
        
ContinueLoop:
    Loop
    
    wsO.Columns("A:M").AutoFit
    
SAFE_EXIT:
    Application.EnableEvents = True
    Application.Calculation = xlCalculationAutomatic
    Application.ScreenUpdating = True
    
    MsgBox "Listo. Filas consolidadas: " & (outR - 2), vbInformation
    Exit Sub
    
EH:
    MsgBox "Error: " & Err.Number & " - " & Err.Description, vbCritical
    Resume SAFE_EXIT
End Sub

'--------------------------
' Helpers
'--------------------------
Private Function GetOrCreateSheet(ByVal wb As Workbook, ByVal sheetName As String) As Worksheet
    On Error Resume Next
    Set GetOrCreateSheet = wb.Worksheets(sheetName)
    On Error GoTo 0
    
    If GetOrCreateSheet Is Nothing Then
        Set GetOrCreateSheet = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        GetOrCreateSheet.Name = sheetName
    End If
End Function

Private Function IsClientHeader(ByVal s As String) As Boolean
    ' Detecta: "TICKER - CCTE APELLIDO, NOMBRE"
    ' (Acepta guion con o sin espacios)
    Dim p As Long, leftPart As String, rightPart As String, ccteTok As String
    
    s = Trim$(s)
    If Len(s) = 0 Then Exit Function
    
    ' Evitar encabezados del reporte
    If InStr(1, s, "Usuario", vbTextCompare) > 0 Then Exit Function
    If InStr(1, s, "Comitente", vbTextCompare) > 0 Then Exit Function
    If InStr(1, s, "Estado de ordenes", vbTextCompare) > 0 Then Exit Function
    
    p = InStr(1, s, "-", vbTextCompare)
    If p = 0 Then Exit Function
    
    leftPart = Trim$(Left$(s, p - 1))
    rightPart = Trim$(Mid$(s, p + 1))
    
    If Len(leftPart) = 0 Or Len(rightPart) = 0 Then Exit Function
    
    ' primer token de rightPart debe ser CCTE numérico
    ccteTok = Split(rightPart & " ", " ")(0)
    IsClientHeader = IsNumeric(ccteTok)
End Function

Private Sub ParseClientHeader(ByVal s As String, ByRef ticker As String, ByRef ccte As String, ByRef apellido As String, ByRef nombre As String)
    Dim p As Long, leftPart As String, rightPart As String
    Dim rest As String, commaPos As Long
    
    p = InStr(1, s, "-", vbTextCompare)
    leftPart = Trim$(Left$(s, p - 1))
    rightPart = Trim$(Mid$(s, p + 1))
    
    ticker = leftPart
    
    ' rightPart: "52391 MURILLO VALDEZ, KATIANA"
    ccte = Split(rightPart & " ", " ")(0)
    rest = Trim$(Mid$(rightPart, Len(ccte) + 1))
    
    ' rest: "MURILLO VALDEZ, KATIANA"
    commaPos = InStr(1, rest, ",", vbTextCompare)
    If commaPos > 0 Then
        apellido = Trim$(Left$(rest, commaPos - 1))
        nombre = Trim$(Mid$(rest, commaPos + 1))
    Else
        apellido = Trim$(rest)
        nombre = ""
    End If
End Sub

Private Function IsDataRow(ByVal ws As Worksheet, ByVal r As Long) As Boolean
    ' Data row válida si:
    ' - B (Cantidad) tiene algo numérico
    ' - D (Cpte) no está vacío
    Dim vB As Variant, vD As String
    
    vB = ws.Cells(r, "B").Value
    vD = Trim$(CStr(ws.Cells(r, "D").Value))
    
    If Len(vD) = 0 Then Exit Function
    
    IsDataRow = (IsNumeric(vB) Or LooksLikeNumber(vB))
End Function

Private Function LooksLikeNumber(ByVal v As Variant) As Boolean
    Dim s As String
    s = Trim$(CStr(v))
    If Len(s) = 0 Then Exit Function
    
    s = Replace(s, ".", "")
    s = Replace(s, ",", ".")
    LooksLikeNumber = IsNumeric(s)
End Function


