Sub GenerarReporteComparativoFinal_Dinamico()
    ' =====================================================================
    ' DECLARACIÓN DE VARIABLES
    ' =====================================================================
    Dim wb As Workbook
    Dim wsDatos As Worksheet, wsReporte As Worksheet
    Dim ultimaFila As Long, i As Long
    
    Dim dicMesesUnicos As Object, mes1_nombre As String, mes2_nombre As String, mesActual As String, mes As Variant
    
    ' --- Estructuras de datos ---
    Dim dicSumaProvision As Object, dicSaldoFinal As Object, dicDatosPorMes As Object
    Dim dicSumaProvFact As Object, dicSumaProvManualOC As Object
    
    ' *** NUEVA VARIABLE PARA USUARIOS ***
    Dim dicUsuarios As Object
    
    Dim poNumber As String, tipologia As String, montoFuncional As Double, ordenCompra As String
    Dim usuario As String ' *** NUEVA VARIABLE ***
    
    ' --- Variables de control de diseño ---
    Dim filaInicioBloque As Long, filaMaxBloque As Long
    Dim endRow1 As Long, endRow2 As Long, endRow3 As Long, endRow4 As Long, endRow5 As Long, endRow6 As Long, endRow7 As Long ' *** AGREGADO endRow7 ***

    ' =====================================================================
    ' CONFIGURACIÓN INICIAL Y VALIDACIÓN DE HOJAS
    ' =====================================================================
    Application.ScreenUpdating = False
    Set wb = ThisWorkbook
    
    On Error Resume Next
    Set wsDatos = wb.Sheets("DATOS_IMPORTADOS")
    On Error GoTo 0
    If wsDatos Is Nothing Then
        MsgBox "No se encontró la hoja 'DATOS_IMPORTADOS'.", vbCritical
        Exit Sub
    End If
    
    ' =====================================================================
    ' PASO 1: IDENTIFICAR Y VALIDAR LOS MESES EN LOS DATOS
    ' =====================================================================
    Set dicMesesUnicos = CreateObject("Scripting.Dictionary")
    ultimaFila = wsDatos.Cells(wsDatos.Rows.Count, "A").End(xlUp).Row
    For i = 8 To ultimaFila
        mesActual = LCase(Trim(CStr(wsDatos.Cells(i, "B").Value)))
        If mesActual <> "" And Not dicMesesUnicos.Exists(mesActual) Then dicMesesUnicos.Add mesActual, True
    Next i
    If dicMesesUnicos.Count <> 2 Then
        MsgBox "Se esperaban datos de 2 meses, pero se encontraron " & dicMesesUnicos.Count & ".", vbExclamation, "Error de Datos"
        Exit Sub
    End If
    Dim arrMeses As Variant: arrMeses = dicMesesUnicos.Keys
    If MesANumero(arrMeses(0)) < MesANumero(arrMeses(1)) Then
        mes1_nombre = arrMeses(0): mes2_nombre = arrMeses(1)
    Else
        mes1_nombre = arrMeses(1): mes2_nombre = arrMeses(0)
    End If
    
    ' =====================================================================
    ' PASO 2: INICIALIZAR ESTRUCTURAS DE DATOS
    ' =====================================================================
    Set dicSumaProvision = CreateObject("Scripting.Dictionary")
    Set dicSaldoFinal = CreateObject("Scripting.Dictionary")
    Set dicDatosPorMes = CreateObject("Scripting.Dictionary")
    Set dicSumaProvFact = CreateObject("Scripting.Dictionary")
    Set dicSumaProvManualOC = CreateObject("Scripting.Dictionary")
    
    ' *** NUEVA INICIALIZACIÓN PARA USUARIOS ***
    Set dicUsuarios = CreateObject("Scripting.Dictionary")
    
    dicSumaProvision(mes1_nombre) = 0: dicSumaProvision(mes2_nombre) = 0
    dicSaldoFinal(mes1_nombre) = 0: dicSaldoFinal(mes2_nombre) = 0
    Set dicDatosPorMes(mes1_nombre) = CreateObject("Scripting.Dictionary")
    Set dicDatosPorMes(mes2_nombre) = CreateObject("Scripting.Dictionary")
    Set dicSumaProvFact(mes1_nombre) = CreateObject("Scripting.Dictionary")
    Set dicSumaProvFact(mes2_nombre) = CreateObject("Scripting.Dictionary")
    Set dicSumaProvManualOC(mes1_nombre) = CreateObject("Scripting.Dictionary")
    Set dicSumaProvManualOC(mes2_nombre) = CreateObject("Scripting.Dictionary")
    
    ' *** INICIALIZAR DICCIONARIOS DE USUARIOS POR MES ***
    Set dicUsuarios(mes1_nombre) = CreateObject("Scripting.Dictionary")
    Set dicUsuarios(mes2_nombre) = CreateObject("Scripting.Dictionary")

    ' =====================================================================
    ' PASO 3: PROCESAR DATOS Y ALMACENARLOS
    ' =====================================================================
    For i = 8 To ultimaFila
        ordenCompra = Trim(CStr(wsDatos.Cells(i, "H").Value))
        tipologia = UCase(Trim(CStr(wsDatos.Cells(i, "I").Value)))
        montoFuncional = 0: If IsNumeric(wsDatos.Cells(i, "S").Value) Then montoFuncional = CDbl(wsDatos.Cells(i, "S").Value)
        mesActual = LCase(Trim(CStr(wsDatos.Cells(i, "B").Value)))
        usuario = Trim(CStr(wsDatos.Cells(i, "V").Value)) ' *** CAPTURAR USUARIO DE COLUMNA V ***
        
        dicSaldoFinal(mesActual) = dicSaldoFinal(mesActual) + montoFuncional
        If ordenCompra = "" And tipologia = "PROVISION MANUAL" Then dicSumaProvision(mesActual) = dicSumaProvision(mesActual) + montoFuncional
        
        ' *** PROCESAMIENTO DE USUARIOS ***
        If usuario <> "" Then
            Dim dicUsuariosMes As Object: Set dicUsuariosMes = dicUsuarios(mesActual)
            If Not dicUsuariosMes.Exists(usuario) Then
                dicUsuariosMes.Add usuario, 0
            End If
            dicUsuariosMes(usuario) = dicUsuariosMes(usuario) + montoFuncional
        End If
        
        ' Lógica de recolección existente
        If ordenCompra <> "" Then
            If Not IsNumeric(ordenCompra) Then
                ' Si no es numérica y no se va a procesar, simplemente se salta esta OC
            Else
                ' Si es numérico, procede con la lógica de clasificación existente
                If (tipologia = "PROVISION MANUAL" Or tipologia = "FACTURA") Then
                    Dim dicMesProvFact As Object: Set dicMesProvFact = dicSumaProvFact(mesActual)
                    If Not dicMesProvFact.Exists(ordenCompra) Then dicMesProvFact.Add ordenCompra, CreateObject("Scripting.Dictionary")
                    dicMesProvFact(ordenCompra)(tipologia) = dicMesProvFact(ordenCompra)(tipologia) + montoFuncional
                End If
                
                If (tipologia = "PROVISION MANUAL" Or tipologia = "PROVISION DE ORDEN DE COMPRA") Then
                    Dim dicMesProvManualOC As Object: Set dicMesProvManualOC = dicSumaProvManualOC(mesActual)
                    If Not dicMesProvManualOC.Exists(ordenCompra) Then dicMesProvManualOC.Add ordenCompra, CreateObject("Scripting.Dictionary")
                    dicMesProvManualOC(ordenCompra)(tipologia) = dicMesProvManualOC(ordenCompra)(tipologia) + montoFuncional
                End If
                
                Dim dicActual As Object: Set dicActual = dicDatosPorMes(mesActual)
                If Not dicActual.Exists(ordenCompra) Then dicActual.Add ordenCompra, Array(0, 0, CreateObject("Scripting.Dictionary"))
                Dim datosOC As Variant: datosOC = dicActual(ordenCompra)
                datosOC(0) = datosOC(0) + montoFuncional
                If tipologia = "PROVISION DE ORDEN DE COMPRA" Or tipologia = "FACTURA" Then datosOC(1) = datosOC(1) + montoFuncional
                datosOC(2)(tipologia) = True
                dicActual(ordenCompra) = datosOC
            End If
        End If
    Next i
    
    ' =====================================================================
    ' PASO 3.5: DE-DUPLICACIÓN DE OCs CON 3 TIPOLOGÍAS
    ' =====================================================================
    For Each mes In dicDatosPorMes.Keys
        Dim masterDic As Object: Set masterDic = dicDatosPorMes(mes)
        Dim dicPF As Object: Set dicPF = dicSumaProvFact(mes)
        Dim dicPMOC As Object: Set dicPMOC = dicSumaProvManualOC(mes)
        
        Dim claveOC As Variant
        For Each claveOC In masterDic.Keys
            Dim dicTipos As Object: Set dicTipos = masterDic(claveOC)(2)
            
            If dicTipos.Exists("PROVISION DE ORDEN DE COMPRA") And _
               dicTipos.Exists("FACTURA") And _
               dicTipos.Exists("PROVISION MANUAL") Then
               
                If dicPF.Exists(claveOC) Then dicPF.Remove claveOC
                If dicPMOC.Exists(claveOC) Then dicPMOC.Remove claveOC
            End If
        Next claveOC
    Next mes
    
    ' =====================================================================
    ' PASO 4: GENERAR REPORTE
    ' =====================================================================
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Sheets("Reporte_Comparativo_Final").Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    
    Set wsReporte = wb.Sheets.Add(After:=wsDatos)
    wsReporte.Name = "Reporte_Comparativo_Final"

    With wsReporte
        .Cells(1, 1).Value = "Reporte Analítico de Provisiones y Saldos"
        .Range("A1:V1").Merge: .Range("A1").Font.Bold = True: .Range("A1").Font.Size = 14 ' Rango extendido
        
        .Cells(3, 1).Value = "RESUMEN EJECUTIVO": .Range("A3:D3").Merge: .Range("A3").Font.Bold = True: .Range("A3").Interior.Color = RGB(68, 84, 106): .Range("A3").Font.Color = vbWhite
        .Cells(4, 1).Value = "CONCEPTO": .Cells(4, 2).Value = NombreMesCompleto(mes1_nombre): .Cells(4, 3).Value = NombreMesCompleto(mes2_nombre): .Cells(4, 4).Value = "VARIACION"
        With .Range("A4:D4"): .Font.Bold = True: .Interior.Color = RGB(221, 221, 221): End With
        .Cells(5, 1).Value = "Saldo Total del Mes": .Cells(5, 2).Value = dicSaldoFinal(mes1_nombre): .Cells(5, 3).Value = dicSaldoFinal(mes2_nombre): .Cells(5, 4).Formula = "=C5-B5"
        .Cells(6, 1).Value = "Provisiones Manuales sin OC": .Cells(6, 2).Value = dicSumaProvision(mes1_nombre): .Cells(6, 3).Value = dicSumaProvision(mes2_nombre): .Cells(6, 4).Formula = "=C6-B6"
        With .Range("B5:D6"): .NumberFormat = "#,##0.00": .HorizontalAlignment = xlRight: End With
        
        filaInicioBloque = 9

        .Cells(filaInicioBloque - 1, 1).Value = "ANÁLISIS DE DETALLE - " & UCase(NombreMesCompleto(mes1_nombre))
        .Range("A" & filaInicioBloque - 1 & ":V" & filaInicioBloque - 1).Merge: .Range("A" & filaInicioBloque - 1).Font.Bold = True: .Range("A" & filaInicioBloque - 1).Interior.Color = RGB(255, 235, 156)
        
        endRow1 = EscribirTabla(wsReporte, filaInicioBloque, "A", "B", "Suma (PM Y Factura)", dicSumaProvFact(mes1_nombre), 1)
        endRow2 = EscribirTabla(wsReporte, filaInicioBloque, "D", "E", "Suma (PM Y Prov. OC)", dicSumaProvManualOC(mes1_nombre), 2)
        endRow3 = EscribirTabla(wsReporte, filaInicioBloque, "G", "H", "REVISION (Prov.OC + Factura)", dicDatosPorMes(mes1_nombre), 3)
        endRow4 = EscribirTabla(wsReporte, filaInicioBloque, "J", "K", "OCs con 3 Tipologías", dicDatosPorMes(mes1_nombre), 4)
        endRow5 = EscribirTabla(wsReporte, filaInicioBloque, "M", "N", "OCs con SOLO Factura", dicDatosPorMes(mes1_nombre), 5)
        endRow6 = EscribirTabla(wsReporte, filaInicioBloque, "P", "Q", "OCs con SOLO Prov. OC", dicDatosPorMes(mes1_nombre), 6)
        endRow7 = EscribirTabla(wsReporte, filaInicioBloque, "S", "T", "RESUMEN POR USUARIO", dicUsuarios(mes1_nombre), 7) ' *** NUEVA TABLA ***
        filaMaxBloque = Application.WorksheetFunction.Max(endRow1, endRow2, endRow3, endRow4, endRow5, endRow6, endRow7)
        
        filaInicioBloque = filaMaxBloque + 4
        .Cells(filaInicioBloque - 1, 1).Value = "ANÁLISIS DE DETALLE - " & UCase(NombreMesCompleto(mes2_nombre))
        .Range("A" & filaInicioBloque - 1 & ":V" & filaInicioBloque - 1).Merge: .Range("A" & filaInicioBloque - 1).Font.Bold = True: .Range("A" & filaInicioBloque - 1).Interior.Color = RGB(255, 235, 156)
        
        endRow1 = EscribirTabla(wsReporte, filaInicioBloque, "A", "B", "Suma (PM Y Factura)", dicSumaProvFact(mes2_nombre), 1)
        endRow2 = EscribirTabla(wsReporte, filaInicioBloque, "D", "E", "Suma (PM Y Prov. OC)", dicSumaProvManualOC(mes2_nombre), 2)
        endRow3 = EscribirTabla(wsReporte, filaInicioBloque, "G", "H", "REVISION (Prov.OC + Factura)", dicDatosPorMes(mes2_nombre), 3)
        endRow4 = EscribirTabla(wsReporte, filaInicioBloque, "J", "K", "OCs con 3 Tipologías", dicDatosPorMes(mes2_nombre), 4)
        endRow5 = EscribirTabla(wsReporte, filaInicioBloque, "M", "N", "OCs con SOLO Factura", dicDatosPorMes(mes2_nombre), 5)
        endRow6 = EscribirTabla(wsReporte, filaInicioBloque, "P", "Q", "OCs con SOLO Prov. OC", dicDatosPorMes(mes2_nombre), 6)
        endRow7 = EscribirTabla(wsReporte, filaInicioBloque, "S", "T", "RESUMEN POR USUARIO", dicUsuarios(mes2_nombre), 7) ' *** NUEVA TABLA ***

        .Columns("A:D").AutoFit
        .Columns("C").ColumnWidth = 2.5: .Columns("F").ColumnWidth = 2.5: .Columns("I").ColumnWidth = 2.5
        .Columns("L").ColumnWidth = 2.5: .Columns("O").ColumnWidth = 2.5: .Columns("R").ColumnWidth = 2.5: .Columns("U").ColumnWidth = 2.5
        .Columns("A:B").AutoFit: .Columns("D:E").AutoFit: .Columns("G:H").AutoFit
        .Columns("J:K").AutoFit: .Columns("M:N").AutoFit: .Columns("P:Q").AutoFit: .Columns("S:T").AutoFit
    End With
    
    ' =====================================================================
    ' LIMPIEZA FINAL
    ' =====================================================================
    wsReporte.Activate: Application.ScreenUpdating = True
    Set dicSumaProvision = Nothing: Set dicSaldoFinal = Nothing: Set dicDatosPorMes = Nothing
    Set dicSumaProvFact = Nothing: Set dicSumaProvManualOC = Nothing: Set dicUsuarios = Nothing ' *** LIMPIEZA USUARIOS ***
    Set wsDatos = Nothing: Set wsReporte = Nothing
    MsgBox "Reporte Analítico Final generado exitosamente.", vbInformation, "Proceso Completado"
End Sub

' =========================================================================
' FUNCIÓN DE ESCRITURA GENÉRICA Y FUNCIONES DE AYUDA (MODIFICADA)
' =========================================================================

Private Function EscribirTabla(ByVal ws As Worksheet, ByVal startRow As Long, ByVal col1_char As String, ByVal col2_char As String, ByVal titulo As String, ByVal dicDatos As Object, ByVal logicType As Integer) As Long
    Dim fila As Long: fila = startRow
    With ws
        .Cells(fila, col1_char).Value = titulo
        With .Range(.Cells(fila, col1_char), .Cells(fila, col2_char)): .Merge: .Font.Bold = True: .Font.Size = 12: .HorizontalAlignment = xlCenter: End With
        fila = fila + 1
        
        Select Case logicType
            Case 1: .Cells(fila, col1_char).Value = "N° Orden de Compra": .Cells(fila, col2_char).Value = "Suma (PM + Factura)"
            Case 2: .Cells(fila, col1_char).Value = "N° Orden de Compra": .Cells(fila, col2_char).Value = "Suma (PM + Prov. OC)"
            Case 3: .Cells(fila, col1_char).Value = "N° Orden de Compra": .Cells(fila, col2_char).Value = "Suma (Prov.OC + Factura)"
            Case 4: .Cells(fila, col1_char).Value = "N° Orden de Compra": .Cells(fila, col2_char).Value = "Suma TOTAL de la OC"
            Case 5: .Cells(fila, col1_char).Value = "N° Orden de Compra": .Cells(fila, col2_char).Value = "Suma (SOLO Factura)"
            Case 6: .Cells(fila, col1_char).Value = "N° Orden de Compra": .Cells(fila, col2_char).Value = "Suma (SOLO Prov. OC)"
            Case 7: .Cells(fila, col1_char).Value = "USUARIO": .Cells(fila, col2_char).Value = "MONTO TOTAL" ' *** NUEVA LÓGICA ***
        End Select
        With .Range(.Cells(fila, col1_char), .Cells(fila, col2_char)): .Font.Bold = True: .Interior.Color = RGB(128, 128, 128): .Font.Color = vbWhite: End With
        fila = fila + 1
        
        Dim filaInicioDatos As Long: filaInicioDatos = fila
        Dim dataToSort() As Variant, itemsEscritos As Long: itemsEscritos = 0
        Dim claveOC As Variant, dicTipologiasOC As Object, cumpleCriterio As Boolean, montoTotal As Double
        
        If dicDatos.Count > 0 Then
            For Each claveOC In dicDatos.Keys
                cumpleCriterio = False: montoTotal = 0
                Select Case logicType
                    Case 1 'Suma (PM Y Factura)
                        Set dicTipologiasOC = dicDatos(claveOC)
                        If dicTipologiasOC.Exists("PROVISION MANUAL") And dicTipologiasOC.Exists("FACTURA") Then
                            cumpleCriterio = True: montoTotal = dicTipologiasOC("PROVISION MANUAL") + dicTipologiasOC("FACTURA")
                        End If
                    Case 2 'Suma (PM Y Prov. OC)
                        Set dicTipologiasOC = dicDatos(claveOC)
                        If dicTipologiasOC.Exists("PROVISION MANUAL") And dicTipologiasOC.Exists("PROVISION DE ORDEN DE COMPRA") Then
                            cumpleCriterio = True: montoTotal = dicTipologiasOC("PROVISION MANUAL") + dicTipologiasOC("PROVISION DE ORDEN DE COMPRA")
                        End If
                    Case 3 'REVISION (Prov.OC + Factura)
                        Set dicTipologiasOC = dicDatos(claveOC)(2)
                        If dicTipologiasOC.Count = 2 And dicTipologiasOC.Exists("PROVISION DE ORDEN DE COMPRA") And dicTipologiasOC.Exists("FACTURA") Then
                            cumpleCriterio = True: montoTotal = dicDatos(claveOC)(1)
                        End If
                    Case 4 'OCs con 3 Tipologías
                        Set dicTipologiasOC = dicDatos(claveOC)(2)
                        If dicTipologiasOC.Exists("PROVISION DE ORDEN DE COMPRA") And dicTipologiasOC.Exists("FACTURA") And dicTipologiasOC.Exists("PROVISION MANUAL") Then
                            cumpleCriterio = True: montoTotal = dicDatos(claveOC)(0)
                        End If
                    Case 5 'OCs con SOLO Factura
                        Set dicTipologiasOC = dicDatos(claveOC)(2)
                        If dicTipologiasOC.Count = 1 And dicTipologiasOC.Exists("FACTURA") Then
                            cumpleCriterio = True: montoTotal = dicDatos(claveOC)(0)
                        End If
                    Case 6 'OCs con SOLO Prov. OC
                        Set dicTipologiasOC = dicDatos(claveOC)(2)
                        If dicTipologiasOC.Count = 1 And dicTipologiasOC.Exists("PROVISION DE ORDEN DE COMPRA") Then
                            cumpleCriterio = True: montoTotal = dicDatos(claveOC)(0)
                        End If
                    Case 7 ' *** NUEVA LÓGICA PARA USUARIOS ***
                        cumpleCriterio = True
                        montoTotal = dicDatos(claveOC) ' El diccionario ya contiene la suma por usuario
                End Select
                If cumpleCriterio Then
                    ReDim Preserve dataToSort(1, itemsEscritos): dataToSort(0, itemsEscritos) = claveOC: dataToSort(1, itemsEscritos) = montoTotal: itemsEscritos = itemsEscritos + 1
                End If
            Next claveOC
        End If
        
        If itemsEscritos > 0 Then
            ' *** ORDENAR POR MONTO DESCENDENTE PARA LA TABLA DE USUARIOS ***
            If logicType = 7 Then
                Call SortUserArray(dataToSort)
            ElseIf logicType >= 3 Then
                Call SortCustomArray(dataToSort)
            End If
            
            Dim i As Long
            For i = 0 To UBound(dataToSort, 2)
                .Cells(fila + i, col1_char).Value = dataToSort(0, i)
                .Cells(fila + i, col2_char).Value = dataToSort(1, i)
            Next i
            fila = fila + itemsEscritos
            
            .Range(col2_char & filaInicioDatos & ":" & col2_char & fila).NumberFormat = "#,##0.00"
            .Cells(fila, col1_char).Value = "Total": .Cells(fila, col1_char).Font.Bold = True
            .Cells(fila, col2_char).Formula = "=SUM(" & col2_char & filaInicioDatos & ":" & col2_char & (fila - 1) & ")"
            .Cells(fila, col2_char).Font.Bold = True
            With .Range(.Cells(fila, col1_char), .Cells(fila, col2_char)).Borders(xlEdgeTop): .LineStyle = xlContinuous: .Weight = xlThin: End With
            fila = fila + 1
        Else
            .Cells(fila, col1_char).Value = "No se encontraron datos que cumplan el criterio.": .Range(.Cells(fila, col1_char), .Cells(fila, col2_char)).Merge: .Cells(fila, col1_char).Font.Italic = True
            fila = fila + 1
        End If
    End With
    EscribirTabla = fila
End Function

' *** NUEVA FUNCIÓN DE ORDENAMIENTO PARA USUARIOS ***
Private Sub SortUserArray(ByRef arr As Variant)
    Dim i As Long, j As Long, tempUser As Variant, tempAmount As Double
    If Not IsArray(arr) Then Exit Sub
    If UBound(arr, 2) < 1 Then Exit Sub
    
    ' Ordenamiento burbuja por monto descendente
    For i = 0 To UBound(arr, 2) - 1
        For j = i + 1 To UBound(arr, 2)
            If arr(1, i) < arr(1, j) Then ' Ordenar de mayor a menor
                ' Intercambiar valores
                tempUser = arr(0, i): arr(0, i) = arr(0, j): arr(0, j) = tempUser
                tempAmount = arr(1, i): arr(1, i) = arr(1, j): arr(1, j) = tempAmount
            End If
        Next j
    Next i
End Sub

Private Sub SortCustomArray(ByRef arr As Variant)
    Dim i As Long, j As Long, tempOC As Variant, tempAmount As Double, val1 As Double, val2 As Double, shouldSwap As Boolean
    If Not IsArray(arr) Then Exit Sub
    If UBound(arr, 2) < 1 Then Exit Sub
    For i = 0 To UBound(arr, 2) - 1
        For j = i + 1 To UBound(arr, 2)
            val1 = arr(1, i): val2 = arr(1, j): shouldSwap = False
            If val1 <> 0 And val2 = 0 Then shouldSwap = True
            If val1 > 0 And val2 < 0 Then shouldSwap = True
            If val1 < 0 And val2 < 0 And val1 > val2 Then shouldSwap = True
            If val1 > 0 And val2 > 0 And val1 > val2 Then shouldSwap = True
            If shouldSwap Then
                tempOC = arr(0, i): arr(0, i) = arr(0, j): arr(0, j) = tempOC
                tempAmount = arr(1, i): arr(1, i) = arr(1, j): arr(1, j) = tempAmount
            End If
        Next j
    Next i
End Sub

Private Function MesANumero(ByVal mesAbbr As String) As Integer
    Select Case LCase(mesAbbr): Case "ene": MesANumero = 1: Case "feb": MesANumero = 2: Case "mar": MesANumero = 3: Case "abr": MesANumero = 4: Case "may": MesANumero = 5: Case "jun": MesANumero = 6: Case "jul": MesANumero = 7: Case "ago": MesANumero = 8: Case "sep": MesANumero = 9: Case "oct": MesANumero = 10: Case "nov": MesANumero = 11: Case "dic": MesANumero = 12: Case Else: MesANumero = 0: End Select
End Function

Private Function NombreMesCompleto(ByVal mesAbbr As String) As String
    Select Case LCase(mesAbbr): Case "ene": NombreMesCompleto = "Enero": Case "feb": NombreMesCompleto = "Febrero": Case "mar": NombreMesCompleto = "Marzo": Case "abr": NombreMesCompleto = "Abril": Case "may": NombreMesCompleto = "Mayo": Case "jun": NombreMesCompleto = "Junio": Case "jul": NombreMesCompleto = "Julio": Case "ago": NombreMesCompleto = "Agosto": Case "sep": NombreMesCompleto = "Septiembre": Case "oct": NombreMesCompleto = "Octubre": Case "nov": NombreMesCompleto = "Noviembre": Case "dic": NombreMesCompleto = "Diciembre": Case Else: NombreMesCompleto = UCase(mesAbbr): End Select
End Function

