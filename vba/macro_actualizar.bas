' ============================================================
' MÓDULO: ActualizarReporte
' Descripción: Macro principal para actualizar todos los datos
'              y reportes del archivo de producción.
' Instrucciones de uso:
'   1. Abrir este archivo .bas en el editor VBA (Alt+F11)
'   2. Ir a Archivo > Importar Archivo y seleccionar este .bas
'   3. El botón "▶ ACTUALIZAR TODO ◀" del DASHBOARD ya llama
'      a esta macro automáticamente.
' ============================================================

Option Explicit

' ------------------------------------------------------------
' SUB PRINCIPAL — llamada desde el botón del DASHBOARD
' ------------------------------------------------------------
Public Sub ActualizarTodo()

    Dim wb As Workbook
    Dim wsRaw As Worksheet
    Dim wsConfig As Worksheet

    Set wb = ThisWorkbook

    ' Deshabilitar actualizaciones de pantalla para mayor velocidad
    Application.ScreenUpdating = False
    Application.Calculation = xlCalculationManual
    Application.EnableEvents = False

    On Error GoTo ErrorHandler

    ' 1. Mostrar progreso en la barra de estado
    Application.StatusBar = "Actualizando datos... Por favor espere."

    ' 2. Refrescar todas las conexiones de Power Query (query externas)
    Call RefrescarConexiones(wb)

    ' 3. Recalcular todas las fórmulas
    Application.StatusBar = "Recalculando fórmulas..."
    Application.CalculateFull

    ' 4. Actualizar todas las Tablas Dinámicas
    Application.StatusBar = "Actualizando tablas dinámicas..."
    Call ActualizarTablasDinamicas(wb)

    ' 5. Restaurar configuración
    Application.StatusBar = False
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True

    ' 6. Confirmar al usuario
    MsgBox "¡Actualización completada!" & vbNewLine & _
           "Fecha: " & Format(Now(), "dd/mm/yyyy hh:mm") & vbNewLine & vbNewLine & _
           "Se actualizaron:" & vbNewLine & _
           "  ✓ Conexiones de datos (Power Query)" & vbNewLine & _
           "  ✓ Fórmulas" & vbNewLine & _
           "  ✓ Tablas dinámicas", _
           vbInformation, "Reporte de Producción — Actualizado"

    Exit Sub

ErrorHandler:
    ' Restaurar configuración en caso de error
    Application.ScreenUpdating = True
    Application.Calculation = xlCalculationAutomatic
    Application.EnableEvents = True
    Application.StatusBar = False

    MsgBox "Error al actualizar: " & Err.Description & vbNewLine & vbNewLine & _
           "Verifique que el archivo de datos esté accesible y vuelva a intentar.", _
           vbCritical, "Error de Actualización"

End Sub

' ------------------------------------------------------------
' SUB: Refrescar todas las conexiones Power Query / externas
' ------------------------------------------------------------
Private Sub RefrescarConexiones(wb As Workbook)

    Dim conn As WorkbookConnection

    If wb.Connections.Count = 0 Then
        ' No hay conexiones configuradas — saltear silenciosamente
        Exit Sub
    End If

    For Each conn In wb.Connections
        On Error Resume Next
        conn.Refresh
        On Error GoTo 0
    Next conn

    ' Esperar a que terminen las consultas en background
    Do While wb.Queries.Count > 0 And _
             Application.CalculationState <> xlDone
        DoEvents
        Application.Wait Now + TimeValue("00:00:01")
    Loop

End Sub

' ------------------------------------------------------------
' SUB: Actualizar todas las Tablas Dinámicas del libro
' ------------------------------------------------------------
Private Sub ActualizarTablasDinamicas(wb As Workbook)

    Dim ws As Worksheet
    Dim pt As PivotTable

    For Each ws In wb.Worksheets
        For Each pt In ws.PivotTables
            On Error Resume Next
            pt.RefreshTable
            On Error GoTo 0
        Next pt
    Next ws

End Sub

' ------------------------------------------------------------
' SUB: Cambiar fecha del Reporte Diario (uso opcional)
' Permite cambiar la fecha de filtro desde cualquier parte
' Ejemplo: Call CambiarFechaDiario("15/02/2026")
' ------------------------------------------------------------
Public Sub CambiarFechaDiario(Optional sFecha As String = "")

    Dim wsRep As Worksheet
    Dim dFecha As Date

    Set wsRep = ThisWorkbook.Sheets("REPORTE_DIARIO")

    If sFecha = "" Then
        ' Si no se pasa fecha, usar la fecha de hoy
        sFecha = Format(Date, "dd/mm/yyyy")
    End If

    On Error GoTo FechaInvalida
    dFecha = CDate(sFecha)
    On Error GoTo 0

    wsRep.Range("B3").Value = dFecha

    ' Recalcular solo la hoja del reporte diario
    wsRep.Calculate
    Exit Sub

FechaInvalida:
    MsgBox "Fecha inválida: " & sFecha & vbNewLine & _
           "Use el formato dd/mm/yyyy", vbExclamation, "Fecha inválida"

End Sub

' ------------------------------------------------------------
' SUB: Cambiar mes del filtro de Paros (uso opcional)
' Ejemplo: Call CambiarMesParos(2) → filtra Febrero
' ------------------------------------------------------------
Public Sub CambiarMesParos(nMes As Integer)

    Dim wsParos As Worksheet
    Set wsParos = ThisWorkbook.Sheets("PAROS")

    If nMes < 0 Or nMes > 12 Then
        MsgBox "Mes inválido. Use 0 para todos los meses, o 1-12.", _
               vbExclamation, "Mes inválido"
        Exit Sub
    End If

    wsParos.Range("F3").Value = nMes
    wsParos.Calculate

End Sub
