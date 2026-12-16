Attribute VB_Name = "Módulo1"
Sub ActualizarReporte()
' Actualiza los datos de Power Query, modelo y tablas dinámicas
    ThisWorkbook.RefreshAll
    
' Guarda la fecha y hora de esta actualización
    ThisWorkbook.Names("UltimaActualizacion").RefersToRange.Value = Now

' Lee el ratio de mora y la meta
    Dim ratio As Double
    Dim meta As Double
    ratio = ThisWorkbook.Names("RatioActual").RefersToRange.Value
    meta = ThisWorkbook.Names("MetaMora").RefersToRange.Value

' Compara y avisa
    If ratio > meta Then
        MsgBox "ALERTA: la mora es " & Format(ratio, "0.00%") & _
               " y supera la meta de " & Format(meta, "0.00%") & ".", vbExclamation, "Reporte de mora"
    Else
        MsgBox "Reporte actualizado. La mora es " & Format(ratio, "0.00%") & _
        ", dentro de la meta de " & Format(meta, "0.00%") & ".", vbInformation, "Reporte de mora"
    End If
    
End Sub

Sub ExportarPDF()
    Dim archivo As String
    archivo = ThisWorkbook.Path & "\reportes\Reporte_Mora_" & Format(Date, "yyyy-mm-dd") & ".pdf"
    ThisWorkbook.Worksheets("Dashboard").ExportAsFixedFormat Type:=xlTypePDF, Filename:=archivo, OpenAfterPublish:=True

End Sub
