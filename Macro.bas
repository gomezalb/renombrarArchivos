Attribute VB_Name = "Macro"
Option Explicit

Sub CambiarNombresArchivos()
    Dim ws As Worksheet
    Dim tbl As ListObject
    Dim fila As ListRow
    Dim rutaCarpeta As String
    Dim nombreActual As String
    Dim nombreNuevo As String
    
    ' Establece la hoja activa y la tabla
    Set ws = ThisWorkbook.Sheets("facturas_ficticias") ' Cambia "NombreDeTuHoja" por el nombre real de tu hoja
    Set tbl = ws.ListObjects("facturas_ficticias") ' Nombre de la tabla en Excel
   

    ' Recorre las filas de la tabla
    For Each fila In tbl.ListRows
        ' Obten los valores de "Nombre Actual" y "Nombre Nuevo"
        nombreActual = fila.Range(1, 1).Value ' Columna "Nombre Actual"
        nombreNuevo = fila.Range(1, 2).Value ' Columna "Nombre Nuevo"
        
        ' Cambia el nombre del archivo
        On Error Resume Next
        If Dir(nombreActual) <> "" Then
            Name nombreActual As nombreNuevo
        Else
            MsgBox "El archivo " & nombreActual & " no existe.", vbExclamation, "Error"
        End If
        On Error GoTo 0
    Next fila
    
    MsgBox "Renombrado de archivos completado.", vbInformation, "Proceso finalizado"
End Sub
