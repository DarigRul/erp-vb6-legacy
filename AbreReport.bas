Attribute VB_Name = "AbreInforme"
Option Explicit

Dim objAccess As Access.Application

Dim Error As Boolean

Dim blRet As Boolean

Dim sPDF  As String

Dim sName As String

Public Function MyReport(Optional NameR As String = "", _
                         Optional CondR As String = "") As Boolean
    'list10909 Set objAccess = GetObject("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb")
    Set objAccess = GetObject(Path_BD_Reportes)

    On Error Resume Next
        
    With objAccess
        
        If CondR = "" Then
            .DoCmd.OpenReport NameR, acViewPreview
                
        Else
            .DoCmd.OpenReport NameR, acViewPreview, , CondR
                
        End If
            
        'Genera el reporte en formato snapshot
        .DoCmd.OutputTo acOutputReport, NameR, "Snapshot Format (*.snp)", "C:\ReportesAltima\" & NameR & ".snp", True
             
        'cierra la aplicacion
        .Application.CloseCurrentDatabase
        
    End With

    'Liberamos la referencia
    Set objAccess = Nothing
    
    '    sName = "C:\" & NameR & ".snp"
    '
    '    If Len(sName & vbNullString) = 0 Then Exit Function
    '    ' let's use the name of the selected Snapshot file
    '    ' to name our converted PDF document.
    '    sPDF = Mid(sName, 1, Len(sName) - 3)
    '
    '    blRet = ConvertReportToPDF(vbNullString, sName, sPDF & "PDF", False, True, 0, "", "", 0, 1)
    '
    '    Kill "C:\" & NameR & ".snp"
End Function

Public Function MyReport2(Optional NameR As String = "", _
                          Optional CondR As String = "") As Boolean
    'ist10909 Set objAccess = GetObject("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb")
    Set objAccess = GetObject(Path_BD_Reportes)

    On Error Resume Next
        
    With objAccess
        
        If CondR = "" Then
            .DoCmd.OpenReport NameR, acViewPreview
                
        Else
            .DoCmd.OpenReport NameR, acViewPreview, , CondR
                
        End If
            
        'Genera el reporte en formato snapshot
        .DoCmd.OutputTo acOutputReport, NameR, "Snapshot Format (*.snp)", "C:\" & NameR & ".snp", False
             
        'cierra la aplicacion
        .Application.CloseCurrentDatabase
        
    End With

    'Liberamos la referencia
    Set objAccess = Nothing
    
    '    sName = "C:\" & NameR & ".snp"
    '
    '    If Len(sName & vbNullString) = 0 Then Exit Function
    '    ' let's use the name of the selected Snapshot file
    '    ' to name our converted PDF document.
    '    sPDF = Mid(sName, 1, Len(sName) - 3)
    '
    '    blRet = ConvertReportToPDF(vbNullString, sName, sPDF & "PDF", False, True, 0, "", "", 0, 1)
    '
    '    Kill "C:\" & NameR & ".snp"
End Function

Public Function MyReportArgs(Optional NameR As String = "", _
                             Optional CondR As String = "") As Boolean
    'ist10909 Set objAccess = GetObject("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb")
    Set objAccess = GetObject(Path_BD_Reportes)

    On Error Resume Next
        
    With objAccess
        
        If CondR = "" Then
            .DoCmd.OpenReport NameR, acViewPreview
                
        Else
            .DoCmd.OpenReport NameR, acViewPreview, , , , CondR
                
        End If
            
        'Genera el reporte en formato snapshot
        .DoCmd.OutputTo acOutputReport, NameR, "Snapshot Format (*.snp)", "C:\" & NameR & ".snp", True
             
        'cierra la aplicacion
        .Application.CloseCurrentDatabase
        
    End With

    'Liberamos la referencia
    Set objAccess = Nothing
    
    '    sName = "C:\" & NameR & ".snp"
    '
    '    If Len(sName & vbNullString) = 0 Then Exit Function
    '    ' let's use the name of the selected Snapshot file
    '    ' to name our converted PDF document.
    '    sPDF = Mid(sName, 1, Len(sName) - 3)
    '
    '    blRet = ConvertReportToPDF(vbNullString, sName, sPDF & "PDF", False, True, 0, "", "", 0, 1)
    '
    '    Kill "C:\" & NameR & ".snp"
End Function

Public Function MyReportRecepcion(Optional NameR As String = "", _
                                  Optional CondR As String = "") As Boolean
    'ist10909 Set objAccess = GetObject("C:\Archivos de programa\Uniformes Altima\REPORTES.mdb")
    Set objAccess = GetObject(Path_BD_Reportes)

    On Error Resume Next
        
    With objAccess
        
        If CondR = "" Then
            .DoCmd.OpenReport NameR, acViewPreview
                
        Else
            .DoCmd.OpenReport NameR, acViewPreview, , CondR
                
        End If
            
        'Genera el reporte en formato snapshot
        .DoCmd.OutputTo acOutputReport, NameR, "Snapshot Format (*.snp)", "C:\" & NameR & ".snp", False
             
        'cierra la aplicacion
        .Application.CloseCurrentDatabase
        
    End With

    'Liberamos la referencia
    Set objAccess = Nothing
    
    sName = "C:\" & NameR & ".snp"

    If Len(sName & vbNullString) = 0 Then Exit Function
    ' let's use the name of the selected Snapshot file
    ' to name our converted PDF document.
    sPDF = Mid(sName, 1, Len(sName) - 3)

    blRet = ConvertReportToPDF(vbNullString, sName, sPDF & "PDF", False, True, 0, "", "", 0, 1)

    Kill "C:\" & NameR & ".snp"
End Function
