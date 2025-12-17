Attribute VB_Name = "Impresion"
Option Explicit

Dim mi_conexion   As ADODB.Connection

Dim mi_recordset  As ADODB.Recordset

Dim mi_conexion1  As ADODB.Connection

Dim mi_recordset1 As ADODB.Recordset

Dim Query         As String

Dim Error         As Boolean

Dim Archivo       As String

Public Sub ImprimirDocumento(ByRef xformulario As Form, _
                             ByVal NumReporte As Integer, _
                             Optional ByVal Parametros As Variant = "", _
                             Optional ByVal pExportarPDF As Boolean = False, _
                             Optional ByVal pRutaPDF As String = "", _
                             Optional pVerPDF As Boolean = False, _
                             Optional pVentanaVista As Boolean = True)
  
    '************************************************************************************
    'Obtiene los parametros de conexion para el reporte
  
    Set mi_conexion = New ADODB.Connection
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
  
    If Error Then
        MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", Box_Error, "Uniformes Altima"
        CierraConexiones

        Exit Sub

    End If
  
    Set mi_recordset = New ADODB.Recordset
    Error = False
    Call usersesion.Consulta("Execute BuscaReporte " & NumReporte, mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then
        '************************************************************************************
        'Establece el recordset que se utilizara en el reporte
  
        Cad_Conexion_DB_Rpt = "Provider=SQLOLEDB.1;Data Source=" & mi_recordset.Fields("Servidor") & ";Network Library=DBMSSOCN;Initial Catalog=" & mi_recordset.Fields("Base") & ";User ID=" & mi_recordset.Fields("Usuario") & ";Password=" & mi_recordset.Fields("Clave") & ";"
    
        '************************************************************************************
        'Verifica la existencia del reporte
  
        Archivo = mi_recordset.Fields("Ruta") & mi_recordset.Fields("Archivo")
  
        If Not buscar_archivo(Archivo) Then
            MsgBox "No se encuentra el archivo en la siguiente ubicación: " & vbCrLf & vbCrLf & Archivo, Box_Exclamacion, "Uniformes Altima"
            CierraConexiones

            Exit Sub

        End If
  
        '************************************************************************************
  
        Set mi_conexion1 = New ADODB.Connection
        Error = False
        Call usersesion.conecta(mi_conexion1, Error, Cad_Conexion_DB_Rpt)
  
        If Error Then
            MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", Box_Error, "Uniformes Altima"
            Cad_Conexion_DB_Rpt = ""
            CierraConexiones

            Exit Sub

        End If
      
        Set mi_recordset1 = New ADODB.Recordset
        Error = False
        Call usersesion.Consulta(mi_recordset.Fields("Query") & " " & Parametros, mi_conexion1, mi_recordset1, Error, False)
    
        If Not mi_recordset1.EOF Then
            'Genera el reporte y lo muestra en pantalla
      
            GenerarDocumento xformulario, Archivo, mi_recordset1, mi_recordset.Fields("Titulo") & " / " & Replace(UCase(mi_recordset.Fields("Archivo")), ".RPT", "") & " - Ver. " & mi_recordset.Fields("Version"), pExportarPDF, pRutaPDF, pVerPDF, pVentanaVista
        Else
            MsgBox "No hay información para generar el reporte solicitado", Box_Exclamacion, "Uniformes Altima"
        End If

    Else
        MsgBox "No Hay parametros para el reporte solicitado", Box_Error, "Uniformes Altima"
    End If
  
    CierraConexiones
End Sub

Private Sub GenerarDocumento(ByRef xformulario As Form, _
                             ByVal Reporte As String, _
                             ByRef RecordSetReporte As ADODB.Recordset, _
                             Optional TituloReporte As String = "", _
                             Optional pExportarPDF As Boolean = False, _
                             Optional pRutaPDF As String = "", _
                             Optional pVerPDF As Boolean = False, _
                             Optional pVentanaVista As Boolean = True)
    On Local Error Resume Next
  
    Dim crxApplication   As craxdrt.Application

    Dim crxReport        As craxdrt.Report

    Dim crxSections      As craxdrt.Sections

    Dim crxSection       As craxdrt.Section

    Dim ReportObject     As Object

    Dim crxReportObjects As craxdrt.ReportObjects

    Dim crxSubObj        As craxdrt.SubreportObject

    Dim crxSubreport     As craxdrt.Report

    Dim exprtArch        As craxdrt.ExportOptions
  
    VistaPreviaCargando.CargarFormulario xformulario
    VistaPreviaCargando.Show

    'Establece la conexion de los recordset con el reportes y sus subreportes en caso de tenerlos
  
    Set crxApplication = New craxdrt.Application

    On Error GoTo DestruyeObjetos
  
    Set crxReport = crxApplication.OpenReport(Reporte)

    Dim iCount As Integer

    iCount = 0

    While Not RecordSetReporte Is Nothing

        iCount = iCount + 1

        If iCount <= crxReport.Database.Tables.count Then
            'Conecta el recordset con el Reporte Principal
      
            crxReport.Database.SetDataSource RecordSetReporte, 3, iCount
        Else
            Set crxSections = crxReport.Sections

            For Each crxSection In crxSections

                Set crxReportObjects = crxSection.ReportObjects

                For Each ReportObject In crxReportObjects

                    If ReportObject.Kind = crSubreportObject Then
                        Set crxSubObj = ReportObject
                        Set crxSubreport = crxSubObj.OpenSubreport
            
                        'Conecta el recordset con el SubReporte
            
                        crxSubreport.Database.SetDataSource RecordSetReporte, 3, 1
                    End If

                Next ReportObject
            Next crxSection

        End If

        Set RecordSetReporte = RecordSetReporte.NextRecordset

    Wend
  
    If pExportarPDF Then
        Set exprtArch = crxReport.ExportOptions
        exprtArch.DestinationType = crEDTDiskFile
        exprtArch.DiskFileName = pRutaPDF
        exprtArch.FormatType = crEFTPortableDocFormat
        exprtArch.PDFExportAllPages = True
      
        If Len(Trim(pRutaPDF)) <= 0 Then
            crxReport.Export (True)
        Else
            crxReport.Export (False)
        End If
      
        If Len(Trim(pRutaPDF)) > 0 And pVerPDF Then
            Shell ("rundll32.exe url.dll,FileProtocolHandler " & pRutaPDF), vbMaximizedFocus
        End If
    End If
  
    'Carga el formulario de la vista previa del documento y lo muestra en pantalla
  
    If pVentanaVista Then
        Load VistaPrevia
        VistaPrevia.CargarReporte crxReport, TituloReporte
        Unload VistaPreviaCargando
        VistaPrevia.Show vbModal, xformulario
        xformulario.ZOrder 0
    End If

DestruyeObjetos:
    Unload VistaPreviaCargando
    
    Set crxReport = Nothing
    Set crxApplication = Nothing
End Sub

Private Sub CierraConexiones()

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If

    If mi_conexion1.State = 1 Then
        mi_conexion1.Close
        Set mi_conexion1 = Nothing
    End If

End Sub
