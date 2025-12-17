Attribute VB_Name = "CFD"
Option Explicit

Dim mi_comando      As Command

Dim mi_ConexionCFD  As ADODB.Connection

Dim mi_recordsetCFD As ADODB.Recordset

Dim rst             As ADODB.Recordset

Dim Query           As String

Dim registro        As Integer

Dim Error           As Boolean

Public Const CK_KEY = "gqlfosRSA_FNHPLEg0LRn9 "

'Private Const TipoHash = "md5"
Private Const TipoHash = "sha-1"

'Const URI_SAT = "http://www.sat.gob.mx/cfd/2"
Private Const vValidacionSAT1 = "http://www.sat.gob.mx/cfd/2"

Private Const vValidacionSAT2 = "http://www.w3.org/2001/XMLSchema-instance"

Private Const vValidacionSAT3 = "http://www.sat.gob.mx/cfd/2 http://www.sat.gob.mx/sitio_internet/cfd/2/cfdv22.xsd"

'Public Const NOMBRE_XSLT = "cadenaoriginal_2_2.xslt"
Private m_xmlDOM       As MSXML2.DOMDocument60

Private m_xmlDOMPoliza As MSXML2.DOMDocument60

Public Const DIR_PKI = "\PKI\"

Public Const DIR_SAT = "\SAT\"

Public Function ObtenerInfoCertificado(pRutaCertificado As String, _
                                       pNombreCertificado As String, _
                                       pExtraerTipoInformacion As TipoInformacion) As String

    On Error GoTo EtiquetaError

    Dim vValorRet    As String

    Dim vCertificado As String

    Dim oCertificado As New ChilkatCert  'Objeto que se vinculará con el archivo .CER

    'Arma la ruta y el nombre del certificado
    
    vCertificado = SintaxisRuta(pRutaCertificado) & pNombreCertificado
    
    'Extrae la información del archivo .CER
    
    With oCertificado
        .LoadFromFile vCertificado
    
        Select Case pExtraerTipoInformacion

            Case 1 'VigenciaDesde
                vValorRet = .ValidFrom

            Case 2 'VigenciaHasta
                vValorRet = .ValidTo

            Case 3 'NumeroCertificado
                vValorRet = ExtraerNumCertificado(.SerialNumber)

            Case 4 'SerieCertificado
                vValorRet = .SerialNumber

            Case Else
                vValorRet = ""
        End Select

    End With

    Set oCertificado = Nothing
    ObtenerInfoCertificado = vValorRet
    
    Exit Function

EtiquetaError:
    Err.Clear
    Set oCertificado = Nothing
    ObtenerInfoCertificado = ""
End Function

Public Function ExpiraCertificado(pRutaCertificado As String, _
                                  pNombreCertificado As String) As Boolean

    On Error GoTo EtiquetaError

    Dim vValorRet    As String

    Dim vCertificado As String

    Dim oCertificado As New ChilkatCert  'Objeto que se vinculará con el archivo .CER

    'Arma la ruta y el nombre del certificado
    
    vCertificado = SintaxisRuta(pRutaCertificado) & pNombreCertificado
    
    'Verifica si el archivo .CER ha expirado.
    
    With oCertificado
        .LoadFromFile vCertificado
        vValorRet = IIf(.Expired = 1, True, False)
    End With

    Set oCertificado = Nothing
    ExpiraCertificado = vValorRet
    
    Exit Function

EtiquetaError:
    Err.Clear
    Set oCertificado = Nothing
    ExpiraCertificado = False
End Function

Public Function ExtraerNumCertificado(ByVal pSerie As String) As String

    On Error GoTo EtiquetaError

    Dim vPosicion As Integer
    
    For vPosicion = 1 To Len(Trim$(pSerie))

        'Divide el número de posicion en la cadena entre 2 y devuelve el residuo
        
        If (vPosicion Mod 2) = 0 Then 'Extrae del Número de serie los caracteres que tengan posicion par
            ExtraerNumCertificado = ExtraerNumCertificado & Mid(pSerie, vPosicion, 1)
        End If

    Next
    
    Exit Function

EtiquetaError:
    Err.Clear
    ExtraerNumCertificado = ""
End Function

Public Function ConcatenarDomicilioCFD(aDomicilio() As String) As String

    Dim vCadena As String

    vCadena = ""

    'calle
    If aDomicilio(0) = "." Or Len(aDomicilio(0)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & aDomicilio(0)
    End If
    
    'noExterior
    If aDomicilio(1) = "." Or Len(aDomicilio(1)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & " " & aDomicilio(1)
    End If
    
    'noInterior
    If aDomicilio(2) = "." Or Len(aDomicilio(2)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & " Int. " & aDomicilio(2)
    End If
    
    'colonia
    If aDomicilio(3) = "." Or Len(aDomicilio(3)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & ", Col. " & aDomicilio(3)
    End If
    
    'municipio
    If aDomicilio(6) = "." Or Len(aDomicilio(6)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & ", " & aDomicilio(6)
    End If
    
    'localidad
    If aDomicilio(4) = "." Or Len(aDomicilio(4)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & ", " & aDomicilio(4)
    End If
    
    'estado
    If aDomicilio(7) = "." Or Len(aDomicilio(7)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & ", " & aDomicilio(7)
    End If
    
    'codigoPostal
    If aDomicilio(9) = "." Or Len(aDomicilio(9)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & " C.P. " & aDomicilio(9)
    End If
    
    'pais
    If aDomicilio(8) = "." Or Len(aDomicilio(8)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & " " & aDomicilio(8)
    End If

    'referencia
    If aDomicilio(5) = "." Or Len(aDomicilio(5)) <= 0 Then
        vCadena = vCadena & ""
    Else
        vCadena = vCadena & " " & aDomicilio(5)
    End If

    ConcatenarDomicilioCFD = vCadena
End Function

'********************************************************************************************************************
'********************************************************************************************************************
'********************************************************************************************************************

Public Sub EmitirDocto(pFormulario As Form, _
                       pIdReporteFormato As Integer, _
                       Optional pIdReporteFormatoSinFormato As Integer = 0, _
                       Optional pExportarPDF As Boolean = False, _
                       Optional pVerPDF As Boolean = False, _
                       Optional pVentanaVistaPDF As Boolean = False, _
                       Optional pVentanaVista As Boolean = True)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim mi_ConexionEmision  As ADODB.Connection

    Dim mi_recordsetEmision As ADODB.Recordset
    
    Dim vCertificado        As String

    Dim vLlave              As String

    Dim vClave              As String

    Dim vRutaDestXML        As String

    Dim vRutaDestPDF        As String

    Dim vBackupRutaDestXML  As String

    Dim vBackupRutaDestPDF  As String

    Dim vArchivoXSLT        As String

    Dim vArchivoDest        As String

    Dim vArchivoDestXML     As String

    Dim vArchivoDestPDF     As String
    
    Dim vPrefijo            As String

    Dim vSerie              As String

    Dim vFolio              As String

    Dim vFecha              As String

    Dim vNoAprobacion       As Double

    Dim vAnoAprobacion      As Integer

    Dim vCantidadLetra      As String

    Dim vSubTotal

    Dim vDescuento

    Dim vIva

    Dim vTotal

    Dim vFolioCfdId           As Integer

    Dim vFolioDesde           As String

    Dim vFolioHasta           As String

    Dim vUltimoFolioUtilizado As String

    Dim vRFCCliente           As String

    Dim vCertificadoId        As Integer

    Dim vMetodosDePago        As String

    Dim vNoCuentasBancarias   As String
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_ConexionEmision, Error)

    'Valida que el emisor si tenga declarado su correspondiente régimen fiscal
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificarRegimenFiscal " & oFactura.Empresa, mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    With mi_recordsetEmision

        If Not .EOF Then
            If .Fields("TieneRegimen") = "N" Then
                MsgBox "No se posible emitir el comprobante fiscal digital debido a que el régimen fiscal del emisor no esta capturado", Box_Error, "Verificando régimen fiscal del emisor"

                Exit Sub

            End If

        Else
            MsgBox "No se posible emitir el comprobante fiscal digital debido a que NO existen el registro del régimen fiscal", Box_Error, "Verificando régimen fiscal del emisor"

            Exit Sub

        End If

    End With
    
    'Valida que el documento tenga definido el método de pago
    
    '    Set mi_recordsetEmision = New ADODB.Recordset
    '    Call usersesion.Consulta("Execute VerificarCapturaMetodoPago " & oFactura.IdNoDocumento, mi_ConexionEmision, mi_recordsetEmision, False, False)
    '
    '    With mi_recordsetEmision
    '        If Not .EOF Then
    '            If .Fields("TieneMetodoPago") = "N" Then
    '                MsgBox "No se posible emitir el comprobante fiscal digital debido a que NO tiene definido un método de pago", _
    '                       Box_Error, "Verificando método de pago"
    '                Exit Sub
    '            End If
    '        Else
    '            MsgBox "No se posible emitir el comprobante fiscal digital debido a que NO existe el registro para el método de pago", _
    '                   Box_Error, "Verificando método de pago"
    '            Exit Sub
    '        End If
    '    End With
    
    'Valida que las partidas de la factura tengan unidad de medida siempre y tenga registros con prendas
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificarCapturaUnidaMedida " & oFactura.IdNoDocumento, mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    With mi_recordsetEmision

        If Not .EOF Then
            If .Fields("TieneUnidadDeMedida") = "N" Then
                MsgBox "No se posible emitir el comprobante fiscal digital debido a que alguna partida NO tiene definida la unidad de medida", Box_Error, "Verificando partidas del comprobante"

                Exit Sub

            End If

        Else
            MsgBox "No se posible emitir el comprobante fiscal digital debido a que el documento NO tiene partidas", Box_Error, "Verificando partidas del comprobante"

            Exit Sub

        End If

    End With
    
    'Valida que la dirección del cliente este capturada para poder emitir el CFD
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute ObtenerDatosClienteCfd " & oFactura.IdNoDocumento, mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
    
        With mi_recordsetEmision

            If Trim(.Fields("RazonSocial")) = "." Or Len(Trim(.Fields("RazonSocial"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta el nombre/razón social del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("RFC")) = "." Or Len(Trim(.Fields("RFC"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta el RFC del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Len(Trim(.Fields("RFC"))) <= 11 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que el RFC del cliente es menor a 12 caracteres," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("CuentaContable")) = "." Or Len(Trim(.Fields("CuentaContable"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta la cuenta contable del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("Calle")) = "." Or Len(Trim(.Fields("Calle"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta la Calle en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("Exterior")) = "." Or Len(Trim(.Fields("Exterior"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta el número exterior en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("Colonia")) = "." Or Len(Trim(.Fields("Colonia"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta la Colonia en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            '            If Trim(.Fields("Localidad")) = "." Or Len(Trim(.Fields("Localidad"))) <= 0 Then
            '                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & _
            '                       "debido a que falta la Localidad en la dirección del cliente," & _
            '                       Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"
            '                Exit Sub
            '            End If
           
            If Trim(.Fields("CodigoPostal")) = "." Or Len(Trim(.Fields("CodigoPostal"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta el codigo postal en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
           
            If Trim(.Fields("DelMpio")) = "." Or Len(Trim(.Fields("DelMpio"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta la delegación/municipio en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("Estado")) = "." Or Len(Trim(.Fields("Estado"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta el estado en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            If Trim(.Fields("Pais")) = "." Or Len(Trim(.Fields("Pais"))) <= 0 Then
                MsgBox "No se posible emitir el comprobante fiscal digital" & Chr(10) & "debido a que falta el Pais en la dirección del cliente," & Chr(10) & Chr(10) & "Tiene que capturar la información faltante en el cátalogo de clientes", Box_Error, "Verificando datos del cliente"

                Exit Sub

            End If
            
            vRFCCliente = .Fields("RFC")
        End With

    Else
        MsgBox "No se posible emitir el comprobante fiscal digital debido a esta incompleta la dirección del cliente", Box_Error, "Verificando dirección del cliente"

        Exit Sub

    End If
                        
    mi_recordsetEmision.Close
    Set mi_recordsetEmision = Nothing
    
    'Obtiene la fecha y hora del servidor, ES IMPORTANTE QUE ESTA FECHA SEA UTILIZADA EN TODOS LOS PROCESOS QUE CONCIERNEN A LA CFD
               
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
        vFecha = mi_recordsetEmision.Fields("FechaHora")
    Else
        vFecha = Now()
    End If
                        
    mi_recordsetEmision.Close
    Set mi_recordsetEmision = Nothing
    
    'Obtiene la ruta en donde se encuentra el archivo XSLT
               
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 2", mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
        vArchivoXSLT = mi_recordsetEmision.Fields("Valor")
    Else
        vArchivoXSLT = ExtraerDelPath(App.path, Ruta) & "cadenaoriginal_2_2.xslt"
    End If
                        
    mi_recordsetEmision.Close
    Set mi_recordsetEmision = Nothing
    
    'Obtiene las rutas destino para realizar un backup de las CFDs emitidas
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 3", mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
        vBackupRutaDestXML = mi_recordsetEmision.Fields("Valor")
    Else
        vBackupRutaDestXML = App.path & "\CFDs"
    End If
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 4", mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
        vBackupRutaDestPDF = mi_recordsetEmision.Fields("Valor")
    Else
        vBackupRutaDestPDF = App.path & "\CFDs"
    End If
    
    'Verifica la existencia de las carpetas que se utilizarán para el backup de los CFDs emitidos
    
    If Buscar_Carpeta(vBackupRutaDestXML) = False Then
        vBackupRutaDestXML = App.path & "\BkpCFDs\XML"
    End If
    
    If Buscar_Carpeta(vBackupRutaDestPDF) = False Then
        vBackupRutaDestPDF = App.path & "\BkpCFDs\PDF"
    End If
    
    'Verifica la vigencia del certificado
               
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute VerificaVigenciaCertificado " & oFactura.Empresa, mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
        vCertificado = mi_recordsetEmision.Fields("RutaCertificado")
        vLlave = mi_recordsetEmision.Fields("RutaLlavePrivada")
        vClave = mi_recordsetEmision.Fields("Clave")
                   
        If mi_recordsetEmision.Fields("DiasFaltantesReales") <= mi_recordsetEmision.Fields("DiasFaltantesAviso") Then
            If mi_recordsetEmision.Fields("DiasFaltantesReales") = 0 Then
                MsgBox "Hoy expira el certificado. Apartir de mañana NO podrá emitir comprobantes fiscales digitales." & Chr(10) & Chr(10) & "Tendrá que solicitar un nuevo certificado en el SAT.", Box_Informacion, "Tiempo de expiración del certificado"
            Else
                MsgBox "Falta(n) " & Trim(mi_recordsetEmision.Fields("DiasFaltantesReales")) & " día(s) para la expiración del certificado", Box_Informacion, "Tiempo de expiración del certificado"
            End If
        End If

    Else
        MsgBox "No se posible emitir el comprobante fiscal digital debido a que ha expirado el cetificado", Box_Error, "Verificación de la vigencia del certificado"

        Exit Sub

    End If
                         
    mi_recordsetEmision.Close
    Set mi_recordsetEmision = Nothing
               
    'Verifica existencia de los archivos (vCertificado, vLlave, vArchivoXSLT)
               
    If Not buscar_archivo(vCertificado) Then
        MsgBox "No se posible emitir el comprobante fiscal digital debido a que No se encuentra el certificado en la ruta: " & Chr(10) & Chr(10) & vCertificado, Box_Error, "Verificando Existencia del archivo"

        Exit Sub

    End If
               
    If Not buscar_archivo(vLlave) Then
        MsgBox "No se posible emitir el comprobante fiscal digital debido a que No se encuentra la llave en la ruta: " & Chr(10) & Chr(10) & vLlave, Box_Error, "Verificando Existencia del archivo"

        Exit Sub

    End If
               
    If Not buscar_archivo(vArchivoXSLT) Then
        MsgBox "No se posible emitir el comprobante fiscal digital debido a que No se encuentra el archivo: " & Chr(10) & Chr(10) & vArchivoXSLT, Box_Error, "Verificando Existencia del archivo"

        Exit Sub

    End If
               
    'Verifica la disponibilidad de folios
               
    Set mi_recordsetEmision = New ADODB.Recordset

    If oFactura.TipoDocto = "FC" Then
        Call usersesion.Consulta("Execute VerificaDisponibilidadFolio " & oFactura.Empresa & ",1", mi_ConexionEmision, mi_recordsetEmision, False, False)
    ElseIf oFactura.TipoDocto = "NC" Then
        Call usersesion.Consulta("Execute VerificaDisponibilidadFolio " & oFactura.Empresa & ",2", mi_ConexionEmision, mi_recordsetEmision, False, False)
    End If
     
    If Not mi_recordsetEmision.EOF Then
        vFolioCfdId = mi_recordsetEmision.Fields("FolioCfdId")
        vPrefijo = mi_recordsetEmision.Fields("Prefijo")
        vSerie = mi_recordsetEmision.Fields("Serie")
        vFolio = mi_recordsetEmision.Fields("FolioDisponible")
        vNoAprobacion = mi_recordsetEmision.Fields("NumAprobacion")
        vAnoAprobacion = mi_recordsetEmision.Fields("AnoAprobacion")
        vRutaDestXML = mi_recordsetEmision.Fields("RutaXML")
        vRutaDestPDF = mi_recordsetEmision.Fields("RutaPDF")
        vFolioDesde = mi_recordsetEmision.Fields("Desde")
        vFolioHasta = mi_recordsetEmision.Fields("Hasta")
        vUltimoFolioUtilizado = mi_recordsetEmision.Fields("UltimoFolioUtilizado")
                   
        'Verifica la existencia de las carpetas en donde se almacenaran los CFDs emitidos
    
        If Buscar_Carpeta(vRutaDestXML) = False Then
            vRutaDestXML = App.path & "\CFDs\XML"
        End If
       
        If Buscar_Carpeta(vRutaDestPDF) = False Then
            vRutaDestPDF = App.path & "\CFDs\PDF"
        End If
        
        If mi_recordsetEmision.Fields("FoliosFaltantesReales") <= mi_recordsetEmision.Fields("FoliosFaltantesAviso") Then
            If mi_recordsetEmision.Fields("FoliosFaltantesReales") = 1 Then
                MsgBox "Solo queda disponible este folio (" & Trim(vFolio) & ")" & Chr(10) & Chr(10) & "Tendrá que solicitar nuevos folios en el SAT.", Box_Informacion, "Verificación de folios"
            ElseIf mi_recordsetEmision.Fields("FoliosFaltantesReales") <> 0 Then
                MsgBox "Solo quedan " & Trim(mi_recordsetEmision.Fields("FoliosFaltantesReales")) & " folio(s) disponible(s) Del rango: " & Chr(10) & Chr(10) & "Del " & vFolioDesde & " Al " & vFolioHasta, Box_Informacion, "Verificación de folios"
            End If
        End If

    Else
        MsgBox "No se posible emitir el comprobante fiscal digital debido a que NO hay folios disponibles." & Chr(10) & Chr(10) & "Tendrá que solicitar nuevos folios en el SAT.", Box_Error, "Verificación de folios"

        Exit Sub

    End If
                        
    mi_recordsetEmision.Close
    Set mi_recordsetEmision = Nothing
    
    'Obtiene los importes del total de la factura
               
    Set mi_recordsetEmision = New ADODB.Recordset

    If oFactura.TipoDocto = "FC" Then
        Call usersesion.Consulta("Execute ObtenerImportesFacturaCfd " & oFactura.IdNoDocumento, mi_ConexionEmision, mi_recordsetEmision, False, False)
    ElseIf oFactura.TipoDocto = "NC" Then
        Call usersesion.Consulta("Execute ObtenerImportesNotaCreditoCfd " & oFactura.IdNoDocumento, mi_ConexionEmision, mi_recordsetEmision, False, False)
    End If
    
    If Not mi_recordsetEmision.EOF Then
        vSubTotal = mi_recordsetEmision.Fields("SubTotal")
        vDescuento = mi_recordsetEmision.Fields("Descuento")
        vIva = mi_recordsetEmision.Fields("Iva")
        vTotal = mi_recordsetEmision.Fields("Total")
    Else
        vSubTotal = 0
        vDescuento = 0
        vIva = 0
        vTotal = 0
    End If
                        
    mi_recordsetEmision.Close
    Set mi_recordsetEmision = Nothing
    
    'Obtiene otros datos de la factura o nota de crédito
               
    vMetodosDePago = ""
    vNoCuentasBancarias = ""
    
    Set mi_recordsetEmision = New ADODB.Recordset

    If oFactura.TipoDocto = "FC" Then
        Call usersesion.Consulta("Execute ObtenerOtrosDatosFacturaCfd " & oFactura.IdNoDocumento, mi_ConexionEmision, mi_recordsetEmision, False, False)
    
        If Not mi_recordsetEmision.EOF Then
            vMetodosDePago = mi_recordsetEmision.Fields("MetodosDePago")
            vNoCuentasBancarias = mi_recordsetEmision.Fields("NumCtasPago")
        End If
                            
        mi_recordsetEmision.Close
        Set mi_recordsetEmision = Nothing
    End If
    
    'Genera los textos para la forma y condiciones de pago
    
    If oFactura.TipoDocto = "FC" Then
        oFactura.FormaDePago = TextoFormaPago(mi_ConexionEmision, oFactura.IdNoDocumento)
        oFactura.CondicionesDePago = TextoCondicionesPago(mi_ConexionEmision, oFactura.IdNoDocumento)
        'oFactura.MetodoDePago = TextoMetodoPago(mi_ConexionEmision, oFactura.IdNoDocumento)
    ElseIf oFactura.TipoDocto = "NC" Then
        oFactura.FormaDePago = "UNA SOLA EXHIBICION"
        oFactura.CondicionesDePago = ""
        'oFactura.MetodoDePago = TextoMetodoPago(mi_ConexionEmision, oFactura.IdNoDocumento)
    End If
    
    vCantidadLetra = NumerosALetras(vTotal, , , , False)
               
    'Crea un registro en la tabla "TCfds" que se utilizara en el nodo comprobante del archivo XML
               
    Query = "Execute AgregarCfd "
    Query = Query & oFactura.Empresa & ","
    Query = Query & "" & oFactura.IdNoDocumento & ","
    Query = Query & "" & "2.2" & "," 'Versión del estándar bajo el que se encuentra expresado el comprobante
    Query = Query & "'" & vSerie & "'," 'Serie a la que corresponde el comprobante
    Query = Query & "'" & vFolio & "'," 'Folio del comprobante autorizado por el SAT
    Query = Query & "'" & Format(vFecha, "yyyy-mm-ddThh:mm:ss") & "'," 'Fecha y hora de expedición
    Query = Query & "'" & "" & "'," 'sello
    Query = Query & "" & vNoAprobacion & "," 'Número de aprobación del folio
    Query = Query & "" & vAnoAprobacion & "," 'Año de aprobaciòn del folio
    Query = Query & "'" & oFactura.FormaDePago & "'," 'Forma de pago: Una sola exibición o Parcialidades
    Query = Query & "'" & "" & "'," 'Número de serie del certificado de sello digital que ampara el comprobante a 20 posiciones
    Query = Query & "'" & "" & "'," 'Certificado de sello digital como textto en formato base 64
    Query = Query & "'" & oFactura.CondicionesDePago & "'," 'Condiciones comerciales aplicables para el pago del cfd
    Query = Query & "" & vSubTotal & "," 'Subtotal antes de descuentos e impuestos
    Query = Query & "" & vDescuento & "," 'Descuento aplicable antes de impuestos
    Query = Query & "'" & "" & "'," 'Motivo de descuento
    Query = Query & "'" & "1.0" & "'," 'Tipo de cambio conforme a la moneda usada
    Query = Query & "'" & "MXP" & "'," 'Moneda utilizada para expresar los montos
    Query = Query & "" & vTotal & "," 'Es la suma del subtotal menos los descuentos aplicables más los impuestos trasladados menos los impuestos retenidos

    If oFactura.TipoDocto = "FC" Then 'Tipo de comprobante. Efecto del comprobante fiscal para el contribuyente emisor
        Query = Query & "'" & "ingreso" & "',"
    ElseIf oFactura.TipoDocto = "NC" Then
        Query = Query & "'" & "egreso" & "',"
    End If

    Query = Query & "'" & vMetodosDePago & "',"  'Método de pago. Se entiende con leyendas tales como: Cheque, Efectivo, etc.
    Query = Query & "'" & "Mexico, D.F." & "'," 'Lugar de expedición del comprobante

    If oFactura.TipoDocto = "FC" Then 'Numero cuenta Pago. 4 últimos digitos del número de cuenta con la que se realizó el pago
        Query = Query & "'" & vNoCuentasBancarias & "',"
    Else
        Query = Query & "'" & "" & "',"
    End If

    Query = Query & "'" & "" & "'," 'Folio fiscal del comprobante que se hubiese expedido por el valor total del comprobante, tratándose de parcialidades
    Query = Query & "'" & "" & "'," 'Serie del folio fiscal del comprobante que se hubiese expedido por el valor total del comprobante, tratándose de parcialidades
    Query = Query & "NULL," 'Fecha de expedición del comprobante que se hubiese emitido por el valor total del comprobante, tratándose de parcialidades
    Query = Query & "0," 'Total del comprobante que se hubiese expedido por el valor total de la operación, tratándose de parcialidades
    Query = Query & "" & vIva & "," 'Impuesto al valor agregado
    Query = Query & "'" & vCantidadLetra & "',"
    Query = Query & "'1',"

    If oFactura.TipoDocto = "FC" Then
        Query = Query & "'I',"
    ElseIf oFactura.TipoDocto = "NC" Then
        Query = Query & "'E',"
    End If

    Query = Query & "'" & Replace(Replace(Replace(vRFCCliente, "-", ""), " ", ""), "_", "") & "'"
    
    registro = 0
    Call usersesion.InsertarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
    
    'Actualiza el consecutivo del folio en la tabla TFolioCfd
               
    Set mi_comando = New ADODB.Command

    Query = "Execute ActualizarFolioCfd "
    Query = Query & "" & vFolioCfdId & ","
    Query = Query & "" & vFolio & ""

    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
               
    'Actualiza el folio en la tabla TFacturasdetalle
               
    Set mi_comando = New ADODB.Command

    If oFactura.TipoDocto = "FC" Then
        Query = "Execute ActualizarFolioCfdFacturaDetalle "
    ElseIf oFactura.TipoDocto = "NC" Then
        Query = "Execute ActualizarFolioCfdNotaCreditoDetalle "
    End If

    Query = Query & "" & oFactura.IdNoDocumento & ","
    Query = Query & "'" & vSerie & "',"
    Query = Query & "'" & vFolio & "'"

    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
               
    'Actualiza el folio en la tabla TFacturas
               
    Set mi_comando = New ADODB.Command

    If oFactura.TipoDocto = "FC" Then
        Query = "Execute ActualizarFolioCfdFactura "
    ElseIf oFactura.TipoDocto = "NC" Then
        Query = "Execute ActualizarFolioCfdNotaCredito "
    End If

    Query = Query & "" & oFactura.IdNoDocumento & ","
    Query = Query & "'" & vSerie & "',"
    Query = Query & "'" & vFolio & "',"
    Query = Query & "'" & Format(vFecha, "yyyymmdd hh:mm:ss") & "'"

    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
               
    'Pone el status de impreso para el documento recien cerrado y NO se podra imprimir nuevamente

    Set mi_comando = New ADODB.Command

    If oFactura.TipoDocto = "FC" Then
        Query = "Execute ActualizarStatusImpresionFactura "
    ElseIf oFactura.TipoDocto = "NC" Then
        Query = "Execute ActualizarStatusImpresionNotaCredito "
    End If

    Query = Query & "" & oFactura.IdNoDocumento & ","
    Query = Query & "'" & oFactura.Usuario & "'"

    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
    
    'Especifica el nombre para los archivos XML y PDF
               
    vArchivoDest = ""

    If Len(Trim(vPrefijo)) > 0 Then
        vArchivoDest = vArchivoDest & Trim(vPrefijo) & "-"
    End If

    If Len(Trim(vSerie)) > 0 Then
        vArchivoDest = vArchivoDest & Trim(vSerie) & "-"
    End If

    If Len(Trim(vFolio)) > 0 Then
        vArchivoDest = vArchivoDest & Trim(vFolio) & ""
    End If
    
    vArchivoDestXML = vArchivoDest & ".xml"
    vArchivoDestPDF = vArchivoDest & ".pdf"
    
    'Genera el documento XML y PDF del CFD
    
    vRutaDestXML = vRutaDestXML & "\" & Format(year(vFecha), "0000") & "\" & Format(vFecha, "mmm") & "\" & Format(Day(vFecha), "00")
    CrearDirectorio vRutaDestXML
    
    vRutaDestPDF = vRutaDestPDF & "\" & Format(year(vFecha), "0000") & "\" & Format(vFecha, "mmm") & "\" & Format(Day(vFecha), "00")
    CrearDirectorio vRutaDestPDF
    
    CrearCFD vRutaDestXML, vArchivoDestXML, oFactura.Empresa, oFactura.IdNoDocumento, "Nuevo", vCertificado, vLlave, vClave, vArchivoXSLT
    CrearPDF vRutaDestPDF, vArchivoDestPDF, pFormulario, pIdReporteFormato, oFactura.Empresa, oFactura.IdNoDocumento, NumerosALetras(oFactura.TotalDocto, , , , False), pExportarPDF, pVerPDF, pVentanaVistaPDF
    
    'Realizar el backup del CFD recien emitido
    
    vBackupRutaDestXML = vBackupRutaDestXML & "\" & Format(year(vFecha), "0000") & "\" & Format(vFecha, "mmm") & "\" & Format(Day(vFecha), "00")
    CrearDirectorio vBackupRutaDestXML
    
    vBackupRutaDestPDF = vBackupRutaDestPDF & "\" & Format(year(vFecha), "0000") & "\" & Format(vFecha, "mmm") & "\" & Format(Day(vFecha), "00")
    CrearDirectorio vBackupRutaDestPDF
    
    FileCopy vRutaDestXML & vArchivoDestXML, vBackupRutaDestXML & "\" & vArchivoDestXML
    FileCopy vRutaDestPDF & vArchivoDestPDF, vBackupRutaDestPDF & "\" & vArchivoDestPDF
    
    If oFactura.TipoDocto = "FC" Then
        MsgBox "Se ha emitido correctamente la factura electrónica." & Chr(10) & Chr(10) & "El folio asignado por el SAT es el: ( " & vFolio & " )", Box_Informacion, "Emisión de comprobante fiscal digital"
    ElseIf oFactura.TipoDocto = "NC" Then
        MsgBox "Se ha emitido correctamente la nota de crédito electrónica." & Chr(10) & Chr(10) & "El folio asignado por el SAT es el: ( " & vFolio & " )", Box_Informacion, "Emisión de comprobante fiscal digital"
    End If
    
    'Abre la carpeta en donde se almacenan los archivos XML
    
    Shell "explorer " & vRutaDestXML, vbMinimizedNoFocus
    
    'Abre la carpeta en donde se almacenan los archivos PDF
    
    Shell "explorer " & vRutaDestPDF, vbMinimizedNoFocus
    
    'Muestra el reporte sin formato y este se utiliza para las forma continuas
    
    If pIdReporteFormatoSinFormato <> 0 Then
        'ImprimirDocumento pFormulario, pIdReporteFormatoSinFormato, oFactura.IdNoDocumento, False, "", False, pVentanaVista
        ImprimirDocumento pFormulario, pIdReporteFormatoSinFormato, oFactura.IdNoDocumento & ",'" & NumerosALetras(oFactura.TotalDocto, , , , False) & "','" & oFactura.FormaDePago & "','" & oFactura.CondicionesDePago & "'", False, "", False, pVentanaVista
    End If
    
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
  
    If mi_ConexionEmision.State = 1 Then
        mi_ConexionEmision.Close
        Set mi_ConexionEmision = Nothing
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Emisión de comprobante fiscal digital"
    Err.Clear
    
    If mi_ConexionEmision.State = 1 Then
        mi_ConexionEmision.Close
        Set mi_ConexionEmision = Nothing
    End If

End Sub

Public Function TextoFormaPago(ByRef pConexion As ADODB.Connection, _
                               pDocumentoId As Long) As String

    Dim mi_recordsetTexto As ADODB.Recordset

    Dim i                 As Integer, a As Integer

    Dim vCadena           As String
    
    Set mi_recordsetTexto = New ADODB.Recordset
    
    If oFactura.TipoDocto = "FC" Then
        Call usersesion.Consulta("Execute EtapasPagoFactura " & pDocumentoId, pConexion, mi_recordsetTexto, False, False)
    
        If Not mi_recordsetTexto.EOF Then

            With mi_recordsetTexto
                a = 0

                For i = 1 To 5
            
                    If i = 1 Then
                        If .Fields("Porcentaje1") <> 0 Then
                            vCadena = "UNA"
                            a = 1
                        Else
                            a = 0
                        End If
            
                    ElseIf i = 2 Then

                        If .Fields("Porcentaje2") <> 0 And a = 1 Then
                            vCadena = "DOS"
                            a = 2
                        ElseIf .Fields("Porcentaje2") <> 0 And a = 0 Then
                            vCadena = "UNA"
                            a = 1
                        Else
                            a = 0
                        End If
            
                    ElseIf i = 3 Then

                        If .Fields("Porcentaje3") <> 0 And a = 2 Then
                            vCadena = "TRES"
                            a = 3
                        ElseIf .Fields("Porcentaje3") <> 0 And a = 1 Then
                            vCadena = "DOS"
                            a = 2
                        ElseIf .Fields("Porcentaje3") <> 0 And a = 0 Then
                            vCadena = "UNA"
                            a = 1
                        Else
                            a = 0
                        End If
            
                    ElseIf i = 4 Then

                        If .Fields("Porcentaje4") <> 0 And a = 3 Then
                            vCadena = "CUATRO"
                            a = 4
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 2 Then
                            vCadena = "TRES"
                            a = 3
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 1 Then
                            vCadena = "DOS"
                            a = 2
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 0 Then
                            vCadena = "UNA"
                            a = 1
                        Else
                            a = 0
                        End If
                
                    ElseIf i = 5 Then

                        If .Fields("Porcentaje5") <> 0 And a = 4 Then
                            vCadena = "CINCO"
                            a = 5
            
                        ElseIf .Fields("Porcentaje5") <> 0 And a = 3 Then
                            vCadena = "CUATRO"
                            a = 4
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 2 Then
                            vCadena = "TRES"
                            a = 3
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 1 Then
                            vCadena = "DOS"
                            a = 2
                        ElseIf .Fields("Porcentaje5") <> 0 And a = 0 Then
                            vCadena = "UNA"
                            a = 1
                        Else
                            a = 0
                        End If
                    End If

                Next

            End With
        
            If vCadena = "UNA" Then
                'vcadena = "Esta factura se pagará en " & vcadena & " exhibición"
                vCadena = "UNA SOLA EXHIBICION"
            Else
                'vcadena = "Esta factura se pagará en " & vcadena & " exhibiciones"
                vCadena = vCadena & " EXHIBICIONES"
            End If
        
        End If
    End If
    
    mi_recordsetTexto.Close
    Set mi_recordsetTexto = Nothing
    
    TextoFormaPago = vCadena
End Function

Public Function TextoCondicionesPago(ByRef pConexion As ADODB.Connection, _
                                     pDocumentoId As Long) As String

    Dim mi_recordsetTexto As ADODB.Recordset

    Dim i                 As Integer, a As Integer
    
    Dim vCadena           As String
    
    Set mi_recordsetTexto = New ADODB.Recordset
    
    If oFactura.TipoDocto = "FC" Then
        Call usersesion.Consulta("Execute EtapasPagoFactura " & pDocumentoId, pConexion, mi_recordsetTexto, False, False)
    
        If Not mi_recordsetTexto.EOF Then

            With mi_recordsetTexto
                a = 0

                For i = 1 To 5
            
                    If i = 1 Then
                        If .Fields("Porcentaje1") <> 0 Then
                            vCadena = .Fields("Porcentaje1") & "% " & .Fields("Etapa1")
                            a = 1
                        Else
                            a = 0
                        End If
            
                    ElseIf i = 2 Then

                        If .Fields("Porcentaje2") <> 0 And a = 1 Then
                            vCadena = .Fields("Porcentaje1") & "% " & .Fields("Etapa1") & ", " & .Fields("Porcentaje2") & "% " & .Fields("Etapa2")
                            a = 2
                        ElseIf .Fields("Porcentaje2") <> 0 And a = 0 Then
                            vCadena = .Fields("Porcentaje2") & "% " & .Fields("Etapa2")
                            a = 1
                        Else
                            a = 0
                        End If
            
                    ElseIf i = 3 Then

                        If .Fields("Porcentaje3") <> 0 And a = 2 Then
                            vCadena = .Fields("Porcentaje1") & "% " & .Fields("Etapa1") & ", " & .Fields("Porcentaje2") & "% " & .Fields("Etapa2") & ", " & .Fields("Porcentaje3") & "% " & .Fields("Etapa3")
                            a = 3
                        ElseIf .Fields("Porcentaje3") <> 0 And a = 1 Then
                            vCadena = .Fields("Porcentaje2") & "% " & .Fields("Etapa2") & ", " & .Fields("Porcentaje3") & "% " & .Fields("Etapa3")
                            a = 2
                        ElseIf .Fields("Porcentaje3") <> 0 And a = 0 Then
                            vCadena = .Fields("Porcentaje3") & "% " & .Fields("Etapa3")
                            a = 1
                        Else
                            a = 0
                        End If
            
                    ElseIf i = 4 Then

                        If .Fields("Porcentaje4") <> 0 And a = 3 Then
                            vCadena = .Fields("Porcentaje1") & "% " & .Fields("Etapa1") & ", " & .Fields("Porcentaje2") & "% " & .Fields("Etapa2") & ", " & .Fields("Porcentaje3") & "% " & .Fields("Etapa3") & ", " & .Fields("Porcentaje4") & "% " & .Fields("Etapa4")
                            a = 4
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 2 Then
                            vCadena = .Fields("Porcentaje2") & "% " & .Fields("Etapa2") & ", " & .Fields("Porcentaje3") & "% " & .Fields("Etapa3") & ", " & .Fields("Porcentaje4") & "% " & .Fields("Etapa4")
                            a = 3
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 1 Then
                            vCadena = .Fields("Porcentaje3") & "% " & .Fields("Etapa3") & ", " & .Fields("Porcentaje4") & "% " & .Fields("Etapa4")
                            a = 2
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 0 Then
                            vCadena = .Fields("Porcentaje4") & "% " & .Fields("Etapa4")
                            a = 1
                        Else
                            a = 0
                        End If
                
                    ElseIf i = 5 Then

                        If .Fields("Porcentaje5") <> 0 And a = 4 Then
                            vCadena = .Fields("Porcentaje1") & "% " & .Fields("Etapa1") & ", " & .Fields("Porcentaje2") & "% " & .Fields("Etapa2") & ", " & .Fields("Porcentaje3") & "% " & .Fields("Etapa3") & ", " & .Fields("Porcentaje4") & "% " & .Fields("Etapa4") & ", " & .Fields("Porcentaje5") & "% " & .Fields("Etapa5")
                            a = 5
            
                        ElseIf .Fields("Porcentaje5") <> 0 And a = 3 Then
                            vCadena = .Fields("Porcentaje2") & "% " & .Fields("Etapa2") & ", " & .Fields("Porcentaje3") & "% " & .Fields("Etapa3") & ", " & .Fields("Porcentaje4") & "% " & .Fields("Etapa4") & ", " & .Fields("Porcentaje5") & "% " & .Fields("Etapa5")
                            a = 4
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 2 Then
                            vCadena = .Fields("Porcentaje3") & "% " & .Fields("Etapa3") & ", " & .Fields("Porcentaje4") & "% " & .Fields("Etapa4") & ", " & .Fields("Porcentaje5") & "% " & .Fields("Etapa5")
                            a = 3
                        ElseIf .Fields("Porcentaje4") <> 0 And a = 1 Then
                            vCadena = .Fields("Porcentaje4") & "% " & .Fields("Etapa4") & ", " & .Fields("Porcentaje5") & "% " & .Fields("Etapa5")
                            a = 2
                        ElseIf .Fields("Porcentaje5") <> 0 And a = 0 Then
                            vCadena = .Fields("Porcentaje5") & "% " & .Fields("Etapa5")
                            a = 1
                        Else
                            a = 0
                        End If
                    End If

                Next

            End With

        End If
    End If
    
    mi_recordsetTexto.Close
    Set mi_recordsetTexto = Nothing
    
    TextoCondicionesPago = vCadena
End Function

Public Function TextoMetodoPago(ByRef pConexion As ADODB.Connection, _
                                pDocumentoId As Long) As String

    Dim mi_recordsetTexto As ADODB.Recordset

    Dim vCadena           As String
    
    Set mi_recordsetTexto = New ADODB.Recordset
    Call usersesion.Consulta("Execute MetodoPago " & pDocumentoId, pConexion, mi_recordsetTexto, False, False)
    
    If Not mi_recordsetTexto.EOF Then
        vCadena = mi_recordsetTexto.Fields("FormaPago")
    End If
    
    mi_recordsetTexto.Close
    Set mi_recordsetTexto = Nothing
    
    TextoMetodoPago = vCadena
End Function

Private Sub CrearPDF(pRutaDestPDF As String, _
                     pArchivoDestPDF As String, _
                     pFormulario As Form, _
                     pIdReporteFormato As Integer, _
                     pEmpresaId As Long, _
                     pDocumentoId As Long, _
                     pNumeroLetra As String, _
                     Optional pExportarPDF As Boolean = False, _
                     Optional pVerPDF As Boolean = False, _
                     Optional pVentanaVista As Boolean = True)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Agrega una \ al final de la ruta en caso de no tenerla

    pRutaDestPDF = IIf(Right(pRutaDestPDF, 1) = "\", pRutaDestPDF, pRutaDestPDF & "\")

    'ImprimirDocumento pFormulario, pIdReporteFormato, pDocumentoId, pExportarPDF, pRutaDestPDF & pArchivoDestPDF, pVerPDF, pVentanaVista
    ImprimirDocumento pFormulario, pIdReporteFormato, pDocumentoId & ",'" & pNumeroLetra & "','" & oFactura.FormaDePago & "','" & oFactura.CondicionesDePago & "'", pExportarPDF, pRutaDestPDF & pArchivoDestPDF, pVerPDF, pVentanaVista

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Creación de PDF"
    Err.Clear
End Sub

'********************************************************************************************************************
'********************************************************************************************************************
'********************************************************************************************************************

Private Sub CrearCFD(pRutaDestXML As String, _
                     pArchivoDestXML As String, _
                     pEmpresaId As Long, _
                     pDocumentoId As Long, _
                     pEstatus As String, _
                     pCertificado As String, _
                     pLlave As String, _
                     pClave As String, _
                     pArchivoXSLT As String)
           
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim Comprobante As MSXML2.IXMLDOMNode
    
    'Agrega una \ al final de la ruta en caso de no tenerla
    
    pRutaDestXML = IIf(Right(pRutaDestXML, 1) = "\", pRutaDestXML, pRutaDestXML & "\")
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_ConexionCFD, Error)

    ' Inicializamos la variable para que contenga el DOM del CFD
    
    Set m_xmlDOM = CrearDOM(pEmpresaId, pDocumentoId)
    
    ' Creamos el nodo raiz "Comprobante"
    
    Set Comprobante = CrearNodoComprobante(pEmpresaId, pDocumentoId, pEstatus)
    m_xmlDOM.appendChild Comprobante
    IndentarNodo Comprobante, 1
    
    CrearNodoEmisor Comprobante, pEmpresaId, pDocumentoId
    IndentarNodo Comprobante, 1
    
    CrearNodoReceptor Comprobante, pEmpresaId, pDocumentoId
    IndentarNodo Comprobante, 1
    
    CrearNodoConceptos Comprobante, pEmpresaId, pDocumentoId
    IndentarNodo Comprobante, 1
    
    CrearNodoImpuestos Comprobante, pEmpresaId, pDocumentoId
    IndentarNodo Comprobante, 0

    SellarCFD Comprobante, pEmpresaId, pDocumentoId, pCertificado, pLlave, pClave, pArchivoXSLT
    m_xmlDOM.Save pRutaDestXML & pArchivoDestXML
    
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
  
    If mi_ConexionCFD.State = 1 Then
        mi_ConexionCFD.Close
        Set mi_ConexionCFD = Nothing
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Generación de XML"
    Err.Clear
    
    If mi_ConexionCFD.State = 1 Then
        mi_ConexionCFD.Close
        Set mi_ConexionCFD = Nothing
    End If

End Sub

Private Function CrearDOM(pEmpresaId As Long, _
                          pDocumentoId As Long) As MSXML2.DOMDocument60

    Dim oDOM As New MSXML2.DOMDocument60

    oDOM.async = False
    oDOM.validateOnParse = False
    oDOM.resolveExternals = False

    Dim Nodo As MSXML2.IXMLDOMNode

    Set Nodo = oDOM.createProcessingInstruction("xml", "version=""1.0"" encoding=""UTF-8""")
     
    oDOM.appendChild Nodo
    Set Nodo = Nothing

    Set CrearDOM = oDOM
End Function

Private Function CrearNodoComprobante(pEmpresaId As Long, _
                                      pDocumentoId As Long, _
                                      pEstatus As String) As MSXML2.IXMLDOMNode

    Dim Comprobante As MSXML2.IXMLDOMNode
    
    Set Comprobante = m_xmlDOM.createElement("Comprobante")
    CrearAtributosComprobante Comprobante, pEmpresaId, pDocumentoId, pEstatus
    Set CrearNodoComprobante = Comprobante
End Function

Private Sub CrearAtributosComprobante(Nodo As MSXML2.IXMLDOMElement, _
                                      pEmpresaId As Long, _
                                      pDocumentoId As Long, _
                                      pEstatus As String)

    Dim rstComprobante As ADODB.Recordset

    Dim vFolio         As String
        
    Set mi_recordsetCFD = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarCfd " & pEmpresaId & "," & pDocumentoId, mi_ConexionCFD, mi_recordsetCFD, False, False)
                       
    If Not mi_recordsetCFD.EOF Then

        With mi_recordsetCFD
            Nodo.setAttribute "xmlns", vValidacionSAT1
            Nodo.setAttribute "xmlns:xsi", vValidacionSAT2
            Nodo.setAttribute "xsi:schemaLocation", vValidacionSAT3
        
            Nodo.setAttribute "version", Trim(.Fields("Version"))

            If Len(Trim(.Fields("Serie"))) > 0 Then
                Nodo.setAttribute "serie", Trim(.Fields("Serie"))
            End If

            Nodo.setAttribute "folio", Trim(.Fields("folio"))
            Nodo.setAttribute "fecha", Format(Trim(.Fields("Fecha")), "yyyy-mm-ddThh:nn:ss")
            'Nodo.setAttribute "sello", Trim(.Fields("Sello"))
            Nodo.setAttribute "noAprobacion", Trim(.Fields("NoAprobacion"))
            Nodo.setAttribute "anoAprobacion", Trim(.Fields("AnoAprobacion"))
            Nodo.setAttribute "formaDePago", ReemplazarCaracteres(Trim(.Fields("FormaDePago")))

            'Nodo.setAttribute "noCertificado", Trim(.Fields("NoCertificado"))
            'Nodo.setAttribute "certificado", Trim(.Fields("Certificado"))
            If Len(Trim(.Fields("CondicionesDePago"))) > 0 Then
                Nodo.setAttribute "condicionesDePago", ReemplazarCaracteres(Trim(.Fields("CondicionesDePago")))
            End If

            Nodo.setAttribute "subTotal", Format(Trim(.Fields("SubTotal")), "##########0.00")
            Nodo.setAttribute "descuento", Format(Trim(.Fields("Descuento")), "##########0.00")

            If Len(Trim(.Fields("MotivoDescuento"))) > 0 Then
                Nodo.setAttribute "motivoDescuento", ReemplazarCaracteres(Trim(.Fields("MotivoDescuento")))
            End If

            Nodo.setAttribute "TipoCambio", Trim(.Fields("TipoCambio"))
            Nodo.setAttribute "Moneda", Trim(.Fields("Moneda"))
            Nodo.setAttribute "total", Format(Trim(.Fields("Total")), "##########0.00")
            Nodo.setAttribute "tipoDeComprobante", ReemplazarCaracteres(Trim(.Fields("TipoDeComprobante")))
            Nodo.setAttribute "metodoDePago", ReemplazarCaracteres(Trim(.Fields("MetodoDePago")))
            Nodo.setAttribute "LugarExpedicion", Trim(.Fields("LugarExpedicion"))

            If oFactura.TipoDocto = "FC" Then
                Nodo.setAttribute "NumCtaPago", Trim(.Fields("NumCtaPago"))
            End If

            'Nodo.setAttribute "FolioFiscalOrig", Trim(.Fields("FolioFiscalOrig"))
            'Nodo.setAttribute "SerieFolioFiscalOrig", Trim(.Fields("SerieFolioFiscalOrig"))
            'Nodo.setAttribute "FechaFolioFiscalOrig", Format(Trim(.Fields("FechaFolioFiscalOrig")), "yyyy-mm-ddThh:nn:ss")
            'Nodo.setAttribute "MontoFolioFiscalOrig", Format(Trim(.Fields("MontoFolioFiscalOrig")), "##########0.00")
        End With

    End If
                        
    mi_recordsetCFD.Close
    Set mi_recordsetCFD = Nothing
End Sub

Private Sub CrearNodoEmisor(Nodo As MSXML2.IXMLDOMNode, _
                            pEmpresaId As Long, _
                            pDocumentoId As Long)

    Dim Emisor        As MSXML2.IXMLDOMElement

    Dim DomFiscal     As MSXML2.IXMLDOMElement

    Dim ExpedidoEn    As MSXML2.IXMLDOMElement

    Dim RegimenFiscal As MSXML2.IXMLDOMElement
    
    Set mi_recordsetCFD = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarEmpresaCfd " & pEmpresaId, mi_ConexionCFD, mi_recordsetCFD, False, False)
                       
    If Not mi_recordsetCFD.EOF Then

        With mi_recordsetCFD
            Set Emisor = CrearNodo("Emisor")
            'Emisor.setAttribute "rfc", ReemplazarCaracteres(Trim(.Fields("RFC")))
            Emisor.setAttribute "rfc", Replace(Replace(Replace(ReemplazarCaracteres(Trim(.Fields("RFC"))), "-", ""), " ", ""), "_", "")
            Emisor.setAttribute "nombre", ReemplazarCaracteres(Trim(.Fields("RazonSocial")))
            IndentarNodo Emisor, 2
    
            Set DomFiscal = CrearNodo("DomicilioFiscal")

            DomFiscal.setAttribute "calle", ReemplazarCaracteres(Trim(.Fields("DFCalle")))

            If ChecaDato(.Fields("DFNumExt")) Then DomFiscal.setAttribute "noExterior", ReemplazarCaracteres(Trim(.Fields("DFNumExt")))
            If ChecaDato(.Fields("DFNumInt")) Then DomFiscal.setAttribute "noInterior", ReemplazarCaracteres(Trim(.Fields("DFNumInt")))
            If ChecaDato(.Fields("DFColonia")) Then DomFiscal.setAttribute "colonia", ReemplazarCaracteres(Trim(.Fields("DFColonia")))
            If ChecaDato(.Fields("DFLocalidad")) Then DomFiscal.setAttribute "localidad", ReemplazarCaracteres(Trim(.Fields("DFLocalidad")))

            DomFiscal.setAttribute "municipio", ReemplazarCaracteres(Trim(.Fields("DFDelMpio")))
            DomFiscal.setAttribute "estado", ReemplazarCaracteres(Trim(.Fields("DFEStado")))
            DomFiscal.setAttribute "pais", ReemplazarCaracteres(Trim(.Fields("DFPais")))
            DomFiscal.setAttribute "codigoPostal", ReemplazarCaracteres(Trim(.Fields("DFCodigoPostal")))
            Emisor.appendChild DomFiscal
            IndentarNodo Emisor, 2
            
            If .Fields("DomiciliosIguales") <> "S" Then
                Set ExpedidoEn = CrearNodo("ExpedidoEn")

                If ChecaDato(.Fields("DECalle")) Then ExpedidoEn.setAttribute "calle", ReemplazarCaracteres(Trim(.Fields("DECalle")))
                If ChecaDato(.Fields("DENumExt")) Then ExpedidoEn.setAttribute "noExterior", ReemplazarCaracteres(Trim(.Fields("DENumExt")))
                If ChecaDato(.Fields("DENumInt")) Then ExpedidoEn.setAttribute "noInterior", ReemplazarCaracteres(Trim(.Fields("DENumInt")))
                If ChecaDato(.Fields("DEColonia")) Then ExpedidoEn.setAttribute "colonia", ReemplazarCaracteres(Trim(.Fields("DEColonia")))
                If ChecaDato(.Fields("DELocalidad")) Then ExpedidoEn.setAttribute "localidad", ReemplazarCaracteres(Trim(.Fields("DELocalidad")))
                If ChecaDato(.Fields("DEDelMpio")) Then ExpedidoEn.setAttribute "municipio", ReemplazarCaracteres(Trim(.Fields("DEDelMpio")))
                If ChecaDato(.Fields("DEEStado")) Then ExpedidoEn.setAttribute "estado", ReemplazarCaracteres(Trim(.Fields("DEEStado")))
                ExpedidoEn.setAttribute "pais", ReemplazarCaracteres(Trim(.Fields("DEPais")))

                If ChecaDato(.Fields("DECodigoPostal")) Then ExpedidoEn.setAttribute "codigoPostal", ReemplazarCaracteres(Trim(.Fields("DECodigoPostal")))
                Emisor.appendChild ExpedidoEn
                IndentarNodo Emisor, 1
            End If
            
            Set RegimenFiscal = CrearNodo("RegimenFiscal")
            RegimenFiscal.setAttribute "Regimen", ReemplazarCaracteres(Trim(.Fields("RegimenFiscal")))
            Emisor.appendChild RegimenFiscal
            IndentarNodo Emisor, 2
            
            Nodo.appendChild Emisor
        End With

    End If
    
    mi_recordsetCFD.Close
    Set mi_recordsetCFD = Nothing
End Sub

Private Sub CrearNodoReceptor(Nodo As MSXML2.IXMLDOMNode, _
                              pEmpresaId As Long, _
                              pDocumentoId As Long)

    Dim Receptor  As MSXML2.IXMLDOMElement

    Dim Domicilio As MSXML2.IXMLDOMElement

    Set mi_recordsetCFD = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarClienteCfd " & pDocumentoId, mi_ConexionCFD, mi_recordsetCFD, False, False)
                       
    If Not mi_recordsetCFD.EOF Then

        With mi_recordsetCFD
            Set Receptor = CrearNodo("Receptor")
            'Receptor.setAttribute "rfc", ReemplazarCaracteres(Trim(.Fields("RFC")))
            Receptor.setAttribute "rfc", Replace(Replace(Replace(ReemplazarCaracteres(Trim(.Fields("RFC"))), "-", ""), " ", ""), "_", "")
            Receptor.setAttribute "nombre", ReemplazarCaracteres(Trim(.Fields("RazonSocial")))
            IndentarNodo Receptor, 2
    
            Set Domicilio = CrearNodo("Domicilio")

            If ChecaDato(.Fields("calle")) Then Domicilio.setAttribute "calle", ReemplazarCaracteres(Trim(.Fields("calle")))
            If ChecaDato(.Fields("NoExterior")) Then Domicilio.setAttribute "noExterior", ReemplazarCaracteres(Trim(.Fields("NoExterior")))
            If ChecaDato(.Fields("NoInterior")) Then Domicilio.setAttribute "noInterior", ReemplazarCaracteres(Trim(.Fields("NoInterior")))
            If ChecaDato(.Fields("colonia")) Then Domicilio.setAttribute "colonia", ReemplazarCaracteres(Trim(.Fields("colonia")))
            If ChecaDato(.Fields("localidad")) Then Domicilio.setAttribute "localidad", ReemplazarCaracteres(Trim(.Fields("localidad")))
            If ChecaDato(.Fields("DelMpio")) Then Domicilio.setAttribute "municipio", ReemplazarCaracteres(Trim(.Fields("DelMpio")))
            If ChecaDato(.Fields("Estado")) Then Domicilio.setAttribute "estado", ReemplazarCaracteres(Trim(.Fields("Estado")))

            Domicilio.setAttribute "pais", ReemplazarCaracteres(Trim(.Fields("pais")))

            If ChecaDato(.Fields("CodigoPostal")) Then Domicilio.setAttribute "codigoPostal", ReemplazarCaracteres(Trim(.Fields("CodigoPostal")))
            Receptor.appendChild Domicilio
            IndentarNodo Receptor, 1

            Nodo.appendChild Receptor
        End With

    End If
    
    mi_recordsetCFD.Close
    Set mi_recordsetCFD = Nothing
End Sub

Private Sub CrearNodoConceptos(Nodo As MSXML2.IXMLDOMNode, _
                               pEmpresaId As Long, _
                               pDocumentoId As Long)

    Dim Conceptos As MSXML2.IXMLDOMElement

    Dim Concepto  As MSXML2.IXMLDOMElement
    
    Set mi_recordsetCFD = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarPartidasCfd " & pDocumentoId, mi_ConexionCFD, mi_recordsetCFD, False, False)
                       
    If Not mi_recordsetCFD.EOF Then

        With mi_recordsetCFD
            Set Conceptos = CrearNodo("Conceptos")
            IndentarNodo Conceptos, 2

            Do While Not .EOF
                Set Concepto = CrearNodo("Concepto")
                Concepto.setAttribute "cantidad", Format(Trim(.Fields("cantidad")), "##########0.00")
                Concepto.setAttribute "unidad", ReemplazarCaracteres(Trim(.Fields("Unidad")))
                'If ChecaDato(.Fields("NoIdentificacion")) Then Concepto.setAttribute "noIdentificacion", ReemplazarCaracteres(Trim(.Fields("NoIdentificacion")))
                Concepto.setAttribute "descripcion", ReemplazarCaracteres(Trim(.Fields("Descripcion")))
                Concepto.setAttribute "valorUnitario", Format(Trim(.Fields("ValorUnitario")), "##########0.00")
                Concepto.setAttribute "importe", Format(Trim(.Fields("Importe")), "##########0.00")
                Conceptos.appendChild Concepto
                IndentarNodo Conceptos, 1
            
                .MoveNext
            Loop
            
            Nodo.appendChild Conceptos
        End With

    End If
    
    mi_recordsetCFD.Close
    Set mi_recordsetCFD = Nothing
End Sub

Private Sub CrearNodoImpuestos(Nodo As MSXML2.IXMLDOMNode, _
                               pEmpresaId As Long, _
                               pDocumentoId As Long)

    Dim Impuestos As MSXML2.IXMLDOMElement

    Dim Traslados As MSXML2.IXMLDOMElement

    Dim Traslado  As MSXML2.IXMLDOMElement
    
    Set mi_recordsetCFD = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarImpuestosCfd " & pDocumentoId, mi_ConexionCFD, mi_recordsetCFD, False, False)
                       
    If Not mi_recordsetCFD.EOF Then

        With mi_recordsetCFD
            Set Impuestos = CrearNodo("Impuestos")

            If ChecaDato(.Fields("IvaFac")) Then Impuestos.setAttribute "totalImpuestosTrasladados", Format(Trim(.Fields("IvaFac")), "##########0.00")
            IndentarNodo Impuestos, 2
            
            Set Traslados = CrearNodo("Traslados")
            IndentarNodo Traslados, 3
            Impuestos.appendChild Traslados
    
            Do While Not .EOF
                Set Traslado = CrearNodo("Traslado")
                Traslado.setAttribute "impuesto", Trim(.Fields("Impuesto"))
                Traslado.setAttribute "tasa", Format(Trim(.Fields("Tasa")), "##########0.00")
                Traslado.setAttribute "importe", Format(Trim(.Fields("Importe")), "##########0.00")
                Traslados.appendChild Traslado
                IndentarNodo Traslados, 2
            
                .MoveNext
            Loop
            
            Impuestos.appendChild Traslados
            IndentarNodo Impuestos, 1

            Nodo.appendChild Impuestos
        End With

    End If
    
    mi_recordsetCFD.Close
    Set mi_recordsetCFD = Nothing
End Sub

' Crea nuevos nodos y les asigna el Namespace http://www.sat.gob.mx/cfd/2,
' esto evita que en cada nodo que creemos nos aparezca un atributo xmlns vacio.

Private Function CrearNodo(ByVal Nombre As String) As MSXML2.IXMLDOMNode
    Set CrearNodo = m_xmlDOM.createNode(1, Nombre, vValidacionSAT1)
End Function

' Formatea el aspecto de los nodos para que sea mas comoda su lectura.

Private Sub IndentarNodo(Nodo As MSXML2.IXMLDOMElement, ByVal Nivel As Long)
    Nodo.appendChild m_xmlDOM.createTextNode(vbNewLine & String(Nivel, vbTab))
End Sub

'Public Function FormatearSerieCert(ByVal Serie As String) As String
'    Dim Resultado As String
'    Dim I As Integer
'
'    For I = 2 To Len(Serie) Step 2
'        Resultado = Resultado & Mid(Serie, I, 1)
'    Next
'
'    FormatearSerieCert = Resultado
'End Function

Private Sub SellarCFD(NodoComprobante As MSXML2.IXMLDOMElement, _
                      pEmpresaId As Long, _
                      pDocumentoId As Long, _
                      pCertificado As String, _
                      pLlave As String, _
                      pClave As String, _
                      pArchivoXSLT As String)

    Dim CkCert          As New ChilkatCert

    Dim vSello          As String

    Dim vCadenaOriginal As String

    CkCert.LoadFromFile pCertificado
    NodoComprobante.setAttribute "noCertificado", ExtraerNumCertificado(CkCert.SerialNumber)
    NodoComprobante.setAttribute "certificado", Replace(Replace(CkCert.GetEncoded(), Chr(10), ""), Chr(13), "")
    vSello = GenerarSello(pLlave, pClave, pArchivoXSLT)
    NodoComprobante.setAttribute "sello", Replace(Replace(vSello, Chr(10), ""), Chr(13), "")
    vCadenaOriginal = GenerarCadenaOriginal(pLlave, pClave, pArchivoXSLT)
    
    'Actualiza el noCertificado, certificado y sello en la tabla TCfds
        
    Set mi_comando = New ADODB.Command
    Query = "Execute ActualizarCertificadoCfd "
    Query = Query & "" & pEmpresaId & ","
    Query = Query & "" & pDocumentoId & ","
    Query = Query & "'" & ExtraerNumCertificado(CkCert.SerialNumber) & "',"
    Query = Query & "'" & CkCert.GetEncoded() & "',"
    Query = Query & "'" & vSello & "',"
    Query = Query & "'" & vCadenaOriginal & "'"
    
    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_ConexionCFD, mi_comando, registro, False)
    
End Sub

Private Function GenerarSello(pLlave As String, _
                              pClave As String, _
                              pArchivoXSLT As String) As String

    Dim pkey    As New privateKey

    Dim success As Long

    Dim pkeyXml As String

    Dim rsa     As New ChilkatRsa

    pkey.LoadPkcs8EncryptedFile pLlave, pClave
    
    pkeyXml = pkey.GetXml()

    success = rsa.UnlockComponent(CK_KEY) 'Aplica la llave de activacion de Chilkat para que no caduque

    If (success <> 1) Then
        Debug.Print rsa.LastErrorText & vbCrLf

        Exit Function

    End If

    success = rsa.ImportPrivateKey(pkeyXml)

    If (success <> 1) Then
        Debug.Print rsa.LastErrorText & vbCrLf

        Exit Function

    End If

    rsa.Charset = "utf-8"
    rsa.EncodingMode = "base64"
    rsa.LittleEndian = 0

    Dim base64Sig As String

    base64Sig = rsa.SignStringENC(GetCadenaOriginal(m_xmlDOM, pArchivoXSLT), TipoHash)

    GenerarSello = base64Sig

End Function

Private Function GetCadenaOriginal(xmlCFD As MSXML2.DOMDocument60, _
                                   pArchivoXSLT As String) As String

    Dim xslt    As New MSXML2.XSLTemplate60

    Dim xslDoc  As New MSXML2.FreeThreadedDOMDocument60

    Dim xmlDoc  As New MSXML2.DOMDocument60

    Dim xslProc As IXSLProcessor

    xslDoc.async = False
    xslDoc.Load pArchivoXSLT

    If (xslDoc.parseError.errorCode <> 0) Then

        Dim myErr

        Set myErr = xslDoc.parseError
        MsgBox "Error en la hoja de estilo: " & myErr.reason
    Else
        xslDoc.setProperty "ResolveExternals", True
        Set xslt.stylesheet = xslDoc
        xmlDoc.async = False
        xmlDoc.LoadXml xmlCFD.XML

        If (xmlDoc.parseError.errorCode <> 0) Then
            Set myErr = xmlDoc.parseError
            MsgBox "Error en el documento XML: " & myErr.reason
        Else
            Set xslProc = xslt.createProcessor()
            xslProc.input = xmlDoc
            xslProc.Transform
            GetCadenaOriginal = xslProc.output
        End If
    End If

End Function

Private Function GenerarCadenaOriginal(pLlave As String, _
                                       pClave As String, _
                                       pArchivoXSLT As String) As String

    Dim pkey    As New privateKey

    Dim success As Long

    Dim pkeyXml As String

    Dim rsa     As New ChilkatRsa

    pkey.LoadPkcs8EncryptedFile pLlave, pClave
    
    pkeyXml = pkey.GetXml()

    success = rsa.UnlockComponent(CK_KEY) 'Aplica la llave de activacion de Chilkat para que no caduque

    If (success <> 1) Then
        Debug.Print rsa.LastErrorText & vbCrLf

        Exit Function

    End If

    success = rsa.ImportPrivateKey(pkeyXml)

    If (success <> 1) Then
        Debug.Print rsa.LastErrorText & vbCrLf

        Exit Function

    End If

    rsa.Charset = "utf-8"
    rsa.EncodingMode = "base64"
    rsa.LittleEndian = 0

    Dim base64Sig As String

    base64Sig = GetCadenaOriginal(m_xmlDOM, pArchivoXSLT)

    GenerarCadenaOriginal = base64Sig

End Function

Private Function ChecaDato(dato As String) As Boolean

    If Len(Trim(dato)) <= 0 Or Trim(dato) = "" Or Trim(dato) = 0 Or Trim(dato) = "." Then
        ChecaDato = False
    Else
        ChecaDato = True
    End If

End Function

Public Function ReemplazarCaracteres(ByVal pCadena As String) As String
    pCadena = Replace(pCadena, "&", "&amp;")
    pCadena = Replace(pCadena, """", "&quot;")
    pCadena = Replace(pCadena, "<", "&lt;")
    pCadena = Replace(pCadena, ">", "&gt;")
    pCadena = Replace(pCadena, "'", "&apos;")
    
    ReemplazarCaracteres = pCadena
End Function

Public Sub GenerarReporteSAT(pEmpresaId As Integer, _
                             pAnoId As Integer, _
                             pMesId As Integer, _
                             pUsuario As String, _
                             pNombreMes As String, _
                             pTipoReporte As String, _
                             pGerenteIdAutorizacion As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim mi_ConexionEmision     As ADODB.Connection

    Dim mi_recordsetEmision    As ADODB.Recordset

    Dim vRFCEmisor             As String

    Dim vRutaDestReporteSAT    As String

    Dim vArchivoDestReporteSAT As String

    Dim vArchivoDest           As String
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_ConexionEmision, Error)

    'Obtiene el RFC del emisor y la ruta destino para el reporte mensual SAT
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarRutaReportesSAT " & pEmpresaId, mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    If Not mi_recordsetEmision.EOF Then
        vRFCEmisor = Replace(Replace(Replace(ReemplazarCaracteres(Trim(mi_recordsetEmision.Fields("RFC"))), "-", ""), " ", ""), "_", "")
        vRutaDestReporteSAT = mi_recordsetEmision.Fields("RutaReporteSAT")
    Else
        MsgBox "No se posible Generar el reporte mensual, debido a que falta el R.F.C. del emisor." & Chr(10) & Chr(10) & "Tiene que capturar el R.F.C. en el módulo - Datos de la Empresa", Box_Error, "Verificando R.F.C. del emisor"

        Exit Sub

    End If
                        
    'Especifica el nombre para el archivo TXT
               
    vArchivoDest = "1"

    If Len(Trim(vRFCEmisor)) > 0 Then
        vArchivoDest = vArchivoDest & Trim(vRFCEmisor)
    End If

    If Len(Trim(pMesId)) > 0 Then
        vArchivoDest = vArchivoDest & Format(Trim(pMesId), "00")
    End If

    If Len(Trim(pAnoId)) > 0 Then
        vArchivoDest = vArchivoDest & Trim(pAnoId)
    End If
    
    vArchivoDestReporteSAT = vArchivoDest & ".txt"
    
    'Crea las carpetas destino

    vRutaDestReporteSAT = vRutaDestReporteSAT & "\" & pAnoId
    CrearDirectorio vRutaDestReporteSAT
    
    'Genera el archivo txt con los cfds del periodo seleccionado
    
    CrearTXT vRutaDestReporteSAT, vArchivoDestReporteSAT, pEmpresaId, pAnoId, pMesId
    
    'Actualiza el campo ReporteSAT de la tabla TFacturas, esto es para indicar que CFDs han sido incluidos en el reporte mensual
    
    Query = "Execute ActualizarCampoReporteSAT "
    Query = Query & "" & pEmpresaId & ","
    Query = Query & "" & pAnoId & ","
    Query = Query & "" & pMesId & ","
    Query = Query & "'S'"
                        
    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
    
    'Crea un registro en la tabla "TReportesSat", es una bitacora de reportes generados
               
    Query = "Execute AgregarReporteSAT "
    Query = Query & pEmpresaId & ","
    Query = Query & "" & pAnoId & ","
    Query = Query & "" & pMesId & ","
    Query = Query & "'" & vRutaDestReporteSAT & "',"
    Query = Query & "'" & vArchivoDestReporteSAT & "',"
    Query = Query & "'" & pUsuario & "',"
    Query = Query & "'" & pTipoReporte & "',"
    Query = Query & "" & pGerenteIdAutorizacion & ""
    
    registro = 0
    Call usersesion.InsertarDatos(Query, mi_ConexionEmision, mi_comando, registro, False)
    
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
  
    mi_ConexionEmision.Close
    Set mi_ConexionEmision = Nothing
      
    If registro > 0 Then
        MsgBox "Se ha generado el reporte mensual " & IIf(pTipoReporte = "C", "Complementario", "Normal") & " correspondiente a " & pNombreMes & " " & pAnoId, vbInformation + vbOKOnly
    End If
    
    'Abre la carpeta en donde se almacenan los archivos TXT
    
    Shell "explorer " & vRutaDestReporteSAT, vbMinimizedNoFocus

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Generación del reporte mensual SAT"
    Err.Clear
    
    If mi_ConexionEmision.State = 1 Then
        mi_ConexionEmision.Close
        Set mi_ConexionEmision = Nothing
    End If

End Sub

Private Sub CrearTXT(pRutaDestReporteSAT As String, _
                     pArchivoDestReporteSAT As String, _
                     pEmpresaId As Integer, _
                     pAnoId As Integer, _
                     pMesId As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim mi_ConexionEmision  As ADODB.Connection

    Dim mi_recordsetEmision As ADODB.Recordset
    
    Dim oSys                As Scripting.FileSystemObject

    Dim otext               As Scripting.TextStream

    Dim vArchivoTXT         As String

    Dim vcfd                As String
    
    'Agrega una \ al final de la ruta en caso de no tenerla

    pRutaDestReporteSAT = IIf(Right(pRutaDestReporteSAT, 1) = "\", pRutaDestReporteSAT, pRutaDestReporteSAT & "\")
    vArchivoTXT = pRutaDestReporteSAT & pArchivoDestReporteSAT
    
    'Establece la conexion con la base de datos

    Error = False
    Call usersesion.conecta(mi_ConexionEmision, Error)
    
    'Agrega cada uno de los cfds a reportar al SAT en archivo TXT
    
    Set oSys = CreateObject("Scripting.FileSystemObject")
    Set otext = oSys.CreateTextFile(vArchivoTXT, True)
    
    Set mi_recordsetEmision = New ADODB.Recordset
    Call usersesion.Consulta("Execute CFDsReporteSAT " & pEmpresaId & "," & pAnoId & "," & pMesId, mi_ConexionEmision, mi_recordsetEmision, False, False)
                       
    Do While Not mi_recordsetEmision.EOF
        vcfd = Chr(124)
        vcfd = vcfd & Replace(Replace(Replace(Replace(Trim(mi_recordsetEmision.Fields("RFCCliente")), "-", ""), " ", ""), "_", ""), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("Serie")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("Folio")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("AnoAprobacion")), Chr(124), "") & Replace(Trim(mi_recordsetEmision.Fields("NoAprobacion")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Format(mi_recordsetEmision.Fields("Fecha"), "dd/mm/yyyy hh:mm:ss"), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Format(mi_recordsetEmision.Fields("Total"), "#########0.00"), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Format(mi_recordsetEmision.Fields("Iva"), "#########0.00"), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("EstadoComprobante")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("EfectoComprobante")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("Pedimento")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("FechaPedimento")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        vcfd = vcfd & Replace(Trim(mi_recordsetEmision.Fields("Aduana")), Chr(124), "")
        vcfd = vcfd & Chr(124)
        
        otext.WriteLine vcfd
        
        mi_recordsetEmision.MoveNext
    Loop
    
    otext.Close
    
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
    
    If mi_ConexionEmision.State = 1 Then
        mi_ConexionEmision.Close
        Set mi_ConexionEmision = Nothing
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Generación de TXT"
    Err.Clear
    
    If mi_ConexionEmision.State = 1 Then
        mi_ConexionEmision.Close
        Set mi_ConexionEmision = Nothing
    End If

End Sub

Public Sub GenerarPolizaModelo(pEmpresaId As Integer, pFecha As Date, pUsuario As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim mi_conexionPoliza        As ADODB.Connection

    Dim mi_recordsetPoliza       As ADODB.Recordset

    Dim vRutaDestPolizaModelo    As String

    Dim vArchivoDestPolizaModelo As String

    Dim vArchivoDest             As String

    Dim vmeses
    
    vmeses = Array("Ene", "Feb", "Mar", "Abr", "May", "Jun", "Jul", "Ago", "Sep", "Oct", "Nov", "Dic")

    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexionPoliza, Error)

    'Obtiene la ruta destino para la poliza modelo
    
    Set mi_recordsetPoliza = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarRutaPolizaModelo " & pEmpresaId, mi_conexionPoliza, mi_recordsetPoliza, False, False)
                       
    If Not mi_recordsetPoliza.EOF Then
        vRutaDestPolizaModelo = mi_recordsetPoliza.Fields("RutaPolizaModelo")
    Else
        'Verifica la existencia de la carpeta en donde se almacenaran las polizas modelo
         
        If Buscar_Carpeta(vRutaDestPolizaModelo) = False Then
            vRutaDestPolizaModelo = App.path & "\CFDs\Polizas Modelo"
        End If
    End If
                        
    'Especifica el nombre para el archivo POL

    vArchivoDest = "Poliza Modelo "

    If Len(Trim(pFecha)) > 0 Then
        vArchivoDest = vArchivoDest & Format(Trim(Day(pFecha)), "00")
        vArchivoDest = vArchivoDest & "-"
        vArchivoDest = vArchivoDest & Format(Trim(Month(pFecha)), "00")
        vArchivoDest = vArchivoDest & "-"
        vArchivoDest = vArchivoDest & Format(Trim(year(pFecha)), "0000")
    End If

    vArchivoDestPolizaModelo = vArchivoDest & ".pol"

    'Crea las carpetas destino

    vRutaDestPolizaModelo = vRutaDestPolizaModelo & "\" & Format(Trim(year(pFecha)), "0000") & "\" & vmeses(Month(pFecha) - 1)
    CrearDirectorio vRutaDestPolizaModelo
    
    'Genera el archivo pol con los cfds de la fecha seleccionada
    'NOTA QUITAR LINEA TEMPORAL EN ESTOS SP: ListadoPolizasModelo, ActualizarCampoPolizaModelo
    
    CrearPOL vRutaDestPolizaModelo, vArchivoDestPolizaModelo, pEmpresaId, pFecha
    
    'Actualiza el campo PolizaModelo de la tabla TFacturas, esto es para indicar que CFDs han sido incluidos en la poliza modelo
    
    Query = "Execute ActualizarCampoPolizaModelo "
    Query = Query & "" & pEmpresaId & ","
    Query = Query & "'" & Format(pFecha, "yyyymmdd") & "'"
                        
    registro = 0
    Call usersesion.ActualizarDatos(Query, mi_conexionPoliza, mi_comando, registro, False)
    
    'Crea un registro en la tabla "TPolizasModelo", es una bitacora de polizas generadas
               
    Query = "Execute AgregarPolizaModelo "
    Query = Query & pEmpresaId & ","
    Query = Query & "'" & Format(pFecha, "yyyymmdd") & "',"
    Query = Query & "'" & vArchivoDestPolizaModelo & "',"
    Query = Query & "'" & pUsuario & "'"
    
    registro = 0
    Call usersesion.InsertarDatos(Query, mi_conexionPoliza, mi_comando, registro, False)
    
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
  
    mi_conexionPoliza.Close
    Set mi_conexionPoliza = Nothing
      
    If registro > 0 Then
        MsgBox "Se ha generado la poliza modelo correspondiente del día " & Format(pFecha, "dd/mm/yyyy"), vbInformation + vbOKOnly
    End If
    
    'Abre la carpeta en donde se almacenan los archivos POL
    
    Shell "explorer " & vRutaDestPolizaModelo, vbMinimizedNoFocus

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Generación de la poliza modelo"
    Err.Clear
    
    If mi_conexionPoliza.State = 1 Then
        mi_conexionPoliza.Close
        Set mi_conexionPoliza = Nothing
    End If

End Sub

Private Sub CrearPOL(pRutaDestPolizaModelo As String, _
                     pArchivoDestPolizaModelo As String, _
                     pEmpresaId As Integer, _
                     pFecha As Date)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim mi_ConexionPolizaModelo  As ADODB.Connection

    Dim mi_recordsetPolizaModelo As ADODB.Recordset

    Dim Poliza                   As MSXML2.IXMLDOMNode
    
    Dim vArchivoPOL              As String
    
    'Agrega una \ al final de la ruta en caso de no tenerla

    pRutaDestPolizaModelo = IIf(Right(pRutaDestPolizaModelo, 1) = "\", pRutaDestPolizaModelo, pRutaDestPolizaModelo & "\")
    vArchivoPOL = pRutaDestPolizaModelo & pArchivoDestPolizaModelo
    
    'Establece la conexion con la base de datos

    Error = False
    Call usersesion.conecta(mi_ConexionPolizaModelo, Error)
    
    ' Inicializamos la variable para que contenga el DOM del CFD
    
    Set m_xmlDOMPoliza = CrearDOMPoliza()
    
    ' Creamos el nodo raiz "DATAPACKET"
    
    Set Poliza = CrearNodoDATAPACKET()
    m_xmlDOMPoliza.appendChild Poliza
    
    CrearNodoMETADATA Poliza

    CrearNodoROWDATA Poliza, pEmpresaId, pFecha, mi_ConexionPolizaModelo

    m_xmlDOMPoliza.Save vArchivoPOL
    
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
    
    If mi_ConexionPolizaModelo.State = 1 Then
        mi_ConexionPolizaModelo.Close
        Set mi_ConexionPolizaModelo = Nothing
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Generación de POL"
    Err.Clear
    
    If mi_ConexionPolizaModelo.State = 1 Then
        mi_ConexionPolizaModelo.Close
        Set mi_ConexionPolizaModelo = Nothing
    End If

End Sub

Private Function CrearDOMPoliza() As MSXML2.DOMDocument60

    Dim oDOM As New MSXML2.DOMDocument60

    oDOM.async = False
    oDOM.validateOnParse = False
    oDOM.resolveExternals = False

    Dim Nodo As MSXML2.IXMLDOMNode
    
    'Set Nodo = oDOM.createProcessingInstruction("xml", "version=""1.0"" standalone=""yes""")
    Set Nodo = oDOM.createProcessingInstruction("xml", "version=""1.0"" encoding=""utf-8"" standalone=""yes""")
     
    oDOM.appendChild Nodo
    Set Nodo = Nothing

    Set CrearDOMPoliza = oDOM
End Function

Private Function CrearNodoDATAPACKET() As MSXML2.IXMLDOMNode

    Dim Poliza As MSXML2.IXMLDOMNode

    Set Poliza = m_xmlDOMPoliza.createElement("DATAPACKET")
    CrearAtributosDATAPACKET Poliza
    Set CrearNodoDATAPACKET = Poliza
End Function

Private Sub CrearAtributosDATAPACKET(Nodo As MSXML2.IXMLDOMElement)
    Nodo.setAttribute "Version", "2.0"
End Sub

Private Function CrearNodoPoliza(ByVal Nombre As String) As MSXML2.IXMLDOMNode
    Set CrearNodoPoliza = m_xmlDOMPoliza.createNode(1, Nombre, "")
End Function

Private Sub CrearNodoMETADATA(Nodo As MSXML2.IXMLDOMNode)

    Dim METADATA As MSXML2.IXMLDOMElement

    Dim Fields   As MSXML2.IXMLDOMElement

    Dim FIELD    As MSXML2.IXMLDOMElement

    Dim PARAMS   As MSXML2.IXMLDOMElement
    
    Set METADATA = CrearNodoPoliza("METADATA")
            
    Set Fields = CrearNodoPoliza("FIELDS")
    METADATA.appendChild Fields
    
    Set PARAMS = CrearNodoPoliza("PARAMS")
    METADATA.appendChild PARAMS
    
    '*******************************************************************************************************
    
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "VersionCOI"
    FIELD.setAttribute "fieldtype", "i2"
    Fields.appendChild FIELD
  
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "TipoPoliz"
    FIELD.setAttribute "fieldtype", "string"
    FIELD.setAttribute "WIDTH", "2"
    Fields.appendChild FIELD
  
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "DiaPoliz"
    FIELD.setAttribute "fieldtype", "string"
    FIELD.setAttribute "WIDTH", "2"
    Fields.appendChild FIELD
  
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "ConcepPoliz"
    FIELD.setAttribute "fieldtype", "string"
    FIELD.setAttribute "WIDTH", "120"
    Fields.appendChild FIELD
  
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "Partidas"
    FIELD.setAttribute "fieldtype", "nested"
    Fields.appendChild FIELD
  
    '*******************************************************************************************************
            
    Set Fields = CrearNodoPoliza("FIELDS")
    FIELD.appendChild Fields
            
    Set PARAMS = CrearNodoPoliza("PARAMS")
    FIELD.appendChild PARAMS
            
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "Cuenta"
    FIELD.setAttribute "fieldtype", "string"
    FIELD.setAttribute "WIDTH", "21"
    Fields.appendChild FIELD
            
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "Depto"
    FIELD.setAttribute "fieldtype", "i4"
    Fields.appendChild FIELD
            
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "ConceptoPol"
    FIELD.setAttribute "fieldtype", "string"
    FIELD.setAttribute "WIDTH", "120"
    Fields.appendChild FIELD
            
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "Monto"
    FIELD.setAttribute "fieldtype", "r8"
    Fields.appendChild FIELD
            
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "TipoCambio"
    FIELD.setAttribute "fieldtype", "r8"
    Fields.appendChild FIELD
            
    Set FIELD = CrearNodoPoliza("FIELD")
    FIELD.setAttribute "attrname", "DebeHaber"
    FIELD.setAttribute "fieldtype", "string"
    FIELD.setAttribute "WIDTH", "1"
    Fields.appendChild FIELD
            
    '*******************************************************************************************************
            
    Nodo.appendChild METADATA
End Sub

Private Sub CrearNodoROWDATA(Nodo As MSXML2.IXMLDOMNode, _
                             pEmpresaId As Integer, _
                             pFecha As Date, _
                             mi_ConexionPolizaModelo As ADODB.Connection)

    Dim ROWDATA            As MSXML2.IXMLDOMElement

    Dim ROW                As MSXML2.IXMLDOMElement

    Dim Partidas           As MSXML2.IXMLDOMElement

    Dim ROWPartidas        As MSXML2.IXMLDOMElement

    Dim mi_recordsetPoliza As ADODB.Recordset
    
    Dim vCtaContIVA

    Dim vCtaContVentas

    Dim vCtaContDevoluciones

    Dim vConceptoPartida As String
    
    Set ROWDATA = CrearNodoPoliza("ROWDATA")
    
    '*******************************************************************************************************

    Set ROW = CrearNodoPoliza("ROW")
    ROW.setAttribute "VersionCOI", "50"
    ROW.setAttribute "TipoPoliz", "Dr"
    ROW.setAttribute "DiaPoliz", "30"
    ROW.setAttribute "ConcepPoliz", "REGISTRO DE LAS VENTAS DEL DIA " & Format(pFecha, "dd/mm/yyyy")
    ROWDATA.appendChild ROW
    
    '*******************************************************************************************************
    'Obtiene las cuenta contables que utiliza ASPEL COI
    
    Set mi_recordsetPoliza = New ADODB.Recordset
    Call usersesion.Consulta("Execute CuentasContablesPolizaModelo " & pEmpresaId, mi_ConexionPolizaModelo, mi_recordsetPoliza, False, False)
    
    Do While Not mi_recordsetPoliza.EOF

        If mi_recordsetPoliza.Fields("CuentaContableId") = 1 Then
            vCtaContIVA = Replace(Trim(mi_recordsetPoliza.Fields("CuentaContable")), "-", "") & "0000000002"
        ElseIf mi_recordsetPoliza.Fields("CuentaContableId") = 2 Then
            vCtaContVentas = Replace(Trim(mi_recordsetPoliza.Fields("CuentaContable")), "-", "") & "0000000002"
        ElseIf mi_recordsetPoliza.Fields("CuentaContableId") = 3 Then
            vCtaContDevoluciones = Replace(Trim(mi_recordsetPoliza.Fields("CuentaContable")), "-", "") & "0000000002"
        End If
        
        mi_recordsetPoliza.MoveNext
    Loop
    
    '*******************************************************************************************************
    'Genera las partidas de la poliza modelo
    
    Set Partidas = CrearNodoPoliza("Partidas")
    ROW.appendChild Partidas
    
    Call usersesion.Consulta("Execute CfdsPartidasPolizaModelo " & pEmpresaId & ",'" & Format(pFecha, "yyyymmdd") & "'", mi_ConexionPolizaModelo, mi_recordsetPoliza, False, False)
                       
    Do While Not mi_recordsetPoliza.EOF
        
        vConceptoPartida = Left(mi_recordsetPoliza.Fields("NumDocumento") & " (" & Format(mi_recordsetPoliza.Fields("Fecha"), "yyyy-mm-ddThh:mm:ss") & ") " & mi_recordsetPoliza.Fields("RazSocial"), 117)
        
        '**************************************************************************************
        
        Set ROWPartidas = CrearNodoPoliza("ROWPartidas")

        If mi_recordsetPoliza.Fields("TipoDocumento") = "FC" Then
            'Clientes
            
            ROWPartidas.setAttribute "Cuenta", Replace(Trim(mi_recordsetPoliza.Fields("CuentaContableCliente")), "-", "") & "0000000003"
            ROWPartidas.setAttribute "Depto", "0"
            ROWPartidas.setAttribute "ConceptoPol", "FC " & vConceptoPartida
            ROWPartidas.setAttribute "Monto", mi_recordsetPoliza.Fields("Total")
        ElseIf mi_recordsetPoliza.Fields("TipoDocumento") = "NC" Then
            'Devoluciones
            
            ROWPartidas.setAttribute "Cuenta", vCtaContDevoluciones
            ROWPartidas.setAttribute "Depto", "0"
            ROWPartidas.setAttribute "ConceptoPol", "NC " & vConceptoPartida
            ROWPartidas.setAttribute "Monto", mi_recordsetPoliza.Fields("SubTotal")
        End If

        ROWPartidas.setAttribute "TipoCambio", "1"
        ROWPartidas.setAttribute "DebeHaber", "D"
        Partidas.appendChild ROWPartidas
        
        '**************************************************************************************
        
        Set ROWPartidas = CrearNodoPoliza("ROWPartidas")
        ROWPartidas.setAttribute "Cuenta", vCtaContIVA
        ROWPartidas.setAttribute "Depto", "0"

        If mi_recordsetPoliza.Fields("TipoDocumento") = "FC" Then
            'IVA por pagar
            
            ROWPartidas.setAttribute "ConceptoPol", "FC " & vConceptoPartida
        ElseIf mi_recordsetPoliza.Fields("TipoDocumento") = "NC" Then
            'IVA por pagar pero en negativo
            
            ROWPartidas.setAttribute "ConceptoPol", "NC " & vConceptoPartida
        End If

        ROWPartidas.setAttribute "Monto", mi_recordsetPoliza.Fields("Iva")
        ROWPartidas.setAttribute "TipoCambio", "1"
        ROWPartidas.setAttribute "DebeHaber", "H"
        Partidas.appendChild ROWPartidas
        
        '**************************************************************************************
        
        Set ROWPartidas = CrearNodoPoliza("ROWPartidas")

        If mi_recordsetPoliza.Fields("TipoDocumento") = "FC" Then
            'Ventas
            
            ROWPartidas.setAttribute "Cuenta", vCtaContVentas
            ROWPartidas.setAttribute "Depto", "0"
            ROWPartidas.setAttribute "ConceptoPol", "FC " & vConceptoPartida
            ROWPartidas.setAttribute "Monto", mi_recordsetPoliza.Fields("SubTotal")
        ElseIf mi_recordsetPoliza.Fields("TipoDocumento") = "NC" Then
            'Clientes
            
            ROWPartidas.setAttribute "Cuenta", Replace(Trim(mi_recordsetPoliza.Fields("CuentaContableCliente")), "-", "") & "0000000003"
            ROWPartidas.setAttribute "Depto", "0"
            ROWPartidas.setAttribute "ConceptoPol", "NC " & vConceptoPartida
            ROWPartidas.setAttribute "Monto", mi_recordsetPoliza.Fields("Total")
        End If

        ROWPartidas.setAttribute "TipoCambio", "1"
        ROWPartidas.setAttribute "DebeHaber", "H"
        Partidas.appendChild ROWPartidas
        
        '**************************************************************************************

        mi_recordsetPoliza.MoveNext
    Loop
    
    mi_recordsetPoliza.Close
    Set mi_recordsetPoliza = Nothing
    
    '*******************************************************************************************************
            
    Nodo.appendChild ROWDATA
End Sub
