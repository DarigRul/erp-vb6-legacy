Attribute VB_Name = "Varios"
Option Explicit

'Variables de Accesso a Base y Archivos LBGG 16/02/2011
Public vCtlServidor               As String

Public vCtlBase                   As String

Public vCtlUsuario                As String

Public vCtlPassword               As String

Public vCtlPuerto                 As String

Public vCtlAccess                 As String

Public vCtlImagenes               As String

Public vCtlIntentos               As Integer

Public vsTipoCotizacion           As String

Public vCtlTipoAyudaVisual        As String

Public Path_BD                    As String 'ist10909

Public Path_BD_Reportes           As String 'ist10909

Public Path_BD_Depurado           As String 'ist10909

Public Usar_Local                 As Boolean

Public Cad_imagenes               As String '201009

Public Cad_Conexion_DB            As String  'ist210909

Public Cad_Conexion_DB_Rpt        As String '21012010

Public Cad_Conexion_DB_Depuracion As String  'ist201009

Public usersesion                 As New Procesos 'ist011009

Public XSQL                       As String

'ist231009 - Se utiliza para Agregar, modificar o eliminar DSN
Private Declare Function SQLConfigDataSource _
                Lib "ODBCCP32.DLL" (ByVal hwndParent As Long, _
                                    ByVal fRequest As Long, _
                                    ByVal lpszDriver As String, _
                                    ByVal lpszAttributes As String) As Long

Public Const Box_Exclamacion = 48 + 0 + 4096    'vbExclamation + vbOKOnly + vbSystemModal

Public Const Box_Pregunta = 32 + 4 + 4096 + 256 'question + vbYesNo + vbSystemModal + segundo boton predeterminado

Public Const Box_Error = 16 + 0 + 4096          'vbCritical + vbOKOnly + vbSystemModal

Public Const Box_Informacion = 64 + 0 + 4096    'vbInformation + vbOKOnly + vbSystemModal

Public Const Box_Pregunta1 = 32 + 4 + 4096 + 0  'question + vbYesNo + vbSystemModal + primer boton predeterminado

'Constantes para indicar el color de fondo del combobox cuando se realiza una búsqueda
Public Const COLOR_NO_ENCONTRADO = &H8080FF       'Color cuando no se encontra coincidencia

Public Const COLOR_NORMAL = &HE0D3C5    'Color cuando hay coincidencia

'Configura el limite máximo de caracteres para un control combo
Public Declare Function SendMessage1 _
               Lib "user32" _
               Alias "SendMessageA" (ByVal hwnd As Long, _
                                     ByVal wMsg As Long, _
                                     ByVal wParam As Long, _
                                     lParam As Any) As Long

Public Const CB_LIMITTEXT = &H141

'Permite desplegar automaticamente la lista de un control combo
Public Declare Function SendMessage2 _
               Lib "user32" _
               Alias "SendMessageA" (ByVal hwnd As Long, _
                                     ByVal wMsg As Long, _
                                     ByVal wParam As Long, _
                                     ByVal lParam As Long) As Long

Public Const CB_visible = &H14F

'Permite ajustar el ancho de la lista desplegable en un combo

Private Declare Function SendMessage3 _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Long) As Long

Private Const CB_SETDROPPEDWIDTH = &H160

Public Const CompruebaError = True

Public TituloMensajeError As String

Public Const FocoGanado = &HC0FFFF

Public Const FocoPerdido = &HFFFFFF

Public Const FocoGanadoLetra = &H0

Public Const FocoPerdidoLetra = &H0

Public Const CampoActivo = &HFFFFFF

Public Const CampoInactivo = &HE0E0E0

Public Const CampoActivoLetra = &H0

Public Const CampoInactivoLetra = &H0

Public xQuery  As String

Public xQuery1 As String

Public xQuery2 As String

Public Enum TipoExtraccion 'Es para definir que elemento será extraido un Path

    Ruta = 1
    Archivo = 2
    Extension = 3

End Enum

Public Enum TipoMensaje 'Es para definir que mensaje aparecerá al sucitarse una determinada acccion

    msgExclamacion = Box_Exclamacion
    msgPregunta = Box_Pregunta
    msgError = Box_Error
    msgInformacion = Box_Informacion
    msgPregunta1 = Box_Pregunta1

End Enum

Public Enum TipoInformacion 'Es para definir que tipo de informacion extraerá del archivo .CER

    VigenciaDesde = 1
    VigenciaHasta = 2
    NumeroCertificado = 3
    SerieCertificado = 4

End Enum

Public oFactura             As cDoctoCFD

Public oObs                 As cObservaciones

Public oCapMod              As cCapturaModelo

Public oDatosAutorizacion   As cDatosAutorizacion

Public oDatosCatalogo       As cDatosCatalogo

Public oLstCotizacion       As cListado

Public oUsuario             As CUsuario

Public vTipoConcentrado     As String

Public oPago                As cPagos

Public oListado             As cListados

Public oLstSolicitudSastre  As cListados

Public vMenuSolicitudSastre As String

Public Sub LimiteTextoCombo(vCombo As ComboBox, vLimiteMaximo As Long)
    SendMessage1 vCombo.hwnd, CB_LIMITTEXT, vLimiteMaximo, 0&
End Sub

Public Sub DesplegarAutoCombo(vCombo As ComboBox, vAutomatico As Boolean)
    SendMessage2 vCombo.hwnd, CB_visible, vAutomatico, 0
End Sub

Public Sub EstablecerAnchoCombo(vCombo As ComboBox, vFormulario As Form)

    Dim K      As Integer, Escala As Byte
  
    ' Para guardar el item mas ancho del combo
    Dim MAXIMO As Long
  
    'Guarda la escala del form para luego reestablecerla
    Escala = vFormulario.ScaleMode
      
    'Cambia la escala
    vFormulario.ScaleMode = vbPixels
      
    'Recorre los elementos para obtener el mas ancho
    For K = 0 To vCombo.ListCount - 1
          
        If MAXIMO < vFormulario.TextWidth(vCombo.List(K)) Then
            MAXIMO = vFormulario.TextWidth(vCombo.List(K))
        End If
      
    Next
  
    'Aplica el cambio pasandole el hwnd del combo y el valor
    SendMessage3 vCombo.hwnd, CB_SETDROPPEDWIDTH, MAXIMO + 12, 0
    
    'Reestablece la escala del form
    vFormulario.ScaleMode = Escala
End Sub

Public Function ExtraerDelPath(pPath As String, _
                               pTipoExtraccion As TipoExtraccion) As String

    On Error GoTo EtiquetaError
     
    Dim ValorRet As String
     
    Select Case pTipoExtraccion

        Case 1 'Ruta y al final una \
            ValorRet = Left$(pPath, InStrRev(pPath, "\"))

        Case 2 'Nombre del Archivo junto con su extension
            ValorRet = Right$(pPath, Len(pPath) - InStrRev(pPath, "\"))

        Case 3 'Extension sin el punto
            ValorRet = Right$(pPath, Len(pPath) - InStrRev(pPath, "."))

        Case Else
            ValorRet = ""
    End Select
     
    ExtraerDelPath = ValorRet
    
    Exit Function

EtiquetaError:
    Err.Clear
    ExtraerDelPath = ""
End Function

Public Function SintaxisRuta(pRuta As String) As String

    On Error GoTo EtiquetaError
     
    If Right(pRuta, 1) <> "\" Then
        pRuta = pRuta & "\"
    End If
    
    SintaxisRuta = pRuta

    Exit Function

EtiquetaError:
    Err.Clear
    SintaxisRuta = ""
End Function

Public Function utiliza_DSN(tipo_DSN As Integer, _
                            param_controlador As String, _
                            param_host As String, _
                            param_descripcion As String, _
                            param_nom_dsn, _
                            param_base As String, _
                            Optional param_usuario As String = "", _
                            Optional param_clave As String = "") As Long

    Dim intRet        As Long

    Dim strAttributes As String

    On Error GoTo etiqueta_error

    'El valor del parametro tipo_DSN es:
    '1 = Agrega user data source
    '2 = Configura o edita user data source
    '3 = elimina user data source
    '4 = Agrega system data source
    '5 = configura o edita system data source
    '6 = elimina system data source

    strAttributes = "SERVER=" & param_host & Chr$(0)
    strAttributes = strAttributes & "DESCRIPTION=" & param_descripcion & Chr$(0)
    strAttributes = strAttributes & "DSN=" & param_nom_dsn & Chr$(0)
    strAttributes = strAttributes & "DATABASE=" & param_base & Chr$(0)
    'strAttributes = strAttributes & "DBQ=C:\base_De_Datos.mdb" & Chr$(0)
    'strAttributes = strAttributes & "UID=" & param_usuario & Chr$(0)
    'strAttributes = strAttributes & "PWD=" & param_clave & Chr$(0)

    intRet = SQLConfigDataSource(0&, tipo_DSN, param_controlador, strAttributes)
    utiliza_DSN = IIf(intRet = 1, True, False)

    Exit Function

etiqueta_error:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Administración DSN Altima"
    Err.Clear
    utiliza_DSN = False
End Function

Public Function calcular_porcentaje_barra(regs_actual, total_regs)

    On Error GoTo etiqueta_error
  
    '120 x 100 y divides entre 1000 y da como resultado el 12%
  
    calcular_porcentaje_barra = Redondea((regs_actual * 100) / total_regs)

    Exit Function

etiqueta_error:
    Err.Clear
    calcular_porcentaje_barra = 0
End Function

Public Function CalcularPorcentaje(pImporteACalcular, _
                                   pImporteTotal, _
                                   Optional pNumeroDecimales As Integer = 2)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    CalcularPorcentaje = Redondea((pImporteACalcular * 100) / pImporteTotal, pNumeroDecimales)

    Exit Function

EtiquetaError:
    Err.Clear
    CalcularPorcentaje = 0
End Function

Public Sub pausa(ByVal nsec As Integer)
    'Realiza una pausa de N segundos
  
    Dim T1 As Date, T2 As Date
    
    T1 = Second(Now)
    T2 = T1 + nsec

    Do
        DoEvents
    Loop While T2 > Second(Now)

End Sub

Public Function buscar_archivo(Archivo)

    On Error GoTo etiqueta_error
  
    Dim fs

    Set fs = CreateObject("Scripting.FileSystemObject")
  
    If fs.FileExists(Archivo) Then
        buscar_archivo = True
    Else
        buscar_archivo = False
    End If
  
    Exit Function

etiqueta_error:
    Err.Clear
    buscar_archivo = False
End Function

Public Function Buscar_Carpeta(carpeta)

    On Error GoTo etiqueta_error
  
    Dim fs

    Set fs = CreateObject("Scripting.FileSystemObject")
  
    If fs.FolderExists(carpeta) Then
        Buscar_Carpeta = True
    Else
        Buscar_Carpeta = False
    End If
  
    Exit Function

etiqueta_error:
    Err.Clear
    Buscar_Carpeta = False
End Function

'Public Function InsIntoStr(ByVal IntoStr As String, ByVal Values) As String
'    Dim i As Long, ChrX As String
'    On Error Resume Next
'    ChrX = Chr$(vbKeyBack) 'Spec char to act instead of % during manipulations
'    IntoStr = Replace(IntoStr, "%", ChrX)
'    If Not IsArray(Values) Then Values = Array(Values)
'    For i = LBound(Values) To UBound(Values)
'        IntoStr = Replace(IntoStr, ChrX & (i + 1), SafeStr(Values(i)))
'    Next i
'    InsIntoStr = Replace(IntoStr, ChrX, "%") 'replace back
'End Function

Public Function Twips2Cms(value As Long) As Single
    Twips2Cms = value / 567
End Function

Public Function Cms2Twips(value As Single) As Long
    Cms2Twips = value * 567
End Function

Public Sub SeleccionarTexto(mcontrol As Control)

    On Error Resume Next

    mcontrol.SelStart = 0
    mcontrol.SelLength = Len(mcontrol.Text)
End Sub

Public Function ClearNumeric(StrtoClear As Variant) As Double

    Dim clean             As String

    Dim i                 As Integer

    Dim AscX              As Integer

    Dim cleanX            As String

    Dim Pos               As Long

    Dim mDecimalSeparator As String

    mDecimalSeparator = "."

    If Not IsNull(StrtoClear) Then
        If IsNumeric(StrtoClear) Then
            ClearNumeric = CDbl(StrtoClear)

            Exit Function

        End If

        For i = 1 To Len(StrtoClear)
            AscX = Asc(Mid(StrtoClear, i, 1))

            If (AscX >= 48 And AscX <= 57) Or AscX = 46 Or AscX = 45 Then
                clean = clean & Mid(StrtoClear, i, 1)
            End If

        Next i

        Pos = InStr(1, clean, mDecimalSeparator, vbTextCompare)

        If Pos < Len(clean) And Pos > 0 Then
            cleanX = Mid(clean, 1, Pos)

            For i = Pos To Len(clean)
                AscX = Asc(Mid(clean, i, 1))

                If AscX <> 46 Then
                    cleanX = cleanX & Mid(clean, i, 1)
                End If

            Next i

        Else
            cleanX = clean
        End If

        If Mid(StrtoClear, 1, 1) = "-" Then
            ClearNumeric = IIf(Len(cleanX) > 1, "0" & cleanX, 0)
        Else
            ClearNumeric = IIf(Len(cleanX) <> 0, "0" & cleanX, 0)
        End If

    Else
        ClearNumeric = 0
    End If

End Function

Public Sub SoloNumeros(cajaTexto As TextBox, _
                       KeyAscii As Integer, _
                       Optional quitarMenos As Boolean = False, _
                       Optional quitarPunto As Boolean = True)

    Dim AsciiSeparadorDecimal As Integer

    Dim mDecimalSeparator     As String

    mDecimalSeparator = "."

    AsciiSeparadorDecimal = Asc(mDecimalSeparator)

    If KeyAscii = vbKeyBack Then Exit Sub
    If AsciiSeparadorDecimal = 44 And KeyAscii = 46 Then
        KeyAscii = 44
    End If

    If KeyAscii = AsciiSeparadorDecimal Then 'Separador Decimal
        If quitarPunto Then
            Replace cajaTexto, mDecimalSeparator, vbNullString
            KeyAscii = 0

            Exit Sub

        End If

        If InStr(1, cajaTexto, mDecimalSeparator, vbTextCompare) Then
            If cajaTexto.SelLength > 0 Then

                Exit Sub

            Else
                KeyAscii = 0
            End If

        Else

            If cajaTexto.SelStart = 0 Then
                If InStr(1, cajaTexto, "-", vbTextCompare) Then
                    KeyAscii = 0
                End If

            Else

                Exit Sub

            End If
        End If

    ElseIf KeyAscii = vbKeyInsert Then

        If quitarMenos Then
            Replace cajaTexto, "-", vbNullString
            KeyAscii = 0

            Exit Sub

        End If

        If cajaTexto.SelStart = 0 Then
            If InStr(1, cajaTexto, "-", vbTextCompare) Then
                If cajaTexto.SelLength > 0 Then

                    Exit Sub

                Else
                    KeyAscii = 0
                End If

            Else

                Exit Sub

            End If

        Else
            KeyAscii = 0
        End If

    ElseIf KeyAscii < vbKey0 Or KeyAscii > vbKey9 Then

        If KeyAscii = 13 Or KeyAscii = 27 Then   'para que se permita enter(13) y esc(27)
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Public Sub EstablecerFoco(mcontrol As Control)

    On Error Resume Next

    SeleccionarTexto mcontrol
    mcontrol.SetFocus

End Sub

Public Sub CrearDirectorio(pRuta As String)

    Dim vC           As Integer

    Dim vDirectorios As Variant

    Dim vruta        As String

    Dim vSub_Dir     As String

    Dim vEsRed       As String
    
    Dim fs, f

    Set fs = CreateObject("Scripting.FileSystemObject")

    Dim trampa As Boolean
    
    vEsRed = IIf(Left(Trim(pRuta), 2) = "\\", True, False)
    trampa = True
    vDirectorios = Split(pRuta, "\")

    If vEsRed Then
        vruta = "\\"
    End If
    
    For vC = LBound(vDirectorios) To UBound(vDirectorios)
        vSub_Dir = vDirectorios(vC)

        If (Len(Trim(vSub_Dir)) > 0) Or (vSub_Dir <> vbNullString) Then
            vruta = vruta & vSub_Dir & "\"

            If Right$(vSub_Dir, 1) <> ":" Then
                If vEsRed Then
                    If trampa = False And fs.FolderExists(vruta) = False Then
                        Set f = fs.CreateFolder(vruta)
                    Else
                        trampa = False
                    End If

                Else

                    If fs.FolderExists(vruta) = False Then
                        Set f = fs.CreateFolder(vruta)
                    End If
                End If
            End If
        End If

    Next

End Sub

Public Function FechaHoraActual() As String

    Dim usersesion   As New Procesos

    Dim mi_conexion  As ADODB.Connection

    Dim mi_recordset As ADODB.Recordset

    Dim vsQuery      As String

    Dim mi_comando   As Command

    Dim Error        As Boolean

    Dim vRegistro    As Integer
  
    Call usersesion.conecta(mi_conexion, Error)
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute FechaHoraActual ", mi_conexion, mi_recordset, False, False)
  
    FechaHoraActual = mi_recordset.Fields("Fecha")
  
End Function

Public Function Redondea(pvalor As Double, Optional pDecimales As Integer = 2) As Double

    If pvalor < 0 Then
        Redondea = Fix((pvalor * (10 ^ pDecimales)) - 0.5) / (10 ^ pDecimales)
    Else
        Redondea = Fix((pvalor * (10 ^ pDecimales)) + 0.5) / (10 ^ pDecimales)
    End If

End Function

Public Function ExisteArchivo(ByVal RutaArchivo As String) As Boolean

    On Error Resume Next

    ExisteArchivo = (GetAttr(RutaArchivo) And Not vbDirectory)
End Function

Public Sub TotalizaConsumos(psNoPedido As String)
  
    Dim usersesion   As New Procesos

    Dim mi_conexion  As ADODB.Connection

    Dim mi_recordset As ADODB.Recordset

    Dim vsQuery      As String

    Dim mi_comando   As Command

    Dim Error        As Boolean

    Dim registro     As Integer
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
  
    psNoPedido = Trim$(psNoPedido)
  
    vsQuery = "Exec ConsultaSurtido '" & psNoPedido & "'"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    If (mi_recordset.EOF And mi_recordset.BOF) Then
        mi_recordset.Close
        Set mi_recordset = Nothing
    
        vsQuery = "Exec EliminarTotalesDeConsumo '" & psNoPedido & "'"
        Call usersesion.EliminarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
    
        vsQuery = "Exec ConsultaTotalesDeConsumo '" & psNoPedido & "'"
        Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
    
        Do While Not mi_recordset.EOF
            vsQuery = "Exec AgregarTotalDeConsumo "
            vsQuery = vsQuery & mi_recordset.Fields("PedidoID") & ", "
            vsQuery = vsQuery & mi_recordset.Fields("ArticuloID") & ", "
            vsQuery = vsQuery & mi_recordset.Fields("Consumo") & ", "
            vsQuery = vsQuery & oUsuario.UsuarioId
      
            Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
      
            mi_recordset.MoveNext
        Loop

    End If
  
End Sub

Public Function HayImpresoraInstalada() As Boolean

    On Error Resume Next
    
    Dim Impresora As String
     
    Impresora = Printer.DeviceName
      
    If Err.Number Then
        HayImpresoraInstalada = False
    Else
        HayImpresoraInstalada = True
    End If
     
    On Error GoTo 0
    
End Function

Function Cuadro_Dialogo_Carpeta(Optional pTitulo As String, _
                                Optional pPath_Inicial As Variant) As String
  
    On Local Error GoTo EtiquetaError
      
    Dim objShell  As Object

    Dim objFolder As Object

    Dim o_Carpeta As Object
      
    ' Nuevo objeto Shell.Application
    Set objShell = CreateObject("Shell.Application")
      
    On Error Resume Next
    
    'Abre el cuadro de diálogo para seleccionar
    
    Set objFolder = objShell.BrowseForFolder(0, pTitulo, 0, pPath_Inicial)
      
    ' Devuelve solo el nombre de carpeta
    
    Set o_Carpeta = objFolder.Self
      
    ' Devuelve la ruta completa seleccionada en el diálogo
    
    Cuadro_Dialogo_Carpeta = o_Carpeta.path
    
    Set objShell = Nothing
  
    Exit Function

EtiquetaError:
    Err.Clear
    Cuadro_Dialogo_Carpeta = ""
End Function

Public Function QuitarCaracteres(pCadena As String, _
                                 Optional pCaracteresEliminar As String = "") As String

    Dim i       As Integer

    Dim vCadena As String

    On Local Error Resume Next
    
    vCadena = pCadena

    For i = 1 To Len(pCaracteresEliminar)
        vCadena = Replace(vCadena, Mid(pCaracteresEliminar, i, 1), "")
    Next i
    
    QuitarCaracteres = vCadena
End Function
