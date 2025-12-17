VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form DoctosProveedores 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Respaldo de CFDIs proveedores"
   ClientHeight    =   3285
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11040
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   3285
   ScaleWidth      =   11040
   StartUpPosition =   2  'CenterScreen
   Begin VB.FileListBox File1 
      Height          =   675
      Left            =   240
      TabIndex        =   12
      Top             =   2100
      Visible         =   0   'False
      Width           =   2115
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Iniciar Respaldo"
      Height          =   735
      Index           =   1
      Left            =   3773
      MouseIcon       =   "DoctosProveedores.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "DoctosProveedores.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   11
      Top             =   2340
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   1320
      Top             =   2460
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   11040
      DesignHeight    =   3285
   End
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   1935
      Left            =   180
      TabIndex        =   1
      Top             =   120
      Width           =   10695
      Begin VB.CommandButton Boton1 
         Height          =   300
         Index           =   2
         Left            =   10260
         Picture         =   "DoctosProveedores.frx":0FD4
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "SeleccionarCarpeta"
         Top             =   1320
         Width           =   300
      End
      Begin VB.CommandButton Boton1 
         Height          =   300
         Index           =   1
         Left            =   10260
         Picture         =   "DoctosProveedores.frx":135E
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "SeleccionarCarpeta"
         Top             =   840
         Width           =   300
      End
      Begin VB.CommandButton Boton1 
         Height          =   300
         Index           =   0
         Left            =   10260
         Picture         =   "DoctosProveedores.frx":16E8
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "SeleccionarCarpeta"
         Top             =   360
         Width           =   300
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   1
         Left            =   3000
         TabIndex        =   4
         Top             =   840
         Width           =   7185
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   0
         Left            =   3000
         TabIndex        =   3
         Top             =   360
         Width           =   7185
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   2
         Left            =   3000
         TabIndex        =   2
         Top             =   1320
         Width           =   7185
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   270
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "DoctosProveedores.frx":1A72
         TabIndex        =   5
         Top             =   360
         Width           =   3375
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   315
         Index           =   1
         Left            =   120
         OleObjectBlob   =   "DoctosProveedores.frx":1B10
         TabIndex        =   6
         Top             =   840
         Width           =   3375
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   270
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "DoctosProveedores.frx":1BB8
         TabIndex        =   7
         Top             =   1320
         Width           =   3375
      End
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   0
      Left            =   6413
      MouseIcon       =   "DoctosProveedores.frx":1C60
      MousePointer    =   99  'Custom
      Picture         =   "DoctosProveedores.frx":1F6A
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Cerrar la ventana"
      Top             =   2340
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   180
      OleObjectBlob   =   "DoctosProveedores.frx":2C34
      Top             =   2460
   End
   Begin MSComDlg.CommonDialog Imagen 
      Left            =   780
      Top             =   2460
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
End
Attribute VB_Name = "DoctosProveedores"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

'***************************************************************************************************************************
' Modulo ------------- : DoctosProveedores
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 26/03/2014
' Fechas Actualización :
' Proposito ---------- : Guarda los archivos XML y PDF que envías los proveedores, mueve los archivos de una carpeta
'                        contenedora hacia una carpeta de respaldo de documentos.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Stored Procedures :
'
'***************************************************************************************************************************

Dim usersesion         As New Procesos

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim xQuery             As String

Dim mi_comando         As Command

Dim Error              As Boolean

Dim registro           As Integer

Dim TituloMensajeError As String

Dim xConta             As Integer

Dim XEmpresaId         As Integer

Dim vRutaArchivo       As String

Dim vNombreArchivo     As String

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With
  
    T1(Index).Text = Trim(T1(Index).Text)
End Sub

'Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)
'    Select Case KeyAscii
'        Case 13 'realiza los saltos entre los text´s box´s
''            Select Case Index
''                Case 0
''                    Boton1(0).SetFocus
''            End Select
'        Case Else
'            KeyAscii = 0
'    End Select
'End Sub

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me

        Case 1 'Respaldo de archivos
            RespaldarArchivos
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub Boton1_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim sCarpeta As String
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 10", mi_conexion, mi_recordset, False, False)
    
    Select Case Index

        Case 0
            sCarpeta = Cuadro_Dialogo_Carpeta("Seleccione la carpeta contenedora de los documentos CFDIs de los proveedores", "")
            T1(0).Text = IIf(Len(Trim(sCarpeta)) > 0, sCarpeta, T1(0).Text)
            
            File1.path = IIf(Buscar_Carpeta(Trim(T1(0).Text)), Trim(T1(0).Text), App.path)
            File1.Pattern = "*.XML"

        Case 1
            sCarpeta = Cuadro_Dialogo_Carpeta("Seleccione una carpeta que servirá para respaldar los archivos .XML", "")
            T1(1).Text = IIf(Len(Trim(sCarpeta)) > 0, sCarpeta, T1(1).Text)

        Case 2
            sCarpeta = Cuadro_Dialogo_Carpeta("Seleccione una carpeta que servirá para respaldar los archivos .PDF", "")
            T1(2).Text = IIf(Len(Trim(sCarpeta)) > 0, sCarpeta, T1(2).Text)
    End Select
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    CargarInformacionInicial
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Cierra la conexion con la base de datos y quita la referencia en la memoria
  
    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set DoctosProveedores = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0
    vRutaArchivo = ""
    vNombreArchivo = ""
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    'Controles Principales
  
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
        T1(xConta).Locked = Activar
    Next

End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 9", mi_conexion, mi_recordset, False, False)
    T1(0).Text = IIf(Not mi_recordset.EOF, mi_recordset.Fields("Valor"), "")
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 7", mi_conexion, mi_recordset, False, False)
    T1(1).Text = IIf(Not mi_recordset.EOF, mi_recordset.Fields("Valor"), "")
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarConfiguracion 8", mi_conexion, mi_recordset, False, False)
    T1(2).Text = IIf(Not mi_recordset.EOF, mi_recordset.Fields("Valor"), "")
    
    File1.path = IIf(Buscar_Carpeta(Trim(T1(0).Text)), Trim(T1(0).Text), App.path)
    File1.Pattern = "*.XML"

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga Información Inicial"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub RespaldarArchivos()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Crea carpetas iniciales
    
    If Buscar_Carpeta(Trim(T1(0).Text)) = False Then
        CrearDirectorio Trim(T1(0).Text)
    End If

    If Buscar_Carpeta(Trim(T1(1).Text)) = False Then
        CrearDirectorio Trim(T1(1).Text)
    End If

    If Buscar_Carpeta(Trim(T1(2).Text)) = False Then
        CrearDirectorio Trim(T1(2).Text)
    End If
    
    xQuery = "Execute ActualizarConfiguracion "
    xQuery = xQuery & "9, "
    xQuery = xQuery & "'" & Trim(T1(0).Text) & "'"
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    xQuery = "Execute ActualizarConfiguracion "
    xQuery = xQuery & "7, "
    xQuery = xQuery & "'" & Trim(T1(1).Text) & "'"
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    xQuery = "Execute ActualizarConfiguracion "
    xQuery = xQuery & "8, "
    xQuery = xQuery & "'" & Trim(T1(2).Text) & "'"
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    File1.path = Trim(T1(0).Text)
    File1.Pattern = "*.XML"

    For xConta = 0 To File1.ListCount - 1
        CargarInfoXml Trim(T1(0).Text) & "\" & File1.List(xConta), Trim(T1(0).Text), File1.List(xConta)
    Next

    File1.Pattern = "*.XML"
    File1.Refresh
    
    If File1.ListCount > 0 Then
        Shell "explorer " & Trim(T1(0).Text), vbNormalFocus
        Shell "explorer " & Trim(T1(1).Text), vbNormalFocus
    End If
    
    File1.Pattern = "*.PDF"
    File1.Refresh

    If File1.ListCount > 0 Then
        Shell "explorer " & Trim(T1(0).Text), vbNormalFocus
        Shell "explorer " & Trim(T1(2).Text), vbNormalFocus
    End If

    MsgBox "Ha concluido el proceso de respaldo", Box_Informacion
    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Respaldo de archivos"
    Err.Clear
End Sub

Private Sub CargarInfoXml(pArchivo As String, _
                          pRutaArchivo As String, _
                          pNombreArchivo As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim xmlDocument As ChilkatXml

    Set xmlDocument = New ChilkatXml

    Dim sFecha       As String

    Dim vRutaDestXML As String

    Dim vRutaDestPDF As String
    
    If Not buscar_archivo(pArchivo) Then
        MsgBox "No se encuentra el archivo " & pNombreArchivo & " en la ruta: " & Chr(10) & Chr(10) & pRutaArchivo, Box_Exclamacion, "Verificación de existencia de archivo XML"

        Exit Sub

    End If
            
    If xmlDocument.LoadXmlFile(pArchivo) <> 1 Then
        MsgBox "No es cargar en memoria el archivo " & pNombreArchivo & " en la ruta: " & Chr(10) & Chr(10) & pRutaArchivo, Box_Error, "Al Cargar en memoria el archivo XML"

        Exit Sub

    End If
    
    sFecha = ObtenerFecha(xmlDocument)

    If sFecha <> "" Then
        vRutaDestXML = Trim(T1(1).Text) & "\" & Format(year(sFecha), "0000") & "\" & Format(sFecha, "mmm") & "\" & Format(Day(sFecha), "00")
        CrearDirectorio vRutaDestXML
        
        vRutaDestPDF = Trim(T1(2).Text) & "\" & Format(year(sFecha), "0000") & "\" & Format(sFecha, "mmm") & "\" & Format(Day(sFecha), "00")
        CrearDirectorio vRutaDestPDF
        
        If buscar_archivo(pRutaArchivo & "\" & Replace(pNombreArchivo, ".xml", ".xml")) Then
            FileCopy pRutaArchivo & "\" & Replace(pNombreArchivo, ".xml", ".xml"), vRutaDestXML & "\" & Replace(pNombreArchivo, ".xml", ".xml")
            
            If buscar_archivo(vRutaDestXML & "\" & Replace(pNombreArchivo, ".xml", ".xml")) Then
                Kill pRutaArchivo & "\" & Replace(pNombreArchivo, ".xml", ".xml")
            End If
        End If
        
        If buscar_archivo(pRutaArchivo & "\" & Replace(pNombreArchivo, ".xml", ".pdf")) Then
            FileCopy pRutaArchivo & "\" & Replace(pNombreArchivo, ".xml", ".pdf"), vRutaDestPDF & "\" & Replace(pNombreArchivo, ".xml", ".pdf")
            
            If buscar_archivo(vRutaDestPDF & "\" & Replace(pNombreArchivo, ".xml", ".pdf")) Then
                Kill pRutaArchivo & "\" & Replace(pNombreArchivo, ".xml", ".pdf")
            End If
        End If
    End If
    
    Set xmlDocument = Nothing

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cargando archivo .XML"
    Err.Clear
End Sub

Private Function ObtenerFecha(pxmlDocument As ChilkatXml) As String

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim xcont  As Long

    Dim sFecha As String
    
    pxmlDocument.GetRoot2

    For xcont = 0 To ((pxmlDocument.NumAttributes) - 1)

        Select Case LCase(pxmlDocument.GetAttributeName(xcont))

            Case "fecha": sFecha = pxmlDocument.GetAttributeValue(xcont): Exit For
        End Select

    Next
    
    sFecha = Replace(Left(sFecha, 10), "-", "")
    sFecha = Right(sFecha, 2) & "/" & Left(Right(sFecha, 4), 2) & "/" & Left(sFecha, 4)
    
    If IsDate(CDate(sFecha)) Then
        ObtenerFecha = Format(CDate(sFecha), "dd/mm/yyyy")
    Else
        ObtenerFecha = ""
    End If
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Obteniendo fecha del archivo .XML"
    Err.Clear
    ObtenerFecha = ""
End Function

