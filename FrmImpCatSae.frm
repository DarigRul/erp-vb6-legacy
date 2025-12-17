VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form FrmImpCatSae 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   9705
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   14370
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9705
   ScaleWidth      =   14370
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   " Selecciona el tipo de información a Importar "
      Height          =   1635
      Left            =   150
      TabIndex        =   8
      Top             =   840
      Width           =   3555
      Begin VB.OptionButton Option1 
         Caption         =   "Existencias Almacén 2"
         Height          =   195
         Index           =   2
         Left            =   720
         TabIndex        =   12
         Top             =   1260
         Width           =   2535
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Existencias Almacén 1"
         Height          =   195
         Index           =   1
         Left            =   720
         TabIndex        =   10
         Top             =   840
         Width           =   2535
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Cátalogo de Artículos"
         Height          =   195
         Index           =   0
         Left            =   720
         TabIndex        =   9
         Top             =   420
         Value           =   -1  'True
         Width           =   2535
      End
   End
   Begin MSDataGridLib.DataGrid DataGrid1 
      Bindings        =   "FrmImpCatSae.frx":0000
      Height          =   5835
      Left            =   120
      TabIndex        =   6
      Top             =   2700
      Width           =   10395
      _ExtentX        =   18336
      _ExtentY        =   10292
      _Version        =   393216
      AllowUpdate     =   0   'False
      AllowArrows     =   -1  'True
      HeadLines       =   1
      RowHeight       =   15
      BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ColumnCount     =   2
      BeginProperty Column00 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      BeginProperty Column01 
         DataField       =   ""
         Caption         =   ""
         BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
            Type            =   0
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
      EndProperty
      SplitCount      =   1
      BeginProperty Split0 
         BeginProperty Column00 
         EndProperty
         BeginProperty Column01 
         EndProperty
      EndProperty
   End
   Begin VB.TextBox T1 
      BackColor       =   &H80000004&
      Height          =   285
      Index           =   0
      Left            =   4320
      MaxLength       =   250
      TabIndex        =   4
      Top             =   1380
      Width           =   4755
   End
   Begin VB.CommandButton Boton1 
      Height          =   300
      Index           =   0
      Left            =   9120
      Picture         =   "FrmImpCatSae.frx":0015
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Buscar cátalogo artículos de SAE"
      Top             =   1380
      Width           =   300
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   6072
      MouseIcon       =   "FrmImpCatSae.frx":039F
      MousePointer    =   99  'Custom
      Picture         =   "FrmImpCatSae.frx":06A9
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8790
      Width           =   855
   End
   Begin VB.CommandButton cmdImportar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Iniciar Importación"
      Default         =   -1  'True
      Height          =   735
      Left            =   3694
      MouseIcon       =   "FrmImpCatSae.frx":1373
      MousePointer    =   99  'Custom
      Picture         =   "FrmImpCatSae.frx":167D
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8790
      Width           =   1665
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   780
      Top             =   8880
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   14370
      DesignHeight    =   9705
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1470
      OleObjectBlob   =   "FrmImpCatSae.frx":2347
      Top             =   8880
   End
   Begin MSComDlg.CommonDialog Imagen 
      Left            =   240
      Top             =   8880
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.Label Instrucciones 
      BackStyle       =   0  'Transparent
      Caption         =   "Instrucciones"
      ForeColor       =   &H00FF0000&
      Height          =   7635
      Left            =   10740
      TabIndex        =   11
      Top             =   900
      Width           =   3300
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total de registros en el archivo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   3840
      TabIndex        =   7
      Top             =   2280
      Width           =   6585
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Buscar archivo a importar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   4440
      TabIndex        =   5
      Top             =   1080
      Width           =   4890
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Importación Información de SAE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   10395
   End
End
Attribute VB_Name = "FrmImpCatSae"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion       As ADODB.Connection

Dim mi_recordset      As ADODB.Recordset

Dim Query             As String

Dim mi_comando        As Command

Dim Error             As Boolean

Dim registro          As Integer

Dim mi_conexionExcel  As ADODB.Connection

Dim mi_recordsetExcel As ADODB.Recordset

Dim vRutaArchivo      As String

Dim vNombreArchivo    As String

Private Sub Option1_Click(Index As Integer)

    Dim xInstrucciones As String
    
    Set DataGrid1.DataSource = Nothing 'Deja el grid vacio
    T1(0).Text = ""
    DataGrid1.Enabled = False
    cmdImportar.Enabled = False
    
    xInstrucciones = ""
    
    If Option1(0).value Then 'Cátalogo de Artículos
        xInstrucciones = xInstrucciones & "Primero debes crear en SAE el archivo" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "ARTddmmaa.xls" & Chr(10) & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "1. Abrir SAE" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "2. Seleccionar 'Módulos\Inventarios'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "3. Pulsar el botòn 'Exportaciòn' en la ventana 'Inventarios-[Inventarios y servicios]'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "4. En la ventana 'Exportaciòn' seleccionar 'Excel(Biff3)' en formato de exportaciòn" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "5. Activar 'Con Encabezado'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "6. Desactivar 'Con Totales'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "7. En 'Nombre de archivo' indicar la carpeta y nombre del archivo en donde se realizarà la exportaciòn" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "8. Pulsar el botòn 'Aceptar' para iniciar el proceso de exportaciòn" & Chr(10) & Chr(10)
    ElseIf Option1(1).value Then 'Existencias Almacén 1
        xInstrucciones = xInstrucciones & "Primero debes crear en SAE el archivo" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "A1ddmmaa.xls" & Chr(10) & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "1. Abrir SAE" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "2. Seleccionar 'Módulos\Inventarios'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "3. Seleccionar 'Archivos\MultiAlmacèn' en la ventana 'Inventarios-[Inventarios y servicios]'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "4. Seleccionar la ficha 'Almacèn 1' en la ventana 'Inventarios-[MultiAlmacèn]'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "5. Pulsar el botòn 'Exportaciòn'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "6. En la ventana 'Exportaciòn' seleccionar 'Excel(Biff3)' en formato de exportaciòn" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "7. Activar 'Con Encabezado'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "8. Desactivar 'Con Totales'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "9. En 'Nombre de archivo' indicar la carpeta y nombre del archivo en donde se realizarà la exportaciòn" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "10. Pulsar el botòn 'Aceptar' para iniciar el proceso de exportaciòn" & Chr(10) & Chr(10)
    ElseIf Option1(2).value Then 'Existencias Almacén 2
        xInstrucciones = xInstrucciones & "Primero debes crear en SAE el archivo" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "A2ddmmaa.xls" & Chr(10) & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "1. Abrir SAE" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "2. Seleccionar 'Módulos\Inventarios'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "3. Seleccionar 'Archivos\MultiAlmacèn' en la ventana 'Inventarios-[Inventarios y servicios]'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "4. Seleccionar la ficha 'Almacèn 2' en la ventana 'Inventarios-[MultiAlmacèn]'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "5. Pulsar el botòn 'Exportaciòn'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "6. En la ventana 'Exportaciòn' seleccionar 'Excel(Biff3)' en formato de exportaciòn" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "7. Activar 'Con Encabezado'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "8. Desactivar 'Con Totales'" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "9. En 'Nombre de archivo' indicar la carpeta y nombre del archivo en donde se realizarà la exportaciòn" & Chr(10) & Chr(10)
        xInstrucciones = xInstrucciones & "10. Pulsar el botòn 'Aceptar' para iniciar el proceso de exportaciòn" & Chr(10) & Chr(10)
    End If

    Instrucciones.Caption = xInstrucciones
End Sub

Private Sub Boton1_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index
    
        Case 0

            With Imagen

                If Option1(0).value Then 'Cátalogo de Artículos
                    .Filter = "Cátalogo Artículos SAE ( Art*.XLS )|Art*.XLS|"
                ElseIf Option1(1).value Then 'Existencias Almacén 1
                    .Filter = "Existencias Almacén 1 SAE ( A1*.XLS )|A1*.XLS|"
                ElseIf Option1(2).value Then 'Existencias Almacén 2
                    .Filter = "Existencias Almacén 2 SAE ( A2*.XLS )|A2*.XLS|"
                End If

                .FilterIndex = 1
                .Flags = cdlOFNHideReadOnly
                .CancelError = True
                .ShowOpen
                
                If Len(Trim(.FileName)) > 0 Then
                    If buscar_archivo(.FileName) Then
                        T1(0).Text = .FileName
                        vRutaArchivo = ExtraerDelPath(.FileName, Ruta)
                        vNombreArchivo = ExtraerDelPath(.FileName, Archivo)
                        DataGrid1.Enabled = True
                        cmdImportar.Enabled = True
                        
                        Call MostrarInfoExcel(vRutaArchivo, vNombreArchivo)
                    End If
                End If

            End With

    End Select
    
    Exit Sub

EtiquetaError:
    Set DataGrid1.DataSource = Nothing 'Deja el grid vacio
    Label3.Caption = "Total de registros en el archivo: 0"
    vRutaArchivo = ""
    vNombreArchivo = ""
    cmdImportar.Enabled = False
    T1(0).Text = ""
End Sub

Private Sub cmdImportar_Click()

    If mi_recordsetExcel.State = 1 Then

        With mi_recordsetExcel
            .MoveFirst
        
            Do While Not .EOF

                If Option1(0).value Then 'Cátalogo de Artículos
                    If Len(Trim(.Fields("Clave"))) > 0 And Len(Trim(.Fields("Descripcion"))) > 0 Then
                        xQuery = "Execute ImportarCatArticulosSAE "
                        xQuery = xQuery & "'" & Trim(.Fields("Clave")) & "',"
                        xQuery = xQuery & "'" & Trim(.Fields("Descripcion")) & "',"
                        xQuery = xQuery & "'" & Trim(.Fields("Linea")) & "',"
                        xQuery = xQuery & "'" & Trim(.Fields("Forro")) & "',"
                        xQuery = xQuery & "'" & Trim(.Fields("UnidadMedida")) & "',"
                        'xQuery = xQuery & "'" & Trim(.Fields("Composicion")) & "',"
                        xQuery = xQuery & "" & Trim(.Fields("Existencias")) & ","
                        xQuery = xQuery & "" & oUsuario.UsuarioId & ""
        
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                    End If

                ElseIf Option1(1).value Then 'Existencias Almacén 1

                    If Len(Trim(.Fields("Clave"))) > 0 And Len(Trim(.Fields("Descripcion"))) > 0 Then
                        xQuery = "Execute ImportarAlmacenSAE "
                        xQuery = xQuery & "'" & Trim(.Fields("Clave")) & "',"
                        xQuery = xQuery & "'" & Trim(.Fields("Descripcion")) & "',"
                        xQuery = xQuery & "" & Trim(.Fields("Existencias")) & ","
                        xQuery = xQuery & "" & oUsuario.UsuarioId & ","
                        xQuery = xQuery & "1"
                    
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                    End If

                ElseIf Option1(2).value Then 'Existencias Almacén 2

                    If Len(Trim(.Fields("Clave"))) > 0 And Len(Trim(.Fields("Descripcion"))) > 0 Then
                        xQuery = "Execute ImportarAlmacenSAE "
                        xQuery = xQuery & "'" & Trim(.Fields("Clave")) & "',"
                        xQuery = xQuery & "'" & Trim(.Fields("Descripcion")) & "',"
                        xQuery = xQuery & "" & Trim(.Fields("Existencias")) & ","
                        xQuery = xQuery & "" & oUsuario.UsuarioId & ","
                        xQuery = xQuery & "2"
                    
                        Error = False
                        registro = 0
                        Set mi_comando = Nothing
                        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                    End If
                End If
            
                .MoveNext
            Loop
        
            If registro > 0 Then
                If Option1(0).value Then 'Cátalogo de Artículos
                    MsgBox "Ha concluido el proceso de importación del cátalogo de artículos de SAE", Box_Informacion
                ElseIf Option1(1).value Then 'Existencias Almacén 1
                    MsgBox "Ha concluido el proceso de importación de las existencias Almacén 1 de SAE", Box_Informacion
                ElseIf Option1(2).value Then 'Existencias Almacén 2
                    MsgBox "Ha concluido el proceso de importación de las existencias Almacén 2 de SAE", Box_Informacion
                End If
            End If
        
        End With

    End If

End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    vRutaArchivo = ""
    vNombreArchivo = ""
    cmdImportar.Enabled = False
    
    Option1(0).value = True
    Option1_Click 0
    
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
  
    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set FrmImpCatSae = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub MostrarInfoExcel(pRutaArchivo As String, pNombreArchivo As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Set mi_conexionExcel = New ADODB.Connection
    mi_conexionExcel.Open "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & pRutaArchivo & pNombreArchivo & ";Extended Properties=" & Chr(34) & "Excel 8.0;HDR=Yes;IMEX=1" & Chr(34) & ";"

    Set mi_recordsetExcel = New ADODB.Recordset

    With mi_recordsetExcel
        .CursorLocation = adUseClient
        .CursorType = adOpenStatic
        .LockType = adLockOptimistic
    End With

    'Cuando realiza el proceso de exportaciòn en SAE, el sistema crea el archivos de excel y el nombre que le da a la hoja
    'que contiene los registros, es el mismo que se le dio como nombre al archivo excel.

    pNombreArchivo = Left(pNombreArchivo, (Len(pNombreArchivo)) - 4)

    'Obtiene los registros de la hoja de excel con seleccion de un rango de celdas
    'mi_recordsetExcel.Open "SELECT * FROM [" & pNombreArchivo & "$A1:HZ20000]", mi_conexionExcel, , , adCmdText

    'Obtiene los registros de la hoja de excel completa (Sin seleccion de rango de celdas)
    'mi_recordsetExcel.Open "SELECT * FROM [" & pNombreArchivo & "$]", mi_conexionExcel, , , adCmdText
    
    If Option1(0).value Then 'Cátalogo de Artículos
        'mi_recordsetExcel.Open "SELECT Clave, Descripción AS Descripcion, Línea AS Linea, Forro, [Unidad Medida] AS UnidadMedida, Existencias FROM [" & pNombreArchivo & "$]", mi_conexionExcel, , , adCmdText
        mi_recordsetExcel.Open "SELECT Clave, Descripción AS Descripcion, Línea AS Linea, Forro, Unid_Medida AS UnidadMedida, Existencias FROM [" & pNombreArchivo & "$]", mi_conexionExcel, , , adCmdText
    ElseIf Option1(1).value Then 'Existencias Almacén 1
        mi_recordsetExcel.Open "SELECT Producto AS Clave, Descripción AS Descripcion, Existencias FROM [" & pNombreArchivo & "$]", mi_conexionExcel, , , adCmdText
    ElseIf Option1(2).value Then 'Existencias Almacén 2
        mi_recordsetExcel.Open "SELECT Producto AS Clave, Descripción AS Descripcion, Existencias FROM [" & pNombreArchivo & "$]", mi_conexionExcel, , , adCmdText
    End If

    '*************************************************************************************************************
    '*************************************************************************************************************
    'Abre un archivo TXT
    '
    '    Set mi_conexionExcel = New ADODB.Connection
    '    Set mi_recordsetExcel = New ADODB.Recordset
    '
    '    mi_conexionExcel.Open "DRIVER={Microsoft Text Driver (*.txt; *.csv)};" & _
    '                         "DBQ=" & pRutaArchivo & ";", "", ""
    '
    '    pNombreArchivo = Left(pNombreArchivo, (Len(pNombreArchivo)) - 4)
    '
    '    mi_recordsetExcel.Open "SELECT * FROM [" & pNombreArchivo & "#txt]", mi_conexionExcel, adOpenStatic, adLockReadOnly, adCmdText
    '
    '*************************************************************************************************************
    '*************************************************************************************************************

    'Muestra los registros de SAE en el grid
    
    Set DataGrid1.DataSource = mi_recordsetExcel
    
    Label3.Caption = "Total de registros en el archivo: " & Trim(Str(mi_recordsetExcel.RecordCount))

    Exit Sub

EtiquetaError:

    If Option1(0).value Then 'Cátalogo de Artículos
        MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Mostrando información de excel con el cátalogo de artículos"
    ElseIf Option1(1).value Then 'Existencias Almacén 1
        MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Mostrando información de excel con las Existencias Almacén 1"
    ElseIf Option1(2).value Then 'Existencias Almacén 2
        MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Mostrando información de excel con las Existencias Almacén 2"
    End If

    Err.Clear
End Sub

