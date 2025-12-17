VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatForrosModif 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Modificar Forro"
   ClientHeight    =   5025
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6855
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   5025
   ScaleWidth      =   6855
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   315
      Index           =   3
      Left            =   1320
      MaxLength       =   15
      TabIndex        =   15
      Top             =   2160
      Width           =   5415
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   2
      Left            =   1320
      MaxLength       =   100
      TabIndex        =   13
      Top             =   1680
      Width           =   5415
   End
   Begin VB.Frame Frame2 
      Height          =   1575
      Left            =   1980
      TabIndex        =   6
      Top             =   2580
      Width           =   3015
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   0
         Left            =   1500
         TabIndex        =   11
         Top             =   360
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   1
         Left            =   1500
         TabIndex        =   12
         Top             =   720
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin PVCurrencyLib.PVCurrency T2 
         Height          =   285
         Index           =   2
         Left            =   1500
         TabIndex        =   10
         Top             =   1080
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         LimitValue      =   -1  'True
         Value           =   0
         ValueMax        =   9999
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatForros.frx":0000
         TabIndex        =   7
         Top             =   420
         Width           =   1275
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatForros.frx":0074
         TabIndex        =   8
         Top             =   780
         Width           =   1275
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatForros.frx":00EE
         TabIndex        =   9
         Top             =   1140
         Width           =   1275
      End
   End
   Begin VB.TextBox T1 
      Height          =   885
      Index           =   1
      Left            =   1320
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   660
      Width           =   5415
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1320
      MaxLength       =   11
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   5955
      MouseIcon       =   "CatForros.frx":0162
      MousePointer    =   99  'Custom
      Picture         =   "CatForros.frx":046C
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   4200
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   4785
      MouseIcon       =   "CatForros.frx":1136
      MousePointer    =   99  'Custom
      Picture         =   "CatForros.frx":1440
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   4200
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   4020
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6855
      DesignHeight    =   5025
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   660
      OleObjectBlob   =   "CatForros.frx":210A
      Top             =   4020
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Proveedor"
      Height          =   195
      Left            =   60
      TabIndex        =   16
      Top             =   2220
      Width           =   1185
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Composición"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   14
      Top             =   1740
      Width           =   900
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   120
      TabIndex        =   5
      Top             =   720
      Width           =   1125
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Forro"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   4
      Top             =   300
      Width           =   1125
   End
End
Attribute VB_Name = "CatForrosModif"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatForros
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar un forro de la lista de forros.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Vistas            :
'     Stored Procedures :
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Dim xConta       As Integer

Dim XEmpresaId   As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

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

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 1

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 2

                    If T2(0).Enabled Then
                        T2(0).SetFocus
                    End If

            End Select
    End Select




End Sub

Private Sub T2_GotFocus(Index As Integer)

    With T2(Index)
        .SetSelection 0, Len(T2(Index).Text)
        '.SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub
 
Private Sub T2_LostFocus(Index As Integer)

    With T2(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T2(Index).Text = Trim(T2(Index).Text)
End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 1
                    T2(Index + 1).SetFocus

                Case 2

                    If T1(0).Enabled Then
                        T1(0).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oDatosCatalogo.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo

        Case "R" 'Reactivar
            Reactivar
    End Select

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
  
    Set CatForros = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
  
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Enabled = Activar
        T2(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T2(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next
  
    'T1(0).Locked = IIf(oDatosCatalogo.Boton = "N", False, True)
    T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub Nuevo()
    Controles1 True
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = 0
    Next
    
    If T1(0).Enabled Then
        T1(0).SetFocus
    End If

End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarForro "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "" & Trim(T2(1).value) & ","
        xQuery = xQuery & "" & Trim(T2(2).value) & ","
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ","
        xQuery = xQuery & "'" & Trim(T1(3).Text) & "'"
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarForro "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "" & Trim(T2(1).value) & ","
        xQuery = xQuery & "" & Trim(T2(2).value) & ","
        xQuery = xQuery & "" & oUsuario.UsuarioId & ","
        xQuery = xQuery & "'" & Trim(T1(3).Text) & "'"
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String
    
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave Forro"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If
        
    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Forro"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If
        
    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Composición Forro"

        If T1(2).Enabled Then
            T1_GotFocus 2
            T1(2).SetFocus
        End If
         
    ElseIf Len(Trim(T1(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave Proveedor"

        If T1(2).Enabled Then
            T1_GotFocus 2
            T1(3).SetFocus
        End If
        
        'Evita la duplicidad de un registro
    
    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    End If
    
    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pForroId As Integer, pCveForro As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaForro " & pForroId & ",'" & pCveForro & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de forro"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Controles1 True
    
    Error = False
    Call usersesion.Consulta("Execute BuscarForro " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            'Informaciòn para el catálogo de artículos
            
            T1(0).Text = .Fields("CveForr")
            T1(1).Text = .Fields("DesForr")
            T1(2).Text = .Fields("ComForr")
            T2(0).Text = .Fields("AnchoForr")
            T2(1).Text = .Fields("CosPromForr")
            T2(2).Text = .Fields("ExistenForr")
            T1(3).Text = .Fields("CveProveedor")
        End If

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    
    If MsgBox("¿ Esta seguro(a) de eliminar el forro ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    Else
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ValidarForro " & oDatosCatalogo.RegistroId & "", mi_conexion, mi_recordset, False, False)
    
        If Not mi_recordset.EOF Then
            If mi_recordset.Fields("Error") = 0 Then
                xQuery = "Execute EliminarForroPer " & oDatosCatalogo.RegistroId & ""
        
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
                If registro > 0 Then
                    MsgBox "Se ha eliminado permanentemente el forro", Box_Informacion
                End If

            Else

                If MsgBox("No es posible eliminar permanentemente el forro debido a que esta siendo utilizado en el sistema... " & Chr(10) & Chr(10) & mi_recordset.Fields("Mensaje") & Chr(10) & Chr(10) & "¿ Desea solo desactivar el forro ?", Box_Pregunta) = vbYes Then
            
                    xQuery = "Execute EliminarForro " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
            
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
                    If registro > 0 Then
                        MsgBox "Ha sido desactivado el forro", Box_Exclamacion
                    End If
                End If
            End If
        End If
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub Reactivar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    
    If MsgBox("¿ Esta seguro(a) de reactivar el forro ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute ReactivarForro " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha reactivado el forro", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reactivando Información"
    Err.Clear
End Sub

