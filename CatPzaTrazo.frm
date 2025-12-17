VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form CatPzaTrazo 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catàlogo de Piezas de Trazo"
   ClientHeight    =   2220
   ClientLeft      =   5040
   ClientTop       =   2430
   ClientWidth     =   6225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   6225
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1440
      MaxLength       =   5
      TabIndex        =   5
      Top             =   240
      Width           =   675
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1440
      MaxLength       =   20
      TabIndex        =   0
      Top             =   660
      Width           =   4635
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3458
      MouseIcon       =   "CatPzaTrazo.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CatPzaTrazo.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1320
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2288
      MouseIcon       =   "CatPzaTrazo.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CatPzaTrazo.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1320
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "CatPzaTrazo.frx":1FA8
      Top             =   1020
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   1125
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Pza. Trazo"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   3
      Top             =   300
      Width           =   1305
   End
End
Attribute VB_Name = "CatPzaTrazo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatPzaTrazo
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar una pieza de trazo (patronaje).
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

Private Sub T1_Change(Index As Integer)

    If Index = 1 Then
    
    End If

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

                Case 0

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 1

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
  
    Set CatPzaTrazo = Nothing 'Quita el formulario de la memoria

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

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    'T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
    T1(0).Enabled = False
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub Nuevo()
    Controles1 True

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    If T1(1).Enabled Then
        T1(1).SetFocus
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
        xQuery = "Execute AgregarPzaTrazo "
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro" & Chr(10) & Chr(10) & "La nueva clave de pieza de trazo es ( " & Str(registro) & " )", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarPzaTrazo "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""
        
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

    Dim vnTotal        As Integer
    
    xMsjValidacion = ""
    vnTotal = 0
    
    'Valida la información del formulario
        
    If Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Pieza de Trazo"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If

        'Evita la duplicidad de un registro

    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(1).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(1).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"

    End If

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pPzaTrazoId As Double, pDesPieza As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaPzatrazo " & pPzaTrazoId & ",'" & pDesPieza & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de pieza de trazo"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Controles1 True

    Error = False
    Call usersesion.Consulta("Execute BuscarPzaTrazo " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            'Informaciòn para el catálogo de piezas de trazo

            T1(0).Text = .Fields("PzaTrazoId")
            T1(1).Text = .Fields("DesPza")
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

    If MsgBox("¿ Esta seguro(a) de eliminar la pieza de trazo ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    Else
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ValidarPzaTrazo " & oDatosCatalogo.RegistroId & "", mi_conexion, mi_recordset, False, False)
    
        If Not mi_recordset.EOF Then
            If mi_recordset.Fields("Error") = 0 Then
                xQuery = "Execute EliminarPzaTrazoPer " & oDatosCatalogo.RegistroId & ""
        
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
                If registro > 0 Then
                    MsgBox "Se ha eliminado permanentemente la pieza de trazo", Box_Informacion
                End If

            Else

                If MsgBox("No es posible eliminar permanentemente la pieza de trazo debido a que esta siendo utilizada en el sistema... " & Chr(10) & Chr(10) & mi_recordset.Fields("Mensaje") & Chr(10) & Chr(10) & "¿ Desea solo desactivar la pieza de trazo ?", Box_Pregunta) = vbYes Then
                    
                    xQuery = "Execute EliminarPzaTrazo " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
            
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
                    If registro > 0 Then
                        MsgBox "Ha sido desactivado la pieza de trazo", Box_Exclamacion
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
    
    If MsgBox("¿ Esta seguro(a) de reactivar la pieza de trazo ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute ReactivarPzaTrazo " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha reactivado la pieza de trazo", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reactivando Información"
    Err.Clear
End Sub

