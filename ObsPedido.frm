VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form ObsPedido 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Observaciones de Pedido"
   ClientHeight    =   4320
   ClientLeft      =   5040
   ClientTop       =   2430
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   4320
   ScaleWidth      =   8895
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   2235
      Index           =   2
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   4
      Top             =   960
      Width           =   8655
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1320
      MaxLength       =   15
      TabIndex        =   0
      Top             =   240
      Width           =   1395
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   4605
      MouseIcon       =   "ObsPedido.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "ObsPedido.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3420
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   3435
      MouseIcon       =   "ObsPedido.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "ObsPedido.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3420
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   720
      OleObjectBlob   =   "ObsPedido.frx":1FA8
      Top             =   3480
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones para el pedido"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   660
      Width           =   3000
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   300
      Width           =   1170
   End
End
Attribute VB_Name = "ObsPedido"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : ObsPedido
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar una observacion de un pedido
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

Dim vPedidoId    As Double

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

    If oListado.Boton = "N" And Index = 1 Then
        vPedidoId = 0
      
        If Len(Trim(T1(1).Text)) <= 0 Then

            Exit Sub

        End If

        Error = False
        Call usersesion.Consulta("Execute BuscarDatosPedidoObsPed '" & T1(1).Text & "'", mi_conexion, mi_recordset, Error, False)

        If Not mi_recordset.EOF Then
            vPedidoId = mi_recordset.Fields("PedidoId")
        End If
    End If

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 1

                    If T1(2).Enabled Then
                        T1(2).SetFocus
                    End If

                Case 2

                    If T1(1).Enabled Then
                        T1(1).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oListado.Boton

        Case "C" 'Consultar
            Consultar

        Case "CA" 'Cancelar
            Cancelar

        Case "N" 'Nuevo
            Nuevo
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me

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

    Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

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

    Set ObsPedido = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub ValoresIniciales()
    vPedidoId = 0
  
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = T1.LBound To T1.UBound

        If oListado.RegistroCancelado Then
            T1(xConta).Enabled = False
        Else
            T1(xConta).Enabled = Activar
        End If
      
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    T1(1).Enabled = IIf(oListado.Boton = "N", Activar, False)
    '  T1(2).Enabled = IIf(oListado.Boton = "N", Activar, False)
    Boton(0).Enabled = IIf(oListado.RegistroCancelado, False, True)
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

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

    '******************************************************************************************************
    
    If oListado.Boton = "N" Then
        xQuery = "Execute AgregarObsPedido "
        xQuery = xQuery & "" & oListado.Empresa & ","
        xQuery = xQuery & "" & vPedidoId & ","
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'Capturado',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oListado.Boton = "C" Then
        xQuery = "Execute ActualizarObsPedido "
        xQuery = xQuery & "" & oListado.RegistroId & ","
        xQuery = xQuery & "" & oListado.Empresa & ","
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'Modificado',"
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

    xMsjValidacion = ""

    'Valida la información del formulario

    If Len(Trim(T1(1).Text)) <= 0 Or vPedidoId = 0 Then
        xMsjValidacion = "Información Requerida para la observacion del pedido: " & Chr(10) & Chr(10) & "No. Pedido"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If

    ElseIf Len(Trim(T1(2).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida para la observacion del pedido: " & Chr(10) & Chr(10) & "Observaciones para el pedido"

        If T1(2).Enabled Then
            T1_GotFocus 2
            T1(2).SetFocus
        End If
    End If

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Controles1 True

    Error = False
    Call usersesion.Consulta("Execute BuscarObsPedido " & oListado.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            T1(1).Text = .Fields("NoPedido")
            T1(2).Text = .Fields("Observacion")
        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Cancelar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False

    If MsgBox("¿ Esta seguro(a) de cancelar la observación ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If

    xQuery = "Execute CancelarObsPedido " & oListado.RegistroId & "," & oUsuario.UsuarioId & ""

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha cancelado el registro", Box_Informacion
    End If
    
    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cancelando Información"
    Err.Clear
End Sub
