VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form CuentasContables 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Datos de la Empresa"
   ClientHeight    =   2790
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4140
   Icon            =   "CuentasContables.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2790
   ScaleWidth      =   4140
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   975
      MouseIcon       =   "CuentasContables.frx":000C
      MousePointer    =   99  'Custom
      Picture         =   "CuentasContables.frx":0316
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Guardar Empresa"
      Top             =   1860
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   2340
      MouseIcon       =   "CuentasContables.frx":0FE0
      MousePointer    =   99  'Custom
      Picture         =   "CuentasContables.frx":12EA
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Cerrar la ventana"
      Top             =   1860
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cuentas Contables Aspel COI"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1600
      Index           =   0
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   3915
      Begin VB.TextBox T1 
         Height          =   285
         Index           =   2
         Left            =   2220
         MaxLength       =   13
         TabIndex        =   2
         Top             =   1140
         Width           =   1560
      End
      Begin VB.TextBox T1 
         Height          =   285
         Index           =   1
         Left            =   2220
         MaxLength       =   13
         TabIndex        =   1
         Top             =   780
         Width           =   1560
      End
      Begin VB.TextBox T1 
         Height          =   285
         Index           =   0
         Left            =   2220
         MaxLength       =   13
         TabIndex        =   0
         Top             =   420
         Width           =   1560
      End
      Begin ACTIVESKINLibCtl.SkinLabel Tit 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "CuentasContables.frx":1FB4
         TabIndex        =   6
         Top             =   480
         Width           =   2115
      End
      Begin ACTIVESKINLibCtl.SkinLabel Tit 
         Height          =   255
         Index           =   1
         Left            =   120
         OleObjectBlob   =   "CuentasContables.frx":2028
         TabIndex        =   7
         Top             =   840
         Width           =   2115
      End
      Begin ACTIVESKINLibCtl.SkinLabel Tit 
         Height          =   255
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "CuentasContables.frx":209C
         TabIndex        =   8
         Top             =   1200
         Width           =   2115
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   240
      OleObjectBlob   =   "CuentasContables.frx":2110
      Top             =   2040
   End
End
Attribute VB_Name = "CuentasContables"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CuentasContables
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 17/01/2011
' Fechas Actualización :
' Proposito ---------- : Cuentas contables de Aspel COI utilizadas para la generación de la poliza modelo.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'
'     Tablas            : TCuentasContables
'     Stored Procedures : BuscarCuentasContables, ActualizarCuentasContables
'
'***************************************************************************************************************************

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

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Grabar
            TituloMensajeError = "Guardando Registro"
            GuardarEmpresa Index

        Case 1 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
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
                    T1(Index + 1).SetFocus

                Case 2
                    T1(0).SetFocus
            End Select

        Case Else

            Select Case Index

                Case 0 To 2

                    If KeyAscii <> 8 Then 'delimita que caracteres se podran escribir
                        If InStr("0123456789-", Chr(KeyAscii)) = 0 Then 'Solo admite números
                            KeyAscii = 0
                        End If
                    End If

                Case Else
                    KeyAscii = Asc(Chr(KeyAscii)) 'admite los demas caracteres
            End Select
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla

    Ajusta Me, 1024, 768
    Aplicar_skin Me

    'Establece la conexion con la base de datos
    Error = False
    Call usersesion.conecta(mi_conexion, Error)

    ValoresIniciales 'Inicialización de variables
    Controles True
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

    Set CuentasContables = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub GuardarEmpresa(xIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    xQuery = "Execute ActualizarCuentasContables "
    xQuery = xQuery & "" & XEmpresaId & ","
    xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
    xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"

    'Actualiza las cuenta contables de la empresa seleccionada

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    MsgBox "Las cuentas contables se han actualizado", Box_Informacion

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0
End Sub

Private Sub Controles(Optional Activar As Boolean = True)
    'Controles Principales

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
    Next

End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    XEmpresaId = 1

    'Busca las cuentas contables de la empresa seleccionada y llena el formulario con ellas.

    Error = False
    Call usersesion.Consulta("Execute BuscarCuentasContables " & XEmpresaId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        Do While Not .EOF

            If .Fields("CuentaContableId") = 1 Then
                Tit(0).Caption = Trim(.Fields("Descripcion"))
                T1(0).Text = Trim(.Fields("CuentaContable"))
            ElseIf .Fields("CuentaContableId") = 2 Then
                Tit(1).Caption = Trim(.Fields("Descripcion"))
                T1(1).Text = Trim(.Fields("CuentaContable"))
            ElseIf .Fields("CuentaContableId") = 3 Then
                Tit(2).Caption = Trim(.Fields("Descripcion"))
                T1(2).Text = Trim(.Fields("CuentaContable"))
            End If
            
            .MoveNext
        Loop

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Información Inicial"
    Err.Clear
End Sub

