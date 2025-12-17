VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CanPedEntregadoT 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cancelar Entrega Total de Pedido"
   ClientHeight    =   2025
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5160
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   2025
   ScaleWidth      =   5160
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1380
      MaxLength       =   15
      TabIndex        =   0
      Top             =   480
      Width           =   2400
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   2948
      MouseIcon       =   "CanPedEntregadoT.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CanPedEntregadoT.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   1358
      MouseIcon       =   "CanPedEntregadoT.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CanPedEntregadoT.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1080
      Width           =   1215
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   1020
      Top             =   840
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5160
      DesignHeight    =   2025
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1620
      OleObjectBlob   =   "CanPedEntregadoT.frx":1FA8
      Top             =   840
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   1440
      TabIndex        =   3
      Top             =   240
      Width           =   2295
   End
End
Attribute VB_Name = "CanPedEntregadoT"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CanPedEntregadoT
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 16/01/2012
' Fechas Actualización :
' Proposito ---------- : Revertir el estatus del pedido entregado totalmente, para que pueda ser utilizado por producción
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
        .Text = Trim(.Text)
    End With

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'Enter

            '            Select Case Index
            '                Case 0
            '                    T1(Index + 1).SetFocus
            '                Case 1
            '                    If (T1(0).Enabled) Then
            '                        T1(0).SetFocus
            '                    End If
            '            End Select
        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case 0 To 38, 40 To 255 'admite los demas caracteres
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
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
  
    Set CanPedEntregadoT = Nothing 'Quita el formulario de la memoria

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

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    xQuery = "Execute CancelarPedEntregadoTotalmente "
    xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
    xQuery = xQuery & "" & oUsuario.UsuarioId & ""
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    
    If registro > 0 Then
        MsgBox "Se canceló el pedido entregado toltamente", Box_Informacion, "Cancelar Entrega Total de Pedido"
    End If
    
    T1(0).Text = ""
    T1(0).SetFocus
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cancelar Entrega Total de Pedido"
    Err.Clear
End Sub

