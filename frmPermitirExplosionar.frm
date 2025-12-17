VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmPermitirExplosionar 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Permitir Explosionar Pedido"
   ClientHeight    =   2505
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4245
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
   ScaleHeight     =   2505
   ScaleWidth      =   4245
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox Check1 
      Caption         =   "Eliminar Avances Explosionados"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   180
      TabIndex        =   4
      Top             =   720
      Width           =   3915
   End
   Begin VB.CommandButton cmdAceptar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Aceptar"
      Default         =   -1  'True
      Height          =   735
      Left            =   1155
      MouseIcon       =   "frmPermitirExplosionar.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmPermitirExplosionar.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1620
      Width           =   855
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Index           =   0
      Left            =   2235
      MouseIcon       =   "frmPermitirExplosionar.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmPermitirExplosionar.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1620
      Width           =   855
   End
   Begin VB.TextBox T1 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   480
      IMEMode         =   3  'DISABLE
      Left            =   1470
      TabIndex        =   0
      Top             =   120
      Width           =   2655
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   540
      Top             =   1770
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4245
      DesignHeight    =   2505
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   30
      OleObjectBlob   =   "frmPermitirExplosionar.frx":1FA8
      Top             =   1770
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   180
      TabIndex        =   3
      Top             =   300
      Width           =   1185
   End
End
Attribute VB_Name = "frmPermitirExplosionar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Private Sub cmdAceptar_Click()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    If Len(Trim(T1.Text)) <= 0 Then
        MsgBox "No a capturado el No. de pedido", Box_Error, "Permitir Explosionar Pedido"

        Exit Sub

    End If
            
    'Solicita la clave de autorización para permitir nuevamente explosionar un pedido
    
    Load frmAutorizacionGerente
    frmAutorizacionGerente.Show vbModal
    
    If oDatosAutorizacion.Autorizacion Then
'        Query = "Execute ActualizarStatusPedidoAExplosionar "
'        Query = Query & "'" & Trim(T1.Text) & "',"
'        Query = Query & "'" & IIf(Check1.value = 0, "N", "S") & "'"
'
                       
          Query = "Execute ActualizarStatusPedidoAExplosionar "
        Query = Query & "'" & Trim(T1.Text) & "',"
        Query = Query & "'" & IIf(Check1.value = 0, "N", "S") & "',"
         Query = Query & "'" & oUsuario.UsuarioId & "'"
        registro = 0
        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
        
        MsgBox IIf(registro > 0, "Puede nuevamente", "No es posible") & " explosionar el pedido No. " & Trim(T1.Text), Box_Informacion, "Permitir Explosionar Pedido"
        
        Unload Me
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Abrir Pedido para Explosionar"
    Err.Clear
End Sub

Private Sub cmdSalir_Click(Index As Integer)
    Unload Me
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
    
    Set oDatosAutorizacion = New cDatosAutorizacion
    
    T1.Text = ""
    Check1.value = 0

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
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

    Set oDatosAutorizacion = Nothing 'Quita el objeto de la memoria
    Set frmPermitirExplosionar = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub
