VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirCartaComposturas 
   Caption         =   "Carta Composturas"
   ClientHeight    =   2760
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4710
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
   ScaleHeight     =   2760
   ScaleWidth      =   4710
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdSalir 
      Caption         =   "Salir"
      Height          =   660
      Left            =   2700
      TabIndex        =   4
      Top             =   1980
      Width           =   990
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Generar"
      Height          =   660
      Left            =   660
      TabIndex        =   3
      Top             =   1980
      Width           =   990
   End
   Begin VB.Frame FraPedido 
      Caption         =   "Ingresa el  No Pedido"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1125
      Left            =   1080
      TabIndex        =   0
      Top             =   780
      Width           =   2265
      Begin VB.TextBox txtPedido 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   480
         TabIndex        =   1
         Top             =   480
         Width           =   1125
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   0
      Top             =   990
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4710
      DesignHeight    =   2760
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmImprimirCartaComposturas.frx":0000
      Top             =   450
   End
   Begin VB.Label lblImpresiónDe 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Carta de Composturas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   360
      Left            =   120
      TabIndex        =   2
      Top             =   60
      Width           =   4545
   End
End
Attribute VB_Name = "frmImprimirCartaComposturas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim vsPedido     As String

Dim vnCoordI     As Integer

Dim vnCoordF     As Integer
Public Impr As Boolean


Private Sub cmdImprimir_Click()

    Dim vsparametros As String
    
    Dim mi_recordset As ADODB.Recordset
        Dim vsQuery      As String
If Impr = True Then



 
    
    If txtPedido.Text = "" Then
         MsgBox "Debes ingresar un numero de pedido", vbOKOnly + vbExclamation, "Aviso"
         Else
    
    vsparametros = "'" & Trim(txtPedido.Text) & "'"
        ImprimirDocumento Me, 95, vsparametros
        End If


Else

'
'    Dim vsparametros As String



    
    If txtPedido.Text = "" Then
         MsgBox "Debes ingresar un numero de pedido", vbOKOnly + vbExclamation, "Aviso"
         Else
    
    vsparametros = "'" & Trim(txtPedido.Text) & "'"
        ImprimirDocumento Me, 94, vsparametros
        End If
 End If
        
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Aplicar_skin Me
  
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
  
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub


Private Sub txtPedido_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then

Call cmdImprimir_Click


End If

End Sub
