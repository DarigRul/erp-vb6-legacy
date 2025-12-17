VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form FrmImprimirRepProdMuestrasAltima 
   Caption         =   "Orden Producción Muestras Altima"
   ClientHeight    =   2115
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   4680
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
   ScaleHeight     =   2115
   ScaleWidth      =   4680
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2760
      MouseIcon       =   "FrmImprimirRepProdMuestrasAltima.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "FrmImprimirRepProdMuestrasAltima.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1080
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   960
      MouseIcon       =   "FrmImprimirRepProdMuestrasAltima.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "FrmImprimirRepProdMuestrasAltima.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1080
      Width           =   945
   End
   Begin VB.TextBox TxtMuestra 
      Alignment       =   2  'Center
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   600
      TabIndex        =   1
      Top             =   540
      Width           =   3315
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "FrmImprimirRepProdMuestrasAltima.frx":1FA8
      Top             =   960
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   0
      Top             =   1560
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4680
      DesignHeight    =   2115
   End
   Begin VB.Label lblMuestrasALtima 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ingrese No. de Apartado"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   540
      TabIndex        =   0
      Top             =   120
      Width           =   3375
   End
End
Attribute VB_Name = "FrmImprimirRepProdMuestrasAltima"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Private Sub cmdImprimir_Click()

    Dim NoPedido     As String

    Dim vsparametros As String
    
    If TxtMuestra = "" Then
        MsgBox "Debes ingresar un numero de pedido", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    Else
    
        NoPedido = TxtMuestra.Text
    
        vsparametros = "'" & NoPedido & "'"
    
        Call ImprimirDocumento(Me, 79, vsparametros)
    End If
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

