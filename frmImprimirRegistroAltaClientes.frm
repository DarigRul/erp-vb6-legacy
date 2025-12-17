VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirRegistroAltaClientes 
   ClientHeight    =   2820
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4470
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
   ScaleHeight     =   2820
   ScaleWidth      =   4470
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2325
      MouseIcon       =   "frmImprimirRegistroAltaClientes.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirRegistroAltaClientes.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1830
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1020
      MouseIcon       =   "frmImprimirRegistroAltaClientes.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirRegistroAltaClientes.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1830
      Width           =   945
   End
   Begin VB.Frame FraRegistro 
      Caption         =   "No. Cliente"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   1350
      TabIndex        =   0
      Top             =   840
      Width           =   1545
      Begin VB.TextBox txtRegistro 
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
         Left            =   210
         TabIndex        =   1
         Top             =   300
         Width           =   1125
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   120
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4470
      DesignHeight    =   2820
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "frmImprimirRegistroAltaClientes.frx":1FA8
      Top             =   660
   End
   Begin VB.Label lblImpresiónDe 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ingresa el No. de el Cliente"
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
      Left            =   480
      TabIndex        =   4
      Top             =   210
      Width           =   3435
   End
End
Attribute VB_Name = "frmImprimirRegistroAltaClientes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Aplicar_skin Me
  
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub cmdImprimir_Click()

    Dim vsparametros As String

    If Trim(txtRegistro.Text) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else

        If IsNumeric(txtRegistro.Text) Then
         
            Call ImprimirDocumento(Me, 57, txtRegistro.Text)
        Else
            MsgBox "Solo se aceptan valores númericos", vbInformation, "Uniformes Altima"
        End If
    End If
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

