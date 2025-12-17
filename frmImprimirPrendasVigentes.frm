VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirPrendasVigentes 
   ClientHeight    =   4380
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4545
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
   ScaleHeight     =   4380
   ScaleWidth      =   4545
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraEstatus 
      Caption         =   "Estatus"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   450
      TabIndex        =   8
      Top             =   1020
      Width           =   3735
      Begin VB.OptionButton optEstatus 
         Caption         =   "TODAS"
         Height          =   375
         Index           =   2
         Left            =   2820
         TabIndex        =   11
         Top             =   330
         Width           =   885
      End
      Begin VB.OptionButton optEstatus 
         Caption         =   "Descontinuadas"
         Height          =   375
         Index           =   1
         Left            =   1260
         TabIndex        =   10
         Top             =   330
         Width           =   1575
      End
      Begin VB.OptionButton optEstatus 
         Caption         =   "Vigentes"
         Height          =   375
         Index           =   0
         Left            =   180
         TabIndex        =   9
         Top             =   330
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Escribe el rango de prendas"
      Height          =   1065
      Left            =   1080
      TabIndex        =   2
      Top             =   2070
      Width           =   2595
      Begin ACTIVESKINLibCtl.SkinLabel SkiPrendaInicial 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "frmImprimirPrendasVigentes.frx":0000
         TabIndex        =   6
         Top             =   330
         Width           =   1005
      End
      Begin VB.TextBox txtPrendaFinal 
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
         Left            =   1440
         TabIndex        =   5
         Top             =   600
         Width           =   795
      End
      Begin VB.TextBox txtPrendaInicial 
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
         Left            =   240
         TabIndex        =   4
         Top             =   600
         Width           =   795
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiPrendaFinal 
         Height          =   255
         Left            =   1410
         OleObjectBlob   =   "frmImprimirPrendasVigentes.frx":007A
         TabIndex        =   7
         Top             =   330
         Width           =   1005
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1350
      MouseIcon       =   "frmImprimirPrendasVigentes.frx":00F0
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirPrendasVigentes.frx":03FA
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3420
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2550
      MouseIcon       =   "frmImprimirPrendasVigentes.frx":10C4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirPrendasVigentes.frx":13CE
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   3420
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   150
      Top             =   3090
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4545
      DesignHeight    =   4380
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   180
      OleObjectBlob   =   "frmImprimirPrendasVigentes.frx":2098
      Top             =   2370
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Catálogo de Prendas"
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
      Height          =   750
      Left            =   330
      TabIndex        =   3
      Top             =   150
      Width           =   3855
   End
End
Attribute VB_Name = "frmImprimirPrendasVigentes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdImprimir_Click()

    Dim vsparametros As String

    If (Trim$(txtPrendaInicial.Text) = "" Or Trim$(txtPrendaFinal.Text) = "") Then
        MsgBox "Debes escribir un rango", Box_Exclamacion

        Exit Sub

    End If
  
    If optEstatus(0).value Then
        vsparametros = " 'Vigentes', "
    ElseIf optEstatus(1).value Then
        vsparametros = " 'Descontinuadas', "
    ElseIf optEstatus(2).value Then
        vsparametros = " 'TODAS', "
    End If
  
    vsparametros = vsparametros & "'" & Trim$(txtPrendaInicial.Text) & "', '" & Trim$(txtPrendaFinal.Text) & "'"
  
    Call ImprimirDocumento(Me, 22, vsparametros)
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
End Sub

