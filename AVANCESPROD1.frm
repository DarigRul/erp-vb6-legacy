VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form AVANCESPROD1 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Control de Piso"
   ClientHeight    =   8550
   ClientLeft      =   1230
   ClientTop       =   1215
   ClientWidth     =   12060
   Icon            =   "AVANCESPROD1.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   12060
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.ComboBox CbCveProceso 
      Height          =   315
      Left            =   7560
      TabIndex        =   113
      Text            =   "Combo1"
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Frame Frame3 
      BackColor       =   &H00808080&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   75
      Top             =   960
      Width           =   11895
      Begin VB.ComboBox FiltroStPedido 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1320
         TabIndex        =   116
         Top             =   480
         Width           =   495
      End
      Begin VB.ComboBox FiltroProcesos 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   1920
         TabIndex        =   106
         Top             =   480
         Width           =   1215
      End
      Begin VB.ComboBox FiltroSecuencia 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3960
         TabIndex        =   84
         Top             =   480
         Width           =   615
      End
      Begin VB.ComboBox FiltroFReal 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5880
         TabIndex        =   83
         Top             =   480
         Width           =   1215
      End
      Begin VB.ComboBox FiltroFPlaneada 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4680
         TabIndex        =   82
         Top             =   480
         Width           =   1095
      End
      Begin VB.ComboBox FiltroFEntrega 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   120
         TabIndex        =   81
         Top             =   480
         Width           =   1095
      End
      Begin VB.ComboBox FiltroPrograma 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   11160
         TabIndex        =   80
         Top             =   480
         Width           =   630
      End
      Begin VB.ComboBox FiltroStProceso 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3240
         TabIndex        =   79
         Top             =   480
         Width           =   615
      End
      Begin VB.ComboBox FiltroRealizo 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7200
         TabIndex        =   78
         Top             =   480
         Width           =   1335
      End
      Begin VB.ComboBox FiltroFPlanRec 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   8640
         TabIndex        =   77
         Top             =   480
         Width           =   1095
      End
      Begin VB.ComboBox FiltroFRealRec 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   9840
         TabIndex        =   76
         Top             =   480
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   7200
         OleObjectBlob   =   "AVANCESPROD1.frx":9F8A
         TabIndex        =   95
         Top             =   240
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   9840
         OleObjectBlob   =   "AVANCESPROD1.frx":9FEE
         TabIndex        =   96
         Top             =   240
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   8640
         OleObjectBlob   =   "AVANCESPROD1.frx":A060
         TabIndex        =   97
         Top             =   240
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   255
         Left            =   5880
         OleObjectBlob   =   "AVANCESPROD1.frx":A0D4
         TabIndex        =   98
         Top             =   240
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   255
         Left            =   4680
         OleObjectBlob   =   "AVANCESPROD1.frx":A13C
         TabIndex        =   99
         Top             =   240
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   255
         Left            =   3960
         OleObjectBlob   =   "AVANCESPROD1.frx":A1A8
         TabIndex        =   100
         Top             =   240
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "AVANCESPROD1.frx":A206
         TabIndex        =   101
         Top             =   240
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel18 
         Height          =   255
         Left            =   11160
         OleObjectBlob   =   "AVANCESPROD1.frx":A27A
         TabIndex        =   102
         Top             =   240
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel17 
         Height          =   255
         Left            =   3240
         OleObjectBlob   =   "AVANCESPROD1.frx":A2E0
         TabIndex        =   103
         Top             =   240
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel19 
         Height          =   255
         Left            =   1920
         OleObjectBlob   =   "AVANCESPROD1.frx":A346
         TabIndex        =   107
         Top             =   240
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel21 
         Height          =   255
         Left            =   1320
         OleObjectBlob   =   "AVANCESPROD1.frx":A3AA
         TabIndex        =   117
         Top             =   240
         Width           =   495
      End
   End
   Begin VB.Frame Frame4 
      BackColor       =   &H00808080&
      Caption         =   "FILTROS"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   0
      TabIndex        =   68
      Top             =   120
      Width           =   9735
      Begin VB.ComboBox FiltroFRecTela 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   8400
         TabIndex        =   114
         Top             =   480
         Width           =   1095
      End
      Begin VB.ComboBox FiltroCantidad 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7080
         TabIndex        =   110
         Top             =   480
         Width           =   615
      End
      Begin VB.ComboBox FiltroSTTela 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   7800
         TabIndex        =   108
         Top             =   480
         Width           =   495
      End
      Begin VB.ComboBox FiltroColor 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   6000
         TabIndex        =   104
         Top             =   480
         Width           =   975
      End
      Begin VB.ComboBox FiltroCliente 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   960
         TabIndex        =   74
         Top             =   480
         Width           =   1455
      End
      Begin VB.ComboBox FiltroClave 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   5040
         TabIndex        =   73
         Top             =   480
         Width           =   855
      End
      Begin VB.ComboBox FiltroPrenda 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   3120
         TabIndex        =   72
         Top             =   480
         Width           =   855
      End
      Begin VB.ComboBox FiltroPedido 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         ItemData        =   "AVANCESPROD1.frx":A40E
         Left            =   120
         List            =   "AVANCESPROD1.frx":A415
         TabIndex        =   71
         ToolTipText     =   "Todos"
         Top             =   480
         Width           =   735
      End
      Begin VB.ComboBox FiltroCoord 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   2520
         TabIndex        =   70
         Top             =   480
         Width           =   510
      End
      Begin VB.ComboBox FiltroModelo 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   300
         Left            =   4080
         TabIndex        =   69
         Top             =   480
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "AVANCESPROD1.frx":A420
         TabIndex        =   89
         Top             =   240
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   960
         OleObjectBlob   =   "AVANCESPROD1.frx":A486
         TabIndex        =   90
         Top             =   240
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   2520
         OleObjectBlob   =   "AVANCESPROD1.frx":A4EA
         TabIndex        =   91
         Top             =   240
         Width           =   495
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   3120
         OleObjectBlob   =   "AVANCESPROD1.frx":A54A
         TabIndex        =   92
         Top             =   240
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   4080
         OleObjectBlob   =   "AVANCESPROD1.frx":A5AC
         TabIndex        =   93
         Top             =   240
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   5040
         OleObjectBlob   =   "AVANCESPROD1.frx":A60E
         TabIndex        =   94
         Top             =   240
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel16 
         Height          =   255
         Left            =   6000
         OleObjectBlob   =   "AVANCESPROD1.frx":A66E
         TabIndex        =   105
         Top             =   240
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel15 
         Height          =   255
         Left            =   7800
         OleObjectBlob   =   "AVANCESPROD1.frx":A6CE
         TabIndex        =   109
         Top             =   240
         Width           =   495
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   255
         Left            =   7080
         OleObjectBlob   =   "AVANCESPROD1.frx":A734
         TabIndex        =   111
         Top             =   240
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel20 
         Height          =   255
         Left            =   8400
         OleObjectBlob   =   "AVANCESPROD1.frx":A79A
         TabIndex        =   115
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.TextBox TCveProceso 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   240
      TabIndex        =   4
      Top             =   480
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Filtrar"
      Height          =   735
      Left            =   9960
      MouseIcon       =   "AVANCESPROD1.frx":A80C
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD1.frx":AB16
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Buscar un Registro"
      Top             =   120
      Width           =   735
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Informe"
      Height          =   735
      Left            =   7560
      MouseIcon       =   "AVANCESPROD1.frx":AE20
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD1.frx":B12A
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Modificar el Registro"
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   11040
      MouseIcon       =   "AVANCESPROD1.frx":B5BF
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD1.frx":B8C9
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir de la Ventana"
      Top             =   120
      Width           =   735
   End
   Begin MSFlexGridLib.MSFlexGrid GridFechas 
      Height          =   1005
      Left            =   -600
      TabIndex        =   0
      Top             =   8520
      Width           =   11940
      _ExtentX        =   21061
      _ExtentY        =   1773
      _Version        =   393216
      Rows            =   3
      Cols            =   10
      FixedRows       =   2
      FixedCols       =   0
      BackColor       =   16777215
      ForeColor       =   6974058
      BackColorFixed  =   12632256
      ForeColorFixed  =   4210752
      BackColorSel    =   12355600
      ForeColorSel    =   16777215
      BackColorBkg    =   14737632
      GridColor       =   4868682
      GridColorFixed  =   4868682
      HighLight       =   2
      AllowUserResizing=   1
      MousePointer    =   99
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      MouseIcon       =   "AVANCESPROD1.frx":BBD3
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5745
      Left            =   0
      TabIndex        =   5
      Top             =   2040
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   10134
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "AVANCESPROD1.frx":BD35
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FProceso"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      Begin VB.Frame FProceso 
         BackColor       =   &H00CE9611&
         Caption         =   "            ¡ Uniformes Altima !                "
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   1935
         Left            =   4080
         TabIndex        =   60
         Top             =   900
         Visible         =   0   'False
         Width           =   3135
         Begin VB.PictureBox lblBarra 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C00000&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "AVANCESPROD1.frx":BD51
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   63
            Top             =   1320
            Width           =   2670
            Begin VB.Label lblPercentUp 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   960
               TabIndex        =   64
               Top             =   0
               Width           =   735
            End
         End
         Begin VB.PictureBox lblfondo 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "AVANCESPROD1.frx":DAE3
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   61
            Top             =   1320
            Width           =   2670
            Begin VB.Label lblPercentDown 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   255
               Left            =   960
               TabIndex        =   62
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "AVANCESPROD1.frx":F875
            TabIndex        =   65
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "AVANCESPROD1.frx":F8E1
            TabIndex        =   66
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3960
         Left            =   480
         TabIndex        =   6
         Top             =   1200
         Visible         =   0   'False
         Width           =   2835
         Begin VB.Label Label48 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label48"
            Height          =   195
            Left            =   1920
            TabIndex        =   120
            Top             =   3540
            Visible         =   0   'False
            Width           =   570
         End
         Begin VB.Label Label30 
            Alignment       =   2  'Center
            Caption         =   "Label30"
            Height          =   255
            Left            =   2040
            TabIndex        =   118
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label8 
            Caption         =   "Label8"
            Height          =   255
            Left            =   1200
            TabIndex        =   67
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label47 
            Caption         =   "Label47"
            Height          =   255
            Left            =   1560
            TabIndex        =   52
            Top             =   5160
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label46 
            Caption         =   "Label46"
            Height          =   255
            Left            =   1560
            TabIndex        =   51
            Top             =   4920
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label45 
            Caption         =   "Label45"
            Height          =   255
            Left            =   960
            TabIndex        =   50
            Top             =   5520
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label44 
            Caption         =   "Label44"
            Height          =   255
            Left            =   960
            TabIndex        =   49
            Top             =   5280
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label43 
            Caption         =   "Label43"
            Height          =   135
            Left            =   960
            TabIndex        =   48
            Top             =   5160
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label41 
            Caption         =   "Label41"
            Height          =   255
            Left            =   960
            TabIndex        =   47
            Top             =   4920
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label40 
            Caption         =   "Label40"
            Height          =   255
            Left            =   240
            TabIndex        =   46
            Top             =   5520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label39 
            Caption         =   "Label39"
            Height          =   255
            Left            =   240
            TabIndex        =   45
            Top             =   5280
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label38 
            Caption         =   "Label38"
            Height          =   135
            Left            =   240
            TabIndex        =   44
            Top             =   5160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label37 
            Caption         =   "Label37"
            Height          =   255
            Left            =   240
            TabIndex        =   43
            Top             =   4920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label36 
            Caption         =   "Label36"
            Height          =   255
            Left            =   240
            TabIndex        =   42
            Top             =   4440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   240
            TabIndex        =   41
            Top             =   4200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label3 
            Caption         =   "Label3"
            Height          =   255
            Left            =   240
            TabIndex        =   40
            Top             =   3960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1200
            TabIndex        =   37
            Top             =   2640
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1200
            TabIndex        =   36
            Top             =   2400
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1200
            TabIndex        =   35
            Top             =   2160
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1200
            TabIndex        =   34
            Top             =   1920
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1200
            TabIndex        =   33
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1200
            TabIndex        =   32
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1200
            TabIndex        =   31
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   30
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   29
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label24 
            Caption         =   "Label24"
            Height          =   255
            Left            =   360
            TabIndex        =   28
            Top             =   2640
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   27
            Top             =   3480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   26
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   24
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   22
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   21
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   17
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   360
            TabIndex        =   16
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   255
            Left            =   360
            TabIndex        =   15
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   255
            Left            =   360
            TabIndex        =   14
            Top             =   3120
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   255
            Left            =   360
            TabIndex        =   13
            Top             =   3360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   12
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   1200
            TabIndex        =   11
            Top             =   3000
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1320
            TabIndex        =   10
            Top             =   3960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1320
            TabIndex        =   9
            Top             =   4200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1320
            TabIndex        =   8
            Top             =   4440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   375
            Left            =   480
            TabIndex        =   7
            Top             =   4200
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   5745
         Left            =   0
         TabIndex        =   58
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   10134
         _Version        =   393216
         Rows            =   3
         Cols            =   10
         FixedRows       =   2
         FixedCols       =   0
         BackColor       =   16777215
         ForeColor       =   6974058
         BackColorFixed  =   12632256
         ForeColorFixed  =   4210752
         BackColorSel    =   12355600
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   4868682
         GridColorFixed  =   4868682
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "AVANCESPROD1.frx":F947
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   5745
         Left            =   0
         Picture         =   "AVANCESPROD1.frx":FAA9
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   11160
      Picture         =   "AVANCESPROD1.frx":29E11
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   38
      Top             =   120
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   10320
      Picture         =   "AVANCESPROD1.frx":2A11B
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   39
      Top             =   1200
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "AVANCESPROD1.frx":2A65E
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   59
      Top             =   8280
      Width           =   12060
      _ExtentX        =   21273
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "19/01/2021"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15610
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "01:41 p.m."
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.TextBox TCliente 
      Height          =   285
      Left            =   960
      TabIndex        =   112
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label33 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Prendas:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   5880
      TabIndex        =   119
      Top             =   1860
      Width           =   1530
   End
   Begin VB.Label Label68 
      Caption         =   "Label68"
      Height          =   255
      Left            =   0
      TabIndex        =   88
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label70 
      Caption         =   "Label70"
      Height          =   255
      Left            =   0
      TabIndex        =   87
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label71 
      Caption         =   "Label71"
      Height          =   255
      Left            =   1800
      TabIndex        =   86
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label72 
      Caption         =   "Label72"
      Height          =   255
      Left            =   840
      TabIndex        =   85
      Top             =   240
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label67 
      Caption         =   "Label67"
      Height          =   255
      Left            =   5640
      TabIndex        =   57
      Top             =   1200
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   240
      TabIndex        =   56
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   4440
      TabIndex        =   55
      Top             =   1560
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   2880
      TabIndex        =   54
      Top             =   1440
      Visible         =   0   'False
      Width           =   1335
   End
   Begin VB.Label Label63 
      Caption         =   "Label63"
      Height          =   255
      Left            =   1680
      TabIndex        =   53
      Top             =   1440
      Visible         =   0   'False
      Width           =   1095
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   7920
      Picture         =   "AVANCESPROD1.frx":2A892
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1785
   End
End
Attribute VB_Name = "AVANCESPROD1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** AVANCE PRODUCCION1 ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la capturar la secuencia y las hrs. por proceso
'             asi como es status de la tela y y los comentarios que tenga el proceso
'
'Observaciones: La información capturada se almacena en la tabla TAvances
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function GetSystemDirectory _
                Lib "kernel32" _
                Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, _
                                             ByVal nSize As Long) As Long

Private Declare Function SendMessage _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

Private Const CB_FINDSTRING = &H14C

Private Const CB_ERR = (-1)

Private m_bEditFromCode As Boolean

Dim objAccess As Access.Application

Dim mi_comando   As Command

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rcd1, mi_recordset1 As ADODB.Recordset

Dim rc, rcd, rcd2, rc1  As ADODB.Recordset

Dim rst      As ADODB.Recordset

Dim Query    As String

Dim registro As Integer

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Private LastRow        As Long             ' La última fila en que se editó en el grid2

Private LastCol        As Long             ' La última columna en que se editó en el grid2

Dim NoPedido           As String

Dim nohay              As Integer, nohay1 As Integer, nohay2 As Integer

Dim RegTot             As Double, p As Integer, totalRegistros As Double

Dim encabezados        As String

Dim arreglo, filtro, q9 As Integer

Dim cancela        As Integer, bloquea As Boolean

Dim AcumTotPrendas As Long

Private Sub cmdBuscar_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub cmdinforme_Click()

    Dim MydateInicial As String, MyDateFinal As String

    Dim Cancelado     As Integer

    Dim process       As Integer

    If MsgBox("¿Deseas Visualizar el Informe desde la base de Datos?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

        Do
            process = InputBox("Ingresa el Numero de proceso")
            MydateInicial = InputBox("Ingresa una fecha inicial en formato DD/MM/AA")
            MyDateFinal = InputBox("Ingresa una fecha Final en formato DD/MM/AA")

            If IsDate(MydateInicial) Then
                MydateInicial = Format(MydateInicial, "MM/DD/YYYY")
                Cancelado = 0

                If IsDate(MyDateFinal) Then
                    MyDateFinal = Format(MyDateFinal, "MM/DD/YYYY")
                    Cancelado = 0

                ElseIf MyDateFinal = "" Then
                    Cancelado = 2

                Else
                    MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                    Cancelado = 1
                End If

            ElseIf MydateInicial = "" Then
                Cancelado = 2

            Else
                MsgBox "      Alguna de las fechas ingresadas no es valida." & vbCrLf & "¡Por favor verifica que hayas ingresado bien las fechas!", vbCritical, "Fecha Erronea"
                Cancelado = 1
            End If

        Loop Until Cancelado = 0 Or Cancelado = 2

        If Cancelado = 2 Then
            MsgBox "Se ha cancelado la acción para ver el programa", vbInformation, "Uniformes Altima"
        Else

            Set objAccess = New Access.Application
                    
            With objAccess
                .OpenCurrentDatabase (Path_BD_Reportes), False
                .Visible = False
                .DoCmd.OpenReport "IAvances", acViewPreview, , "[A.CveProceso] = " & process & " AND [A.FecReal] Between #" & MydateInicial & "# AND #" & MyDateFinal & "#"
                .DoCmd.Maximize
                .Application.Visible = True
            End With

            Set objAccess = Nothing
        End If

    End If

End Sub

Private Sub FiltroCantidad_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroCantidad <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroCantidad
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroCantidad_GotFocus()
    MuestraMensaje
    LlenaComboCantidad
    OcultaMensaje
End Sub

Private Sub FiltroCantidad_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroClave_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroClave <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroClave
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroClave_GotFocus()
    MuestraMensaje
    LlenaComboTela
    OcultaMensaje
End Sub


Private Sub FiltroClave_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If
End Sub

Private Sub FiltroCliente_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroCliente <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroCliente
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                'MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroCliente_GotFocus()
    MuestraMensaje
    LlenaComboCliente
    OcultaMensaje
End Sub

Private Sub FiltroCliente_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroColor_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroColor <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroColor
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroColor_GotFocus()
    MuestraMensaje
    LlenaComboColor
    OcultaMensaje
End Sub

Private Sub FiltroColor_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroCoord_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroCoord <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroCoord
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroCoord_GotFocus()
    MuestraMensaje
    LlenaComboCoord
    OcultaMensaje
End Sub

Private Sub FiltroCoord_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroFEntrega_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroFEntrega <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroFEntrega
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroFEntrega_GotFocus()
    MuestraMensaje
    LlenaComboFEntrega
    OcultaMensaje
End Sub

Private Sub FiltroFEntrega_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroFPlaneada_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroFPlaneada <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroFPlaneada
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroFPlaneada_GotFocus()
    MuestraMensaje
    LlenaComboFecPlan
    OcultaMensaje
End Sub

Private Sub FiltroFPlaneada_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroFPlanRec_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroFPlanRec <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroFPlanRec
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroFPlanRec_GotFocus()
    MuestraMensaje
    LlenaComboFecPlanRec
    OcultaMensaje
End Sub



Private Sub FiltroFPlanRec_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If
End Sub

Private Sub FiltroFReal_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroFReal <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroFReal
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroFReal_GotFocus()
    MuestraMensaje
    LlenaComboFecReal
    OcultaMensaje
End Sub

Private Sub FiltroFReal_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroFRealRec_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroFRealRec <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroFRealRec
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroFRealRec_GotFocus()
    MuestraMensaje
    LlenaComboFecRealRec
    OcultaMensaje
End Sub

Private Sub FiltroFRecTela_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroFRecTela <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroFRecTela
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroFRecTela_GotFocus()
    MuestraMensaje
    LlenaComboFRecTela
    OcultaMensaje
End Sub

Private Sub FiltroFRecTela_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroModelo_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroModelo <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroModelo
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroModelo_GotFocus()
    MuestraMensaje
    LlenaComboModelo
    OcultaMensaje
End Sub

Private Sub FiltroModelo_KeyPress(KeyAscii As Integer)


   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If


End Sub

Private Sub FiltroPedido_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroPedido <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroPedido
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroPedido_GotFocus()
    MuestraMensaje
    LlenaComboPedido
    OcultaMensaje
End Sub

Private Sub FiltroPedido_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroPrenda_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroPrenda <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroPrenda
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroPrenda_GotFocus()
    MuestraMensaje
    LlenaComboPrenda
    OcultaMensaje
End Sub

Private Sub FiltroPrenda_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroProcesos_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroProcesos <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroProcesos
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                'MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroProcesos_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroPrograma_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroPrograma <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroPrograma
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroPrograma_GotFocus()
    MuestraMensaje
    LlenaComboPrograma
    OcultaMensaje
End Sub

Private Sub FiltroPrograma_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroRealizo_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroRealizo <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroRealizo
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroRealizo_GotFocus()
    MuestraMensaje
    LlenaComboRealizo
    OcultaMensaje
End Sub

Private Sub FiltroRealizo_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroSecuencia_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroSecuencia <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroSecuencia
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroSecuencia_GotFocus()
    MuestraMensaje
    LlenaComboSecuencia
    OcultaMensaje
End Sub

Private Sub FiltroSecuencia_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroStPedido_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroStPedido <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroStPedido
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroStPedido_GotFocus()
    MuestraMensaje
    LlenaComboStPedido
    OcultaMensaje
End Sub

Private Sub FiltroStPedido_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroStProceso_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroStProceso <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroStProceso
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroStProceso_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub FiltroSTTela_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String
    
    If FiltroSTTela <> "" Then
        
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With FiltroSTTela
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else
                    
                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With
        
    End If

End Sub

Private Sub FiltroSTTela_GotFocus()
    MuestraMensaje
    LlenaComboStatusTela
    OcultaMensaje
End Sub

Private Sub FiltroSTTela_KeyPress(KeyAscii As Integer)

   If KeyAscii = 13 Then
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
End If

End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    Me.Caption = "Control de Piso"
    LlenaComboProcesos
    LlenaComboStProceso
    
    bloquea = False
    
    Grid2.Enabled = False
    Grid2.Visible = False
    Frame3.Visible = True
    Frame4.Visible = True
    cancela = 0
    Label33.Visible = False

End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set AVANCESPROD1 = Nothing
End Sub

Sub LlenaComboPedido()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta312", mi_conexion, mi_recordset, False, False)

    FiltroPedido.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF
        
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado
        
        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If

        FiltroPedido.AddItem mi_recordset("PEDIDO").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboCliente()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta313", mi_conexion, mi_recordset, False, False)

    FiltroCliente.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroCliente.AddItem mi_recordset("CLIENTE").value
        mi_recordset.MoveNext
        
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboCoord()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta314", mi_conexion, mi_recordset, False, False)

    FiltroCoord.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroCoord.AddItem mi_recordset("COORDINADO").value
        mi_recordset.MoveNext
        
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboPrenda()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta315", mi_conexion, mi_recordset, False, False)

    FiltroPrenda.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroPrenda.AddItem mi_recordset("PRENDA").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboModelo()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta316", mi_conexion, mi_recordset, False, False)

    FiltroModelo.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroModelo.AddItem mi_recordset("MODELO").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboTela()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta317", mi_conexion, mi_recordset, False, False)

    FiltroClave.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroClave.AddItem mi_recordset("TELA").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboColor()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta318", mi_conexion, mi_recordset, False, False)

    FiltroColor.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroColor.AddItem mi_recordset("COLORTELA").value
        mi_recordset.MoveNext
        
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboStatusTela()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta319", mi_conexion, mi_recordset, False, False)

    FiltroSTTela.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroSTTela.AddItem mi_recordset("STTELA").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboCantidad()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta320", mi_conexion, mi_recordset, False, False)

    FiltroCantidad.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroCantidad.AddItem mi_recordset("PRENTOT").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboFRecTela()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta321", mi_conexion, mi_recordset, False, False)

    FiltroFRecTela.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("RECTELA").value = "." Then
            FiltroFRecTela.AddItem "Vacio"
        Else
            FiltroFRecTela.AddItem mi_recordset("RECTELA").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboFEntrega()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta322", mi_conexion, mi_recordset, False, False)

    FiltroFEntrega.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        FiltroFEntrega.AddItem mi_recordset("FECENTREGA").value
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboProcesos()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta323", mi_conexion, mi_recordset, False, False)

    FiltroProcesos.Clear

    While Not mi_recordset.EOF

        FiltroProcesos.AddItem mi_recordset("PROCESO").value
        CbCveProceso.AddItem mi_recordset("CveProceso").value
        mi_recordset.MoveNext

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboStProceso()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta324", mi_conexion, mi_recordset, False, False)

    FiltroStProceso.Clear

    While Not mi_recordset.EOF
    
        If mi_recordset("STPROCESO").value = "." Then
            FiltroStProceso.AddItem "Vacio"
        Else
            FiltroStProceso.AddItem mi_recordset("STPROCESO").value
        End If
        
        mi_recordset.MoveNext

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboStPedido()
    
    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta325", mi_conexion, mi_recordset, False, False)

    FiltroStPedido.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("STPEDIDO").value = "." Then
            FiltroStPedido.AddItem "Vacio"
        Else
            FiltroStPedido.AddItem mi_recordset("STPEDIDO").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboSecuencia()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta326", mi_conexion, mi_recordset, False, False)

    FiltroSecuencia.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("SEC").value = "." Then
            FiltroSecuencia.AddItem "Vacio"
        Else
            FiltroSecuencia.AddItem mi_recordset("SEC").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboFecPlan()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta327", mi_conexion, mi_recordset, False, False)

    FiltroFPlaneada.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("FECHAPLAN").value = "01/01/1900" Then
            FiltroFPlaneada.AddItem "Vacio"
        Else
            FiltroFPlaneada.AddItem mi_recordset("FECHAPLAN").value
        End If
        
        mi_recordset.MoveNext
        
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboFecReal()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta328", mi_conexion, mi_recordset, False, False)

    FiltroFReal.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("FECHAREAL").value = "01/01/1900" Then
            FiltroFReal.AddItem "Vacio"
        Else
            FiltroFReal.AddItem mi_recordset("FECHAREAL").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboRealizo()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta329", mi_conexion, mi_recordset, False, False)

    FiltroRealizo.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("HIZO").value = "." Then
            FiltroRealizo.AddItem "Vacio"
        Else
            FiltroRealizo.AddItem mi_recordset("HIZO").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboFecPlanRec()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta330", mi_conexion, mi_recordset, False, False)

    FiltroFPlanRec.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("FECHAPLANREC").value = "01/01/1900" Then
            FiltroFPlanRec.AddItem "Vacio"
        Else
            FiltroFPlanRec.AddItem mi_recordset("FECHAPLANREC").value
        End If
        
        mi_recordset.MoveNext
        
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboFecRealRec()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta331", mi_conexion, mi_recordset, False, False)

    FiltroFRealRec.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("FECHAREALREC").value = "01/01/1900" Then
            FiltroFRealRec.AddItem "Vacio"
        Else
            FiltroFRealRec.AddItem mi_recordset("FECHAREALREC").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboPrograma()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta332", mi_conexion, mi_recordset, False, False)

    FiltroPrograma.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p <= totalRegistros Then
            DibujaBarra (p / totalRegistros)
        End If
        
        If mi_recordset("PROGRA").value = "." Then
            FiltroPrograma.AddItem "Vacio"
        Else
            FiltroPrograma.AddItem mi_recordset("PROGRA").value
        End If
        
        mi_recordset.MoveNext
        p = p + 1

    Wend

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    With Grid2

        .FixedRows = 2
        .FixedCols = 0

        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 15                  ' Número de columnas, contando la cabecera
        .Rows = 20                  ' Número de filas, contando la cabecera
        .FixedCols = 7
        .TextMatrix(0, 0) = "Datos Generales"     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "Datos Generales"
        .TextMatrix(0, 2) = "Datos Generales"
        .TextMatrix(0, 3) = "Datos Generales"
        .TextMatrix(0, 4) = "Datos Generales"
        .TextMatrix(0, 5) = "Datos Generales"
        .TextMatrix(0, 6) = "Tela"
        .TextMatrix(0, 7) = "Tela"
        .TextMatrix(0, 8) = "Tela"
        .TextMatrix(0, 9) = "Tela"
        .TextMatrix(0, 10) = ""
        .TextMatrix(0, 11) = "Fecha"
        .TextMatrix(0, 12) = "Ped."

        .ColWidth(0) = 1850          ' El ancho de la columna 0
        .ColWidth(1) = 0
        .ColWidth(2) = 2450
        .ColWidth(3) = 650
        .ColWidth(4) = 950
        .ColWidth(5) = 800
        .ColWidth(6) = 800
        .ColWidth(7) = 2100
        .ColWidth(8) = 1250
        .ColWidth(9) = 400
        .ColWidth(10) = 600
        .ColWidth(11) = 1250
        .ColWidth(12) = 500
        .ColWidth(13) = 800
        .ColWidth(14) = 750

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente

        .TextMatrix(1, 0) = "NoPedido"
        .TextMatrix(1, 1) = "Consec"
        .TextMatrix(1, 2) = "Cliente"
        .TextMatrix(1, 3) = "Coord"
        .TextMatrix(1, 4) = "Prenda"
        .TextMatrix(1, 5) = "Modelo"
        .TextMatrix(1, 6) = "Clave"
        .TextMatrix(1, 7) = Space(13) & "Color"
        .TextMatrix(1, 8) = "Fec. Rec."
        .TextMatrix(1, 9) = "St."
        .TextMatrix(1, 10) = "Cant."
        .TextMatrix(1, 11) = "Entrega"
        .TextMatrix(1, 12) = "St."
        .TextMatrix(1, 13) = "Prog."
        .TextMatrix(1, 14) = "Sec."

        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        '.ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignLeftCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignCenterCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .ColAlignment(14) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub CabeceraGridProcesos()

    Dim i       As Integer

    Dim ColTemp As Integer

    If FiltroProcesos.ListCount <> 0 Then

        For i = 0 To FiltroProcesos.ListCount - 1

            Select Case FiltroProcesos.List(i)

                Case "Prod. Term."

                    ColTemp = Grid2.Cols
                    Grid2.Cols = Grid2.Cols + 6

                    With Grid2
                        'Nombre Encabezados
                        .TextMatrix(0, ColTemp) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)    ' el número de filas se asignará dinámicamente
                        .TextMatrix(0, ColTemp + 1) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 2) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 3) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 4) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 5) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)

                        'Nombres de los campos
                        .TextMatrix(1, ColTemp) = "Cons Real"
                        .TextMatrix(1, ColTemp + 1) = "Realizo"
                        .TextMatrix(1, ColTemp + 2) = "FecPlanRec"
                        .TextMatrix(1, ColTemp + 3) = "FecRealRec"
                        .TextMatrix(1, ColTemp + 4) = "St."
                        .TextMatrix(1, ColTemp + 5) = "Comentarios"

                        ' El ancho de las columnas
                        .ColWidth(ColTemp) = 1000
                        .ColWidth(ColTemp + 1) = 2000
                        .ColWidth(ColTemp + 2) = 1250
                        .ColWidth(ColTemp + 3) = 1250
                        .ColWidth(ColTemp + 4) = 400
                        .ColWidth(ColTemp + 5) = 2500
                        .MergeCells = flexMergeFree
                        .MergeRow(0) = True

                        'Alineacion de la columna
                        .ColAlignment(ColTemp) = flexAlignLeftCenter
                        .ColAlignment(ColTemp + 1) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 2) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 3) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 4) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 5) = flexAlignLeftCenter
                        .Redraw = True

                    End With

                Case "Confección"

                    ColTemp = Grid2.Cols
                    Grid2.Cols = Grid2.Cols + 8

                    With Grid2
                        'Nombre Encabezados
                        .TextMatrix(0, ColTemp) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)    ' el número de filas se asignará dinámicamente
                        .TextMatrix(0, ColTemp + 1) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 2) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 3) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 4) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 5) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 6) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 7) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)

                        'Nombres de los campos
                        .TextMatrix(1, ColTemp) = "Cons Real"
                        .TextMatrix(1, ColTemp + 1) = "Fec. Plan"
                        .TextMatrix(1, ColTemp + 2) = "Fec. Real"
                        .TextMatrix(1, ColTemp + 3) = "Realizo"
                        .TextMatrix(1, ColTemp + 4) = "FecPlanRec"
                        .TextMatrix(1, ColTemp + 5) = "FecRealRec"
                        .TextMatrix(1, ColTemp + 6) = "St."
                        .TextMatrix(1, ColTemp + 7) = "Comentarios"

                        ' El ancho de las columnas
                        .ColWidth(ColTemp) = 1000
                        .ColWidth(ColTemp + 1) = 1250
                        .ColWidth(ColTemp + 2) = 1250
                        .ColWidth(ColTemp + 3) = 2000
                        .ColWidth(ColTemp + 4) = 1250
                        .ColWidth(ColTemp + 5) = 1250
                        .ColWidth(ColTemp + 6) = 400
                        .ColWidth(ColTemp + 7) = 2500
                        .MergeCells = flexMergeFree
                        .MergeRow(0) = True

                        'Alineacion de la columna
                        .ColAlignment(ColTemp) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 1) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 2) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 3) = flexAlignLeftCenter
                        .ColAlignment(ColTemp + 4) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 5) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 6) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 7) = flexAlignLeftCenter
                        .Redraw = True

                    End With

                Case Else

                    ColTemp = Grid2.Cols
                    Grid2.Cols = Grid2.Cols + 6

                    With Grid2
                        'Nombre Encabezados
                        .TextMatrix(0, ColTemp) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)    ' el número de filas se asignará dinámicamente
                        .TextMatrix(0, ColTemp + 1) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 2) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 3) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 4) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)
                        .TextMatrix(0, ColTemp + 5) = CbCveProceso.List(i) & " - " & FiltroProcesos.List(i)

                        'Nombres de los campos
                        .TextMatrix(1, ColTemp) = "Cons Real"
                        .TextMatrix(1, ColTemp + 1) = "Fec. Plan"
                        .TextMatrix(1, ColTemp + 2) = "Fec. Real"
                        .TextMatrix(1, ColTemp + 3) = "Realizo"
                        .TextMatrix(1, ColTemp + 4) = "St."
                        .TextMatrix(1, ColTemp + 5) = "Comentarios"

                        ' El ancho de las columnas
                        .ColWidth(ColTemp) = 1000
                        .ColWidth(ColTemp + 1) = 1250
                        .ColWidth(ColTemp + 2) = 1250
                        .ColWidth(ColTemp + 3) = 2000
                        .ColWidth(ColTemp + 4) = 400
                        .ColWidth(ColTemp + 5) = 2500
                        .MergeCells = flexMergeFree
                        .MergeRow(0) = True

                        'Alineacion de la columna
                        .ColAlignment(ColTemp) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 1) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 2) = flexAlignLeftCenter
                        .ColAlignment(ColTemp + 3) = flexAlignCenterCenter
                        .ColAlignment(ColTemp + 4) = flexAlignLeftCenter
                        .ColAlignment(ColTemp + 5) = flexAlignLeftCenter
                        .Redraw = True

                    End With

            End Select

        Next

    End If

End Sub

Private Sub cmdBuscar_Click()
    
    If bloquea = False Then
        
        bloquea = True
        Grid2.Clear
        CabeceraGrid
        Grid2.Visible = False
        Grid2.Enabled = False
        CabeceraGridProcesos
        AcumTotPrendas = 0
        
        CargaGrid
    
        If cancela = 1 Then
            Label33.Visible = False
            MsgBox "No existen datos con los criterios escogidos.", vbCritical, "Uniformes Altima"
            bloquea = False

            Exit Sub

        End If
    
        Grid2.Visible = True
        Grid2.Enabled = True
        bloquea = False
        
        Label33 = "Total de Prendas: " & AcumTotPrendas
        Label33.Visible = True
        
    End If
    
End Sub

Public Sub CargaGrid()

    Dim FECHAFORMAT As String, MyPed As String, Proc As String

    Dim r           As Integer, c As Integer, MyConsec As Integer, MyCveProceso As Integer

    Dim i           As Integer, q As Integer
    
    Query = "SELECT * FROM Vista1 AS V "
    Query = Query & "WHERE V.StatusPedido='P' "
    
    'Valida las condiciones a mostrar en la consulta
    
    If FiltroPedido <> "" Then
        Query = Query & " AND V.Pedido='" & FiltroPedido.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroCliente <> "" Then
        Query = Query & " AND V.NumCliente=" & TCliente.Text & ""
    End If
    
    '*****************************************************************************
    
    If FiltroCoord <> "" Then
        Query = Query & " AND V.Coord=" & FiltroCoord.Text & ""
    End If
    
    '*****************************************************************************
    
    If FiltroPrenda <> "" Then
        Query = Query & " AND V.TipoPrenda='" & FiltroPrenda.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroModelo <> "" Then
        Query = Query & " AND V.Modelo='" & FiltroModelo.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroClave <> "" Then
        Query = Query & " AND V.CveTela='" & FiltroClave.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroColor <> "" Then
        Query = Query & " AND V.ColorVentas='" & FiltroColor.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroSTTela <> "" Then
        Query = Query & " AND V.StatusTela='" & FiltroSTTela.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroCantidad <> "" Then
        Query = Query & " AND V.PrendasTotales=" & FiltroCantidad.Text & ""
    End If
    
    '*****************************************************************************
    
    If FiltroFRecTela <> "" Then
        If FiltroFRecTela = "Vacio" Then
            Proc = "."
            Query = Query & " AND V.FecRecTela='" & Proc & "'"
        Else
            Query = Query & " AND V.FecRecTela='" & FiltroFRecTela.Text & "'"
        End If
        
    End If
    
    '*****************************************************************************
    
    If FiltroFEntrega <> "" Then
        FECHAFORMAT = Format(FiltroFEntrega, "YYYYMMDD")
        Query = Query & " AND V.FechaEntrega='" & FECHAFORMAT & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroStPedido <> "" Then
        Query = Query & " AND V.StatusPedido='" & FiltroStPedido.Text & "'"
    End If
    
    '*****************************************************************************
    
    If FiltroProcesos <> "" Then
        Query = Query & " AND V.CveProceso=" & TCveProceso.Text & ""
    End If
    
    '*****************************************************************************
    
    If FiltroStProceso <> "" Then
        
        If FiltroStProceso = "Vacio" Then
            Proc = "."
            Query = Query & " AND V.StatusProceso=" & Proc & ""
        Else
            Query = Query & " AND V.StatusProceso=" & FiltroStProceso.Text & ""
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroSecuencia <> "" Then
        
        If FiltroSecuencia = "Vacio" Then
            Proc = "."
            Query = Query & " AND V.Secuencia='" & Proc & "'"
        Else
            Query = Query & " AND V.Secuencia='" & FiltroSecuencia.Text & "'"
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroFPlaneada <> "" Then
        
        If FiltroFPlaneada = "Vacio" Then
            FECHAFORMAT = "19000101"
            Query = Query & " AND V.FecPlaneada='" & FECHAFORMAT & "'"
        Else
            FECHAFORMAT = Format(FiltroFPlaneada, "YYYYMMDD")
            Query = Query & " AND V.FecPlaneada='" & FECHAFORMAT & "'"
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroFReal <> "" Then
        
        If FiltroFReal = "Vacio" Then
            FECHAFORMAT = "19000101"
            Query = Query & " AND V.FecReal='" & FECHAFORMAT & "'"
        Else
            FECHAFORMAT = Format(FiltroFReal, "YYYYMMDD")
            Query = Query & " AND V.FecReal='" & FECHAFORMAT & "'"
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroRealizo <> "" Then
        
        If FiltroRealizo = "Vacio" Then
            Proc = "."
            Query = Query & " AND V.Realizo='" & Proc & "'"
        Else
            Query = Query & " AND V.Realizo='" & FiltroRealizo.Text & "'"
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroFPlanRec <> "" Then
        
        If FiltroFPlanRec = "Vacio" Then
            FECHAFORMAT = "19000101"
            Query = Query & " AND V.FecPlanRec='" & FECHAFORMAT & "'"
        Else
            FECHAFORMAT = Format(FiltroFPlanRec, "YYYYMMDD")
            Query = Query & " AND V.FecPlanRec='" & FECHAFORMAT & "'"
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroFRealRec <> "" Then
        
        If FiltroFRealRec = "Vacio" Then
            FECHAFORMAT = "19000101"
            Query = Query & " AND V.FecRealRec='" & FECHAFORMAT & "'"
        Else
            FECHAFORMAT = Format(FiltroFRealRec, "YYYYMMDD")
            Query = Query & " AND V.FecRealRec='" & FECHAFORMAT & "'"
        End If
    End If
    
    '*****************************************************************************
    
    If FiltroPrograma <> "" Then
        
        If FiltroPrograma = "Vacio" Then
            Proc = "."
            Query = Query & " AND V.Programa='" & FiltroPrograma.Text & "'"
        Else
            Query = Query & " AND V.Programa='" & FiltroPrograma.Text & "'"
        End If
    End If
    
    '*****************************************************************************
    
    'Al ultimo ordenar por los siguentes criterios
    
    Query = Query & " ORDER BY V.FechaEntrega, V.Pedido, V.Programa, V.Consec"
    
    Proc = ""
    
    'Procedimiento para llenar el grid2 o tabla
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)

    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Pedido"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Consec"
    Set Label6.DataSource = mi_recordset
    Label6.DataField = "NomCliente"
    Set Label7.DataSource = mi_recordset
    Label7.DataField = "Coord"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "TipoPrenda"
    Set Label9.DataSource = mi_recordset
    Label9.DataField = "Modelo"
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "CveTela"
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "ColorVentas"
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "StatusTela"
    Set Label13.DataSource = mi_recordset
    Label13.DataField = "PrendasTotales"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "FechaEntrega"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "StatusPedido"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "CveProceso"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "StatusProceso"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "Secuencia"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "FecPlaneada"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "FecReal"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Realizo"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecPlanRec"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "FecRealRec"
    Set Label23.DataSource = mi_recordset
    Label23.DataField = "Programa"
    Set Label24.DataSource = mi_recordset
    Label24.DataField = "Comentarios"
    Set Label25.DataSource = mi_recordset
    Label25.DataField = "NoPedidoEsp"
    Set Label26.DataSource = mi_recordset
    Label26.DataField = "FecRecTela"
    Set Label48.DataSource = mi_recordset
    Label48.DataField = "ConsumoTela"

    If mi_recordset.RecordCount = 0 Then

        cancela = 1

        Exit Sub

    Else
        cancela = 0
        Grid2.Rows = 1 + 2

    End If

    'Aparece la pantalla de proceso
    
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere un momento mientra se llenan los datos."
    LbCaso.Caption = "Generando Datos Generales..."

    i = 2

    While Not mi_recordset.EOF

        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado
            
        If i < Grid2.Rows Then
            DibujaBarra (i / Grid2.Rows)
        End If
            
        If MyPed = Label4 And MyConsec = Label5 Then 'and MyCveProceso <> Label15
                
            MyPed = Label4
            MyConsec = Label5
            MyCveProceso = Label15
                
            For q = 15 To Grid2.Cols - 1

                If Trim(Mid(Grid2.TextMatrix(0, q), 1, 2)) = Label15 Then
                        
                    'Se llena la secuencia
                        
                    If Label17 = "." Then
                        Grid2.TextMatrix(i, 14) = ""
                    Else
                        Grid2.TextMatrix(i, 14) = Label17  'Secuencia
                    End If
                        
                    Proc = Mid(Grid2.TextMatrix(0, q), 5, Len(Grid2.TextMatrix(0, q)))
                        
                    Select Case Proc
                            
                        Case "Prod. Term."
                                
                            If Label48 = "0" Then
                                Grid2.TextMatrix(i, q) = ""
                            Else
                                Grid2.TextMatrix(i, q) = Label48  'Consumo Tela
                            End If
                                
                            If Label20 = "." Then
                                Grid2.TextMatrix(i, q + 1) = ""
                            Else
                                Grid2.TextMatrix(i, q + 1) = Label20 'Realizo
                            End If
                                
                            If Label21 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 2) = ""
                            Else
                                Grid2.TextMatrix(i, q + 2) = Label21 'FecPlanRec
                            End If
                                
                            If Label22 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 3) = ""
                            Else
                                Grid2.TextMatrix(i, q + 3) = Label22 'FecRealRec
                            End If
                                
                            If Label16 = "." Then
                                Grid2.TextMatrix(i, q + 4) = ""
                            Else
                                Grid2.TextMatrix(i, q + 4) = Label16 'StatusProcesos
                            End If
                                
                            If Label24 = "." Then
                                Grid2.TextMatrix(i, q + 5) = ""
                            Else
                                Grid2.TextMatrix(i, q + 5) = Label24 'Comentarios
                            End If
                                                                
                        Case "Confección"
                                
                            If Label48 = "0" Then
                                Grid2.TextMatrix(i, q) = ""
                            Else
                                Grid2.TextMatrix(i, q) = Label48 'Consumo Tela
                            End If
                            
                            If Label18 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 1) = ""
                            Else
                                Grid2.TextMatrix(i, q + 1) = Label18 'FecPlaneada
                            End If
                                
                            If Label19 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 2) = ""
                            Else
                                Grid2.TextMatrix(i, q + 2) = Label19 'FecReal
                            End If
                                
                            If Label20 = "." Then
                                Grid2.TextMatrix(i, q + 3) = ""
                            Else
                                Grid2.TextMatrix(i, q + 3) = Label20 'Realizo
                            End If
                                
                            If Label21 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 4) = ""
                            Else
                                Grid2.TextMatrix(i, q + 4) = Label21 'FecPlanRec
                            End If
                                
                            If Label22 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 5) = ""
                            Else
                                Grid2.TextMatrix(i, q + 5) = Label22 'FecRealRec
                            End If
                                
                            If Label16 = "." Then
                                Grid2.TextMatrix(i, q + 6) = ""
                            Else
                                Grid2.TextMatrix(i, q + 6) = Label16 'StatusProcesos
                            End If
                                
                            If Label24 = "." Then
                                Grid2.TextMatrix(i, q + 7) = ""
                            Else
                                Grid2.TextMatrix(i, q + 7) = Label24 'Comentarios
                            End If
                                
                        Case Else
                                
                            If Label48 = "0" Then
                                Grid2.TextMatrix(i, q) = ""
                            Else
                                Grid2.TextMatrix(i, q) = Label48 'Consumo Tela
                            End If
                            
                            If Label18 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 1) = ""
                            Else
                                Grid2.TextMatrix(i, q + 1) = Label18 'FecPlaneada
                            End If
                            
                            If Label19 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 2) = ""
                            Else
                                Grid2.TextMatrix(i, q + 2) = Label19 'FecReal
                            End If
                                
                            If Label20 = "." Then
                                Grid2.TextMatrix(i, q + 3) = ""
                            Else
                                Grid2.TextMatrix(i, q + 3) = Label20 'Realizo
                            End If
                                
                            If Label16 = "." Then
                                Grid2.TextMatrix(i, q + 4) = ""
                            Else
                                Grid2.TextMatrix(i, q + 4) = Label16 'StatusProcesos
                            End If
                                
                            If Label24 = "." Then
                                Grid2.TextMatrix(i, q + 5) = ""
                            Else
                                Grid2.TextMatrix(i, q + 5) = Label24 'Comentarios
                            End If
                
                    End Select
                        
                    Exit For
                    
                Else
                    Proc = Mid(Grid2.TextMatrix(0, q), 5, Len(Grid2.TextMatrix(0, q)))
                        
                    Select Case Proc
    
                        Case "Prod. Term."
                            q = q + 5

                        Case "Confección"
                            q = q + 7

                        Case Else
                            q = q + 5
                    End Select
                    
                End If
                    
            Next
            
        Else
                
            Grid2.TextMatrix(i, 0) = Label4 & "," & Label25 'NoPedido y especiales
            Grid2.TextMatrix(i, 1) = Label5  'Consec
            Grid2.TextMatrix(i, 2) = Label6  'Cliente
            Grid2.TextMatrix(i, 3) = Label7  'Coord
            Grid2.TextMatrix(i, 4) = Label8  'Prenda
            Grid2.TextMatrix(i, 5) = Label9  'Modelo
            Grid2.TextMatrix(i, 6) = Label10  'Clave
            Grid2.TextMatrix(i, 7) = Label11  'Color
                
            If Label26 = "." Then
                Grid2.TextMatrix(i, 8) = ""
            Else
                Grid2.TextMatrix(i, 8) = Label26  'FecRecTela
            End If
                
            Grid2.TextMatrix(i, 9) = Label12  'Status tela
            Grid2.TextMatrix(i, 10) = Label13  'Prenda totales Cantidad
                
            'Sumamos la Columna "Prendas totales Cantidad"
                
          AcumTotPrendas = AcumTotPrendas + Label13
                
            Grid2.TextMatrix(i, 11) = Label14  'Fecha Entrega
            Grid2.TextMatrix(i, 12) = Label30  'Status Pedido
            Grid2.TextMatrix(i, 13) = Label23  'Programa
                
            MyPed = Label4
            MyConsec = Label5
            MyCveProceso = Label15
                
            For q = 15 To Grid2.Cols - 1

                If Trim(Mid(Grid2.TextMatrix(0, q), 1, 2)) = Label15 Then
                        
                    'Se llena la secuencia
                        
                    If Label17 = "." Then
                        Grid2.TextMatrix(i, 14) = ""
                    Else
                        Grid2.TextMatrix(i, 14) = Label17  'Secuencia
                    End If
                        
                    Proc = Mid(Grid2.TextMatrix(0, q), 5, Len(Grid2.TextMatrix(0, q)))
                        
                    Select Case Proc
                            
                        Case "Prod. Term."
                                
                            If Label48 = "0" Then
                                Grid2.TextMatrix(i, q) = ""
                            Else
                                Grid2.TextMatrix(i, q) = Label48  'Consumo Tela
                            End If
                            
                            If Label20 = "." Then
                                Grid2.TextMatrix(i, q + 1) = ""
                            Else
                                Grid2.TextMatrix(i, q + 1) = Label20 'Realizo
                            End If
                                
                            If Label21 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 2) = ""
                            Else
                                Grid2.TextMatrix(i, q + 2) = Label21 'FecPlanRec
                            End If
                                
                            If Label22 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 3) = ""
                            Else
                                Grid2.TextMatrix(i, q + 3) = Label22 'FecRealRec
                            End If
                                
                            If Label16 = "." Then
                                Grid2.TextMatrix(i, q + 4) = ""
                            Else
                                Grid2.TextMatrix(i, q + 4) = Label16 'StatusProcesos
                            End If
                                
                            If Label24 = "." Then
                                Grid2.TextMatrix(i, q + 5) = ""
                            Else
                                Grid2.TextMatrix(i, q + 5) = Label24 'Comentarios
                            End If
                                                                
                        Case "Confección"
                                
                            If Label48 = "0" Then
                                Grid2.TextMatrix(i, q) = ""
                            Else
                                Grid2.TextMatrix(i, q) = Label48 'Consumo Tela
                            End If
                                
                            If Label18 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 1) = ""
                            Else
                                Grid2.TextMatrix(i, q + 1) = Label18 'FecPlaneada
                            End If
                                
                            If Label19 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 2) = ""
                            Else
                                Grid2.TextMatrix(i, q + 2) = Label19 'FecReal
                            End If
                                
                            If Label20 = "." Then
                                Grid2.TextMatrix(i, q + 3) = ""
                            Else
                                Grid2.TextMatrix(i, q + 3) = Label20 'Realizo
                            End If
                                
                            If Label21 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 4) = ""
                            Else
                                Grid2.TextMatrix(i, q + 4) = Label21 'FecPlanRec
                            End If
                                
                            If Label22 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 5) = ""
                            Else
                                Grid2.TextMatrix(i, q + 5) = Label22 'FecRealRec
                            End If
                                
                            If Label16 = "." Then
                                Grid2.TextMatrix(i, q + 6) = ""
                            Else
                                Grid2.TextMatrix(i, q + 6) = Label16 'StatusProcesos
                            End If
                                
                            If Label24 = "." Then
                                Grid2.TextMatrix(i, q + 7) = ""
                            Else
                                Grid2.TextMatrix(i, q + 7) = Label24 'Comentarios
                            End If
                                
                        Case Else
                                
                            If Label48 = "0" Then
                                Grid2.TextMatrix(i, q) = ""
                            Else
                                Grid2.TextMatrix(i, q) = Label48 'Consumo Tela
                            End If
                                
                            If Label18 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 1) = ""
                            Else
                                Grid2.TextMatrix(i, q + 1) = Label18 'FecPlaneada
                            End If
                                
                            If Label19 = "01/01/1900" Then
                                Grid2.TextMatrix(i, q + 2) = ""
                            Else
                                Grid2.TextMatrix(i, q + 2) = Label19 'FecReal
                            End If
                                
                            If Label20 = "." Then
                                Grid2.TextMatrix(i, q + 3) = ""
                            Else
                                Grid2.TextMatrix(i, q + 3) = Label20 'Realizo
                            End If
                                
                            If Label16 = "." Then
                                Grid2.TextMatrix(i, q + 4) = ""
                            Else
                                Grid2.TextMatrix(i, q + 4) = Label16 'StatusProcesos
                            End If
                                
                            If Label24 = "." Then
                                Grid2.TextMatrix(i, q + 5) = ""
                            Else
                                Grid2.TextMatrix(i, q + 5) = Label24 'Comentarios
                            End If
                
                    End Select
                        
                    Exit For
                    
                Else
                    Proc = Mid(Grid2.TextMatrix(0, q), 5, Len(Grid2.TextMatrix(0, q)))
                        
                    Select Case Proc

                        Case "Prod. Term."
                            q = q + 5

                        Case "Confección"
                            q = q + 7

                        Case Else
                            q = q + 5
                    End Select
                    
                End If
                    
            Next
                
            If i Mod 2 <> 0 Then
                'Impar
                r = i
                c = 0
                Grid2.ROW = r: Grid2.col = c: Grid2.ColSel = Grid2.Cols - 1
                Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
            Else
                'Par
            End If
                
        End If
            
        mi_recordset.MoveNext
            
        If Label4 <> "" And Label5 <> "" Then
            If MyPed = Label4 And MyConsec = Label5 Then
                    
            Else
                Grid2.Rows = Grid2.Rows + 1
                i = i + 1
            End If
        End If
            
    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
        
    If FiltroProcesos <> "" Then
        
        For q = 15 To Grid2.Cols - 1
                
            Proc = Trim(Mid(Grid2.TextMatrix(0, q), 5, Len(Grid2.TextMatrix(0, q))))
                
            If Proc = FiltroProcesos Then
                       
                Select Case Proc

                    Case "Prod. Term."
                        q = q + 5

                    Case "Confección"
                        q = q + 7

                    Case Else
                        q = q + 5
                End Select
                    
            Else
                    
                Select Case Proc
                        
                    Case "Prod. Term."
                            
                        Grid2.ColWidth(q) = 0    'Consumo Tela
                        Grid2.ColWidth(q + 1) = 0  'Realizo
                        Grid2.ColWidth(q + 2) = 0  'FecPlanRec
                        Grid2.ColWidth(q + 3) = 0  'FecRealRec
                        Grid2.ColWidth(q + 4) = 0  'StatusProcesos
                        Grid2.ColWidth(q + 5) = 0  'Comentarios
                        q = q + 5
                            
                    Case "Confección"
                            
                        Grid2.ColWidth(q) = 0    'Consumo Tela
                        Grid2.ColWidth(q + 1) = 0  'FecPlaneada
                        Grid2.ColWidth(q + 2) = 0  'FecReal
                        Grid2.ColWidth(q + 3) = 0  'Realizo
                        Grid2.ColWidth(q + 4) = 0  'FecPlanRec
                        Grid2.ColWidth(q + 5) = 0  'FecRealRec
                        Grid2.ColWidth(q + 6) = 0  'StatusProcesos
                        Grid2.ColWidth(q + 7) = 0  'Comentarios
                        q = q + 7
                            
                    Case Else
                            
                        Grid2.ColWidth(q) = 0    'Consumo Tela
                        Grid2.ColWidth(q + 1) = 0  'FecPlaneada
                        Grid2.ColWidth(q + 2) = 0  'FecReal
                        Grid2.ColWidth(q + 3) = 0  'Realizo
                        Grid2.ColWidth(q + 4) = 0  'StatusProcesos
                        Grid2.ColWidth(q + 5) = 0  'Comentarios
                        q = q + 5
                            
                End Select
                    
            End If
                
        Next

    End If

    'DesAoarece la pantalla de proceso
    FProceso.Visible = False

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Set mi_conexion = Nothing
    Unload Me
End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de Porcentaje
     
    Dim strPorcentaje As String

    If Porcentaje < 0 Or Porcentaje > 100 Then

        Exit Sub

    End If

    strPorcentaje = Format(Porcentaje, "#0 %")
    lblBarra.Width = Porcentaje * lblfondo.Width

    DoEvents
    lblPercentUp.Caption = strPorcentaje

    DoEvents
    lblPercentDown.Caption = strPorcentaje

    DoEvents
End Sub

Private Sub Set_Barra()

    'Procedimiento que va llenando las barras
    
    With lblPercentDown
        .Top = 0
        .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
        .ForeColor = lblBarra.BackColor
        .Height = lblfondo.Height
    End With

    With lblPercentUp
        .Top = lblPercentDown.Top
        .Left = lblPercentDown.Left
        .Height = lblPercentDown.Height
        .Width = lblPercentDown.Width
        .ForeColor = lblfondo.BackColor
    End With

    With lblBarra
        .Top = lblfondo.Top
        .Left = lblfondo.Left
        .Width = 0
        .Height = lblfondo.Height
        .ZOrder 0
    End With

    DibujaBarra 0
End Sub

Private Sub FiltroProcesos_Validate(KeepFocus As Boolean)
    
    If FiltroProcesos <> "" Then
        
        'Consulta para traer los datos de acuerdo a los & _
         procesos que haya en la BD
    
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta333 '" & FiltroProcesos.Text & "'", mi_conexion, mi_recordset, False, False)
    
        If Not mi_recordset.EOF Then
            TCveProceso.Text = mi_recordset("CveProceso").value
        Else
            MsgBox "El proceso que selecciono no existe", vbCritical, "Uniformes Altima"
            KeepFocus = True
            TCveProceso.Text = ""
        End If
    
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub FiltroCliente_Validate(KeepFocus As Boolean)
    
    If FiltroCliente <> "" Then
        'Consulta para traer los datos de acuerdo a los & _
         procesos que haya en la BD
    
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta334 '" & FiltroCliente.Text & "'", mi_conexion, mi_recordset, False, False)
    
        If Not mi_recordset.EOF Then
            TCliente.Text = mi_recordset("NumCliente").value
        Else
            MsgBox "El Cliente que selecciono no existe", vbCritical, "Uniformes Altima"
            KeepFocus = True
            TCliente.Text = ""
        End If
    
        mi_recordset.Close
        Set mi_recordset = Nothing
    
    End If

End Sub

Public Sub MuestraMensaje()

    'Aparece la Pantalla de Proceso
    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento mientras se llena el combo."
    LbCaso.Caption = "Cargando..."
    'Entra al procedimiento
    Set_Barra
   
End Sub

Public Sub OcultaMensaje()

    'DesAparece la Pantalla de Proceso
    FProceso.Visible = False
    
End Sub

