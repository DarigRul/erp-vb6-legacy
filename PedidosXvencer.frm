VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PedidoXVencer 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   8550
   ClientLeft      =   1500
   ClientTop       =   840
   ClientWidth     =   11880
   Icon            =   "PedidosXvencer.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton ExportarExcel 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Exportar"
      Height          =   735
      Left            =   8880
      MouseIcon       =   "PedidosXvencer.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "PedidosXvencer.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Modificar el Registro"
      Top             =   360
      Width           =   855
   End
   Begin VB.ComboBox ComboProcesos 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "PedidosXvencer.frx":AD9E
      Left            =   3240
      List            =   "PedidosXvencer.frx":ADCC
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   480
      Width           =   2895
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   10200
      TabIndex        =   2
      Top             =   -120
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.CommandButton cmdCancelar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cancelar"
      Height          =   735
      Left            =   7680
      MouseIcon       =   "PedidosXvencer.frx":AE56
      MousePointer    =   99  'Custom
      Picture         =   "PedidosXvencer.frx":B160
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Cancelar"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10080
      MouseIcon       =   "PedidosXvencer.frx":B46A
      MousePointer    =   99  'Custom
      Picture         =   "PedidosXvencer.frx":B774
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir de la Ventana"
      Top             =   360
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6240
      Left            =   0
      TabIndex        =   3
      Top             =   1680
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11007
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "PedidosXvencer.frx":BA7E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FProceso"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).ControlCount=   5
      Begin VB.Frame Frame2 
         BackColor       =   &H00808080&
         Height          =   3375
         Left            =   2880
         TabIndex        =   57
         Top             =   840
         Width           =   5175
         Begin MSComCtl2.MonthView FVencer 
            Height          =   2370
            Left            =   2280
            TabIndex        =   58
            Top             =   840
            Width           =   2595
            _ExtentX        =   4577
            _ExtentY        =   4180
            _Version        =   393216
            ForeColor       =   -2147483630
            BackColor       =   8421504
            Appearance      =   1
            MonthBackColor  =   12632256
            StartOfWeek     =   172818433
            TitleForeColor  =   8421504
            CurrentDate     =   39415
         End
         Begin MSComCtl2.DTPicker FActual 
            Height          =   315
            Left            =   240
            TabIndex        =   59
            TabStop         =   0   'False
            Top             =   840
            Width           =   1695
            _ExtentX        =   2990
            _ExtentY        =   556
            _Version        =   393216
            Format          =   172818433
            CurrentDate     =   39083
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "PedidosXvencer.frx":BA9A
            TabIndex        =   60
            Top             =   600
            Width           =   1695
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
            Height          =   255
            Left            =   2280
            OleObjectBlob   =   "PedidosXvencer.frx":BB06
            TabIndex        =   61
            Top             =   600
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "PedidosXvencer.frx":BB6E
            TabIndex        =   62
            Top             =   120
            Width           =   4695
         End
         Begin VB.Label Label30 
            Alignment       =   2  'Center
            BackColor       =   &H00808080&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   255
            Left            =   240
            TabIndex        =   48
            Top             =   120
            Width           =   5175
         End
      End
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
         Left            =   3480
         TabIndex        =   50
         Top             =   1440
         Visible         =   0   'False
         Width           =   3135
         Begin VB.PictureBox lblfondo 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "PedidosXvencer.frx":BC06
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   53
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
               TabIndex        =   54
               Top             =   0
               Width           =   735
            End
         End
         Begin VB.PictureBox lblBarra 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C00000&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "PedidosXvencer.frx":D998
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   51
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
               TabIndex        =   52
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "PedidosXvencer.frx":F72A
            TabIndex        =   55
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "PedidosXvencer.frx":F796
            TabIndex        =   56
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3600
         Left            =   6960
         TabIndex        =   15
         Top             =   2040
         Visible         =   0   'False
         Width           =   4155
         Begin VB.Label Label3 
            Caption         =   "Label3"
            Height          =   375
            Left            =   240
            TabIndex        =   63
            Top             =   3120
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   375
            Left            =   480
            TabIndex        =   46
            Top             =   4200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1320
            TabIndex        =   45
            Top             =   4440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1320
            TabIndex        =   44
            Top             =   4200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1320
            TabIndex        =   43
            Top             =   3960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   360
            TabIndex        =   42
            Top             =   2760
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   41
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   375
            Left            =   1320
            TabIndex        =   40
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   375
            Left            =   1320
            TabIndex        =   39
            Top             =   3240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   375
            Left            =   1320
            TabIndex        =   38
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   1320
            TabIndex        =   37
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   36
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   35
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   34
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   33
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   32
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   31
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   30
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   29
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   28
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   27
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   26
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   25
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   24
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   23
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   22
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   21
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   20
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   19
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   18
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   17
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   16
            Top             =   1560
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6240
         Left            =   0
         TabIndex        =   49
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   11007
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
         MouseIcon       =   "PedidosXvencer.frx":F7FC
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6240
         Left            =   0
         Picture         =   "PedidosXvencer.frx":F95E
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "PedidosXvencer.frx":33E94
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   47
      Top             =   8280
      Width           =   11880
      _ExtentX        =   20955
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "07/11/2015"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15293
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "05:53 p.m."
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
   Begin VB.Label Label44 
      Caption         =   "Label44"
      Height          =   255
      Left            =   10560
      TabIndex        =   13
      Top             =   -120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label43 
      Caption         =   "Label43"
      Height          =   255
      Left            =   240
      TabIndex        =   12
      Top             =   480
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label41 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Final"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6120
      TabIndex        =   11
      Top             =   960
      Width           =   1455
   End
   Begin VB.Label Label40 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Inicial"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2400
      TabIndex        =   10
      Top             =   960
      Width           =   1575
   End
   Begin VB.Label Label39 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00004000&
      Height          =   255
      Left            =   6120
      TabIndex        =   9
      Top             =   1320
      Width           =   3855
   End
   Begin VB.Label Label38 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H8000000D&
      Height          =   255
      Left            =   2400
      TabIndex        =   8
      Top             =   1320
      Width           =   3495
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   0
      TabIndex        =   7
      Top             =   480
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   240
      TabIndex        =   6
      Top             =   360
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2400
      TabIndex        =   5
      Top             =   480
      Width           =   975
   End
   Begin VB.Image Image7 
      Height          =   975
      Left            =   120
      Picture         =   "PedidosXvencer.frx":340C8
      Stretch         =   -1  'True
      Top             =   480
      Width           =   2025
   End
End
Attribute VB_Name = "PedidoXVencer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** AVANCE PRODUCCION ********************************'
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

Dim rst, rcd As ADODB.Recordset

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

Dim RegTot             As Double

Dim FechaActual        As String, FechaVencer As String

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    Me.Show 'vbModal
End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    Me.Caption = "Pedidos a Vencer"

    LlenaComboProcesos
    Grid2.Enabled = False
    Grid2.Visible = False
    Frame2.Visible = False
    FActual = Date
    FVencer.value = DateAdd("D", 8, FActual)
    Text1.Text = ""
    Text1.MaxLength = 4
    ExportarExcel.Enabled = False
    cmdCancelar.Enabled = False
    Label38.Visible = False
    Label39.Visible = False
    Label40.Visible = False
    Label41.Visible = False
    
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set PedidoXVencer = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long

    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 16                  ' Número de columnas, contando la cabecera
        .Rows = 30                  ' Número de filas, contando la cabecera
        .FixedCols = 10
        .TextMatrix(0, 0) = "DATOS GENERALES"     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "DATOS GENERALES"
        .TextMatrix(0, 4) = "DATOS GENERALES"
        .TextMatrix(0, 5) = "DATOS GENERALES"
        .TextMatrix(0, 6) = "TELA"
        .TextMatrix(0, 7) = "TELA"
        .TextMatrix(0, 8) = "TELA"
        .TextMatrix(0, 9) = "TELA"
        .TextMatrix(0, 10) = UCase(ComboProcesos.Text)
        .TextMatrix(0, 11) = UCase(ComboProcesos.Text)
        .TextMatrix(0, 12) = UCase(ComboProcesos.Text)
        .TextMatrix(0, 13) = UCase(ComboProcesos.Text)
        .TextMatrix(0, 14) = "FECHA"
        .TextMatrix(0, 15) = "DÍAS"

        .ColWidth(0) = 1900          ' El ancho de la columna 0
        .ColWidth(1) = 0
        .ColWidth(2) = 2500
        .ColWidth(3) = 800
        .ColWidth(4) = 900
        .ColWidth(5) = 800
        .ColWidth(6) = 800
        .ColWidth(7) = 2500
        .ColWidth(8) = 700
        .ColWidth(9) = 500
        .ColWidth(10) = 1250
        .ColWidth(11) = 1250
        .ColWidth(12) = 1200
        .ColWidth(13) = 1500
        .ColWidth(14) = 1250
        .ColWidth(15) = 1300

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
        .TextMatrix(1, 8) = "Cant."
        .TextMatrix(1, 9) = "St."
        .TextMatrix(1, 10) = "Fec.Plan"
        .TextMatrix(1, 11) = "Fec.Real"
        .TextMatrix(1, 12) = "Realizo"
        .TextMatrix(1, 13) = "Comentarios"
        .TextMatrix(1, 14) = "Entrega"
        .TextMatrix(1, 15) = "Disponibles"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignLeftCenter
        '.ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignLeftCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignLeftCenter
        .ColAlignment(13) = flexAlignLeftCenter
        .ColAlignment(14) = flexAlignCenterCenter
        .ColAlignment(15) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub FVencer_DateDblClick(ByVal DateDblClicked As Date)

    Dim i As Integer, a As Integer, RegTot As Integer, Conteo As Integer

    Dim Fecha, fecha1, fecha2 As String
    
    FechaVencer = FVencer
    Frame2.Visible = False
    
    CabeceraGrid

    FechaVencer = FVencer
    FechaVencer = Format(FechaVencer, "dd/mm/yyyy")
    FechaActual = FActual
    FechaActual = Format(FechaActual, "dd/mm/yyyy")
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta671 '" & Format(FechaActual, "yyyymmdd") & "','" & Format(FechaVencer, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
    
    'Aparece la Pantalla de Proceso
    
    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento..."
    LbCaso.Caption = "Ejecutando petición..."
    Set_Barra
    
    RegTot = mi_recordset.RecordCount
    
    'Valida si el resultado es verdadero envia un mensaje de error
    
    If Not mi_recordset.EOF Then
        
        i = 2
        a = 0
        Conteo = 1

        While Not mi_recordset.EOF
            
            'Barra de Estado del porcentaje que se & _
             va recorriendo de acuerdo al guardado

            If Conteo <= RegTot Then
                DibujaBarra (Conteo / RegTot)
            End If
            
            ' Consulta para traer los registros que la fecha Real sea en blanco
            Set rcd = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta672 '" & mi_recordset("NoPedido").value & "'," & Text1.Text, mi_conexion, rcd, False, False)

            'almacena los campos
            Set Label2.DataSource = rcd
            Label2.DataField = "NoPedido"
            Set Label3.DataSource = rcd
            Label3.DataField = "NomCliente"
            Set Label4.DataSource = rcd
            Label4.DataField = "Consec"
            Set Label5.DataSource = rcd
            Label5.DataField = "Coord"
            Set Label14.DataSource = rcd
            Label14.DataField = "TipoPrenda"
            Set Label15.DataSource = rcd
            Label15.DataField = "Modelo"
            Set Label31.DataSource = rcd
            Label31.DataField = "CveTela"
            Set Label16.DataSource = rcd
            Label16.DataField = "ColorVentas"
            Set Label17.DataSource = rcd
            Label17.DataField = "StatusTela"
            Set Label18.DataSource = rcd
            Label18.DataField = "PrendasTotales"
            Set Label32.DataSource = rcd
            Label32.DataField = "FecPlaneada"
            Set Label19.DataSource = rcd
            Label19.DataField = "FecReal"
            Set Label21.DataSource = rcd
            Label21.DataField = "Realizo"
            Set Label22.DataSource = rcd
            Label22.DataField = "Comentarios"
            Set Label33.DataSource = mi_recordset
            Label33.DataField = "FechaEntrega"
            Set Label34.DataSource = rcd
            Label34.DataField = "NoPedidoEsp"
            
            If rcd.RecordCount = 0 Then
                
            Else
                a = a + rcd.RecordCount
                Grid2.Rows = a + 2
            End If

            While Not rcd.EOF

                If IsDate(rcd("FecPlaneada").value) Then
                    Fecha = Format$(rcd("FecPlaneada").value, "DD/MM/YYYY")
                Else
                    Grid2.TextMatrix(i, 10) = ""
                End If

                If IsDate(rcd("FecReal").value) Then
                    fecha1 = Format$(rcd("FecReal").value, "DD/MM/YYYY")
                Else
                    Grid2.TextMatrix(i, 11) = ""
                End If

                Grid2.TextMatrix(i, 0) = Label2 & "," & Label34 'NoPedido y especiales
                Grid2.TextMatrix(i, 1) = Label4  'Consec
                Grid2.TextMatrix(i, 2) = Label3
                Grid2.TextMatrix(i, 3) = Label5  'Coord
                Grid2.TextMatrix(i, 4) = Label14  'Prenda
                Grid2.TextMatrix(i, 5) = Label15  'Modelo
                Grid2.TextMatrix(i, 6) = Label31  'Clave
                Grid2.TextMatrix(i, 7) = Label16  'Color
                Grid2.TextMatrix(i, 9) = Label17  'Status tela
                Grid2.TextMatrix(i, 8) = Label18  'Prenda totalaes Cantidad

                If Label32 = "01/01/1900" Then
                    Grid2.TextMatrix(i, 10) = ""
                Else
                    Grid2.TextMatrix(i, 10) = Label32  'Fecha planeada
                End If

                If Label19 = "01/01/1900" Then
                    Grid2.TextMatrix(i, 11) = ""  'Fecha real
                Else
                    Grid2.TextMatrix(i, 11) = Label19  'Fecha real

                End If

                Grid2.TextMatrix(i, 12) = Label21 'realizo

                If Grid2.TextMatrix(i, 12) = "." Then
                    Grid2.TextMatrix(i, 12) = ""
                End If

                Grid2.TextMatrix(i, 13) = Label22  'comentarios

                If Grid2.TextMatrix(i, 13) = "." Then
                    Grid2.TextMatrix(i, 13) = ""
                End If

                Grid2.TextMatrix(i, 14) = Label33   'Fecha Entrega

                If Grid2.TextMatrix(i, 14) = "." Then
                    Grid2.TextMatrix(i, 14) = ""
                End If
                
                Grid2.TextMatrix(i, 15) = DateDiff("d", FActual, Label33)

                If i Mod 2 <> 0 Then

                    Dim r As Integer, c As Integer

                    'Impar
                    r = i
                    c = 0
                    Grid2.ROW = r: Grid2.col = c: Grid2.ColSel = Grid2.Cols - 1
                    Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
                Else
                    'Par
                End If

                rcd.MoveNext
                i = i + 1

            Wend
            
            rcd.Close
            Set rcd = Nothing
        
            Conteo = Conteo + 1
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If a = 0 Then
            
            MsgBox "El rango de fechas no contiene Informacion" & vbCrLf & "¡Por favor realice otra petición!", vbCritical, "Uniformes Altima"
            Text1.Text = ""
            ComboProcesos.Locked = False
            LlenaComboProcesos
            ExportarExcel.Enabled = False
            cmdCancelar.Enabled = False
            Grid2.Clear
            Grid2.Enabled = False
            Grid2.Visible = False
            Label38.Visible = False
            Label39.Visible = False
            Label40.Visible = False
            Label41.Visible = False
        Else
        
            Grid2.Enabled = True
            Grid2.Visible = True
            Grid2.SetFocus
            Frame2.Visible = False
            Label40.Visible = True
            Label41.Visible = True
            Label38 = Format(FActual, "long Date")
            Label39 = Format(FVencer, "long Date")
            Label38.Visible = True
            Label39.Visible = True
            ComboProcesos.Locked = True
            cmdCancelar.Enabled = True
            ExportarExcel.Enabled = True
        End If

    Else
        MsgBox "El rango de fechas no contiene Informacion" & vbCrLf & "¡Por favor realice otra petición!", vbCritical, "Uniformes Altima"
        Text1.Text = ""
        ComboProcesos.Locked = False
        LlenaComboProcesos
        cmdCerrar.Enabled = True
        ExportarExcel.Enabled = False
        cmdCancelar.Enabled = False
        Grid2.Clear
        Grid2.Enabled = False
        Grid2.Visible = False
        Label38.Visible = False
        Label39.Visible = False
        Label40.Visible = False
        Label41.Visible = False
    End If
    
    FProceso.Visible = False
    
End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)

    'copiar y pegar en un flexgrid
    Dim s As String

    Dim i As Integer, J As Integer

    'Dim a As Integer, b As Integer

    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0

            ' Paste
        Case vbKeyV And Shift = 2 'Control + V
            s = Clipboard.GetText
            s = Replace(s, vbCrLf, vbCr)
            Grid2.Clip = s
            KeyCode = 0

            ' Cut
        Case vbKeyX And Shift = 2 'Control + X
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato de excel las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                        Grid2.TextMatrix(i, J) = ""
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0
    End Select

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub ExportarExcel_Click()

    Dim xlsApp    As Object

    Dim xlsWkBook As Object

    Dim xlsWkHoja As Object

    Dim iFila     As Integer, IColumna As Integer
    
    'Creamos el objeto de instancia de Excel y sus propiedades
    Set xlsApp = CreateObject("Excel.Application")
    Set xlsWkBook = xlsApp.Workbooks.Add
    Set xlsWkHoja = xlsWkBook.Worksheets(1)

    '    'Desplgamos y abrimos el doc. de excel y los controles
    '    xlsApp.Visible = True
    '    xlsApp.UserControl = True
    
    'Poner los margenes al doc. de excel
    With xlsApp.ActiveSheet.PageSetup
        '.Orientation = xlLandscape
        .Orientation = xlLandscape
        .LeftMargin = .Application.CentimetersToPoints(0)
        .RightMargin = .Application.CentimetersToPoints(0)
        .TopMargin = .Application.CentimetersToPoints(0)
        .BottomMargin = .Application.CentimetersToPoints(0)
        .Zoom = 80
    End With
    
    'Aparece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere mientras se exporta el documento a excel."
    LbCaso.Caption = "Exportando..."
    'RegTot = Grid2.Rows - 1
    
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    For iFila = 1 To Grid2.Rows - 1
            
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If iFila < Grid2.Rows Then
            DibujaBarra (iFila / Grid2.Rows)
        End If
        
        For IColumna = 0 To Grid2.Cols - 1
            xlsWkHoja.Cells(iFila + 1, IColumna + 1) = Grid2.TextMatrix(iFila, IColumna) 'Agregamos el dato del grid a la celda de excel
            xlsWkHoja.Cells(iFila + 1, IColumna + 1).HorizontalAlignment = 3 'Centrar la celda horizontalmente
            xlsWkHoja.Cells(iFila + 1, IColumna + 1).VerticalAlignment = 2 'Centrar la celda verticalmente
            xlsWkHoja.Cells(iFila + 1, IColumna + 1).Borders.LineStyle = 1 'Estilo del borde y linea
            
        Next IColumna
    Next iFila

    '    xlsWkHoja.Rows(Celda).Insert Shift:=xlDown

    'Automatiza el ancho y largo de las celdas
    xlsApp.Selection.CurrentRegion.Columns.AutoFit
    xlsApp.Selection.CurrentRegion.Rows.AutoFit
    
    'Esta intruccion nos sirve para agregar columnas o filas _
     en nuestra hoja de excel
    'xlsWkHoja.Columns(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    xlsWkHoja.Rows(1).Insert Shift:=xlDown
    
    '    'Hacemos nuestro encabezado
    'IColumna = (Grid2.Cols) - grid
    iFila = Abs(IColumna / 2)
    xlsWkHoja.Cells(1, iFila) = "Pedidos A Vencer"
    xlsWkHoja.Cells(1, iFila).HorizontalAlignment = 3
    xlsWkHoja.Cells(1, iFila).VerticalAlignment = 2

    xlsWkHoja.Cells(3, 2) = "Proceso:"
    xlsWkHoja.Cells(3, 3) = ComboProcesos.Text
    xlsWkHoja.Cells(3, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 2).VerticalAlignment = 2
    xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
    xlsWkHoja.Cells(4, 2 + 5) = "Fecha Actual:"
    xlsWkHoja.Cells(4, 3 + 5) = Label38
    xlsWkHoja.Cells(4, 2 + 5).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, 2 + 5).VerticalAlignment = 2
    'xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    'xlsWkHoja.Cells(3, 3).VerticalAlignment = 2

    xlsWkHoja.Cells(4, IColumna - 2) = "Fecha a Vencer:"
    xlsWkHoja.Cells(4, IColumna - 1) = Label39
    xlsWkHoja.Cells(4, IColumna - 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, IColumna - 2).VerticalAlignment = 2
    xlsWkHoja.Cells(4, IColumna - 1).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, IColumna - 1).VerticalAlignment = 2

    'xlsWkHoja.Cells(5, IColumna) = "Corte"
    
    'Desplgamos y abrimos el doc. de excel y los controles
    xlsApp.Visible = True
    xlsApp.UserControl = True
    
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    FProceso.Visible = False
    
    MsgBox "El proceso ha sido efectuado satisfactoriamente" & vbCrLf & vbCrLf & "        Verifique su documento exportado", vbInformation + vbOKOnly, "Uniformes Altima"

End Sub

Private Sub cmdCancelar_Click()

    'Si se desea Cancelar se cambian las propiedades de los controles
    If MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        Text1.Text = ""
        ComboProcesos.Locked = False
        LlenaComboProcesos
        cmdCerrar.Enabled = True
        ExportarExcel.Enabled = False
        cmdCancelar.Enabled = False
        Grid2.Clear
        Grid2.Enabled = False
        Grid2.Visible = False
        Frame2.Visible = False
        Label38.Visible = False
        Label39.Visible = False
        Label40.Visible = False
        Label41.Visible = False
    End If

End Sub

Private Sub cmdCerrar_Click()

    If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Cierra la conexion de la bd y la ventana
        mi_conexion.Close
        Set mi_conexion = Nothing
        Unload Me
    End If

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

Sub LlenaComboProcesos()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ComboProcesosAutorizados " & oUsuario.UsuarioId & ",'" & IIf(oUsuario.EsAdministrador, "S", "N") & "'", mi_conexion, mi_recordset, False, False)
    
    ComboProcesos.Clear

    While Not mi_recordset.EOF

        ComboProcesos.AddItem mi_recordset("DesProceso").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing
End Sub

Private Sub ComboProcesos_Validate(Cancel As Boolean)
    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD

    Set mi_recordset = New ADODB.Recordset

    Call usersesion.Consulta("Execute Consulta678 '" & ComboProcesos.Text & "'", mi_conexion, mi_recordset, False, False)

    If Not mi_recordset.EOF Then
        Text1.Text = mi_recordset("CveProceso").value
    End If

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    FActual = Date
    FVencer.value = DateAdd("D", 8, FActual)

End Sub

Private Sub ComboProcesos_Click()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD

    Set mi_recordset = New ADODB.Recordset

    Call usersesion.Consulta("Execute Consulta679 '" & ComboProcesos.Text & "'", mi_conexion, mi_recordset, False, False)

    If Not mi_recordset.EOF Then
        Text1.Text = mi_recordset("CveProceso").value
        Frame2.Visible = True
    Else
        Text1.Text = ""
    End If

    mi_recordset.Close
    Set mi_recordset = Nothing

    FActual = Date
    FVencer.value = DateAdd("D", 8, FActual)
    
End Sub

