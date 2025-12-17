VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PEDIDOMUESTRAS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Pedido de Muestras/Reposiciones"
   ClientHeight    =   8535
   ClientLeft      =   165
   ClientTop       =   495
   ClientWidth     =   12030
   BeginProperty Font 
      Name            =   "MS Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "pedidomuestras.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   8535
   ScaleWidth      =   12030
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin TabDlg.SSTab SSTab2 
      Height          =   855
      Left            =   120
      TabIndex        =   94
      Top             =   360
      Width           =   1845
      _ExtentX        =   3254
      _ExtentY        =   1508
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      TabCaption(0)   =   "Tab 0"
      TabPicture(0)   =   "pedidomuestras.frx":9F8A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image7"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Image Image7 
         Height          =   855
         Left            =   0
         Picture         =   "pedidomuestras.frx":9FA6
         Stretch         =   -1  'True
         Top             =   0
         Width           =   1905
      End
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   375
      Left            =   2040
      OleObjectBlob   =   "pedidomuestras.frx":AA59
      TabIndex        =   88
      Top             =   240
      Width           =   1095
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "pedidomuestras.frx":AACB
      Top             =   0
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   29
      Top             =   2040
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.TextBox Text4 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   2760
      TabIndex        =   28
      Top             =   2280
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11040
      MouseIcon       =   "pedidomuestras.frx":ACFF
      MousePointer    =   99  'Custom
      Picture         =   "pedidomuestras.frx":B009
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6600
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11040
      MouseIcon       =   "pedidomuestras.frx":B313
      MousePointer    =   99  'Custom
      Picture         =   "pedidomuestras.frx":B61D
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5520
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11040
      MouseIcon       =   "pedidomuestras.frx":BA89
      MousePointer    =   99  'Custom
      Picture         =   "pedidomuestras.frx":BD93
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Modificar el Registro"
      Top             =   4440
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11040
      MouseIcon       =   "pedidomuestras.frx":C1E8
      MousePointer    =   99  'Custom
      Picture         =   "pedidomuestras.frx":C4F2
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar un Registro"
      Top             =   2280
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11040
      MouseIcon       =   "pedidomuestras.frx":C9B9
      MousePointer    =   99  'Custom
      Picture         =   "pedidomuestras.frx":CCC3
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Buscar un Registro"
      Top             =   3360
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   11040
      MouseIcon       =   "pedidomuestras.frx":D206
      MousePointer    =   99  'Custom
      Picture         =   "pedidomuestras.frx":D510
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Agregar un Registro"
      Top             =   1200
      Width           =   855
   End
   Begin VB.TextBox Text7 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H006A6A6A&
      Height          =   525
      Left            =   3240
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   2
      Top             =   1080
      Width           =   7575
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H006A6A6A&
      Height          =   315
      Left            =   3240
      TabIndex        =   1
      Top             =   720
      Width           =   4335
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   3240
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
   Begin VB.PictureBox SSTab1 
      BackColor       =   &H80000011&
      Height          =   6135
      Left            =   120
      ScaleHeight     =   6075
      ScaleWidth      =   10635
      TabIndex        =   9
      Top             =   1680
      Width           =   10695
      Begin VB.Frame FProceso1 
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
         TabIndex        =   102
         Top             =   2640
         Visible         =   0   'False
         Width           =   3135
         Begin VB.PictureBox lblBarra1 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C00000&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "pedidomuestras.frx":D9AA
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   105
            Top             =   1320
            Width           =   2670
            Begin VB.Label lblPercentUp1 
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
               TabIndex        =   106
               Top             =   0
               Width           =   735
            End
         End
         Begin VB.PictureBox lblfondo1 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "pedidomuestras.frx":F73C
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   103
            Top             =   1320
            Width           =   2670
            Begin VB.Label lblPercentDown1 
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
               TabIndex        =   104
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso1 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "pedidomuestras.frx":114CE
            TabIndex        =   107
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel Label51 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "pedidomuestras.frx":115F8
            TabIndex        =   108
            Top             =   1080
            Width           =   2655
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
         Left            =   4080
         TabIndex        =   95
         Top             =   600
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
            Picture         =   "pedidomuestras.frx":1168E
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   98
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
               TabIndex        =   99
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
            Picture         =   "pedidomuestras.frx":13420
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   96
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
               TabIndex        =   97
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "pedidomuestras.frx":151B2
            TabIndex        =   100
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "pedidomuestras.frx":1521E
            TabIndex        =   101
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2055
         Left            =   9000
         TabIndex        =   15
         Top             =   3840
         Visible         =   0   'False
         Width           =   1575
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   720
            TabIndex        =   27
            Top             =   4320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   600
            TabIndex        =   26
            Top             =   480
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            Caption         =   "Label15"
            Height          =   255
            Left            =   600
            TabIndex        =   25
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   600
            TabIndex        =   24
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   600
            TabIndex        =   23
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            Caption         =   "Label18"
            Height          =   255
            Left            =   600
            TabIndex        =   22
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   600
            TabIndex        =   21
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   600
            TabIndex        =   20
            Top             =   2040
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   600
            TabIndex        =   19
            Top             =   2280
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   600
            TabIndex        =   18
            Top             =   2520
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   600
            TabIndex        =   17
            Top             =   2760
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   600
            TabIndex        =   16
            Top             =   3000
            Visible         =   0   'False
            Width           =   855
         End
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   120
         TabIndex        =   14
         Top             =   1920
         Width           =   1095
      End
      Begin VB.TextBox Text8 
         Alignment       =   2  'Center
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   13
         Top             =   1560
         Width           =   855
      End
      Begin VB.TextBox Text10 
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         MultiLine       =   -1  'True
         TabIndex        =   12
         Top             =   3000
         Width           =   1815
      End
      Begin VB.ComboBox Combo5 
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   315
         Left            =   120
         TabIndex        =   11
         Top             =   2280
         Width           =   1095
      End
      Begin VB.TextBox Text5 
         Alignment       =   2  'Center
         BackColor       =   &H0093BE89&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   10
         Top             =   2640
         Width           =   855
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6135
         Left            =   0
         TabIndex        =   86
         Top             =   0
         Width           =   10695
         _ExtentX        =   18865
         _ExtentY        =   10821
         _Version        =   393216
         BackColor       =   12632256
         ForeColor       =   6974058
         BackColorFixed  =   8421504
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   16777215
         GridColorFixed  =   16777215
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "pedidomuestras.frx":15284
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   0
         TabIndex        =   87
         Top             =   3720
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6135
         Left            =   0
         Picture         =   "pedidomuestras.frx":153E6
         Stretch         =   -1  'True
         Top             =   0
         Width           =   10695
      End
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   11280
      Picture         =   "pedidomuestras.frx":2F74E
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   32
      Top             =   3480
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   11160
      Picture         =   "pedidomuestras.frx":2FC91
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   31
      Top             =   2400
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   11160
      Picture         =   "pedidomuestras.frx":2FF9B
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   30
      Top             =   1320
      Visible         =   0   'False
      Width           =   510
   End
   Begin MSComCtl2.DTPicker dt3 
      Height          =   375
      Left            =   8880
      TabIndex        =   84
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173670401
      CurrentDate     =   38645
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   375
      Left            =   6120
      TabIndex        =   85
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173670401
      CurrentDate     =   38534
      MinDate         =   38353
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
      Height          =   375
      Left            =   4920
      OleObjectBlob   =   "pedidomuestras.frx":30435
      TabIndex        =   89
      Top             =   240
      Width           =   1095
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
      Height          =   375
      Left            =   7680
      OleObjectBlob   =   "pedidomuestras.frx":304AF
      TabIndex        =   90
      Top             =   240
      Width           =   1095
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
      Height          =   375
      Left            =   2040
      OleObjectBlob   =   "pedidomuestras.frx":30529
      TabIndex        =   91
      Top             =   600
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
      Height          =   375
      Left            =   2040
      OleObjectBlob   =   "pedidomuestras.frx":30597
      TabIndex        =   92
      Top             =   1080
      Width           =   1215
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   93
      Top             =   8265
      Width           =   12030
      _ExtentX        =   21220
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "15/09/2016"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15558
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "12:05 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   2400
      TabIndex        =   83
      Top             =   2040
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   1920
      TabIndex        =   82
      Top             =   0
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   1920
      TabIndex        =   81
      Top             =   240
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   2400
      TabIndex        =   80
      Top             =   2280
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   720
      TabIndex        =   79
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   120
      TabIndex        =   78
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   720
      TabIndex        =   77
      Top             =   7680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   1920
      TabIndex        =   76
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label28 
      Caption         =   "Label28"
      Height          =   255
      Left            =   1320
      TabIndex        =   75
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label35 
      Caption         =   "Label35"
      Height          =   255
      Left            =   0
      TabIndex        =   74
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   2520
      TabIndex        =   73
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   9000
      TabIndex        =   72
      Top             =   2400
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label34 
      Caption         =   "Label34"
      Height          =   255
      Left            =   0
      TabIndex        =   71
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   0
      TabIndex        =   70
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label38 
      Caption         =   "Label38"
      Height          =   255
      Left            =   8280
      TabIndex        =   69
      Top             =   2160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label39 
      Caption         =   "Label39"
      Height          =   255
      Left            =   8280
      TabIndex        =   68
      Top             =   2400
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   2400
      TabIndex        =   67
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label40 
      Caption         =   "Label40"
      Height          =   255
      Left            =   2880
      TabIndex        =   66
      Top             =   1680
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label41 
      Caption         =   "Label41"
      Height          =   255
      Left            =   3360
      TabIndex        =   65
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label43 
      Alignment       =   2  'Center
      Caption         =   "Label43"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6720
      TabIndex        =   64
      Top             =   2040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label44 
      Alignment       =   2  'Center
      Caption         =   "Label44"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   6000
      TabIndex        =   63
      Top             =   2040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   4080
      TabIndex        =   62
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   4800
      TabIndex        =   61
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   5520
      TabIndex        =   60
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label49 
      Caption         =   "Label49"
      Height          =   255
      Left            =   3480
      TabIndex        =   59
      Top             =   2040
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label50 
      Caption         =   "Label50"
      Height          =   255
      Left            =   3480
      TabIndex        =   58
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label52 
      Caption         =   "Label52"
      Height          =   255
      Left            =   3480
      TabIndex        =   57
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label53 
      Caption         =   "Label53"
      Height          =   255
      Left            =   3480
      TabIndex        =   56
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label54 
      Caption         =   "Label54"
      Height          =   255
      Left            =   3480
      TabIndex        =   55
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label55 
      Caption         =   "Label55"
      Height          =   255
      Left            =   3480
      TabIndex        =   54
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label56 
      Caption         =   "Label56"
      Height          =   255
      Left            =   3480
      TabIndex        =   53
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label57 
      Caption         =   "Label57"
      Height          =   255
      Left            =   3480
      TabIndex        =   52
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label58 
      Caption         =   "Label58"
      Height          =   255
      Left            =   3480
      TabIndex        =   51
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label59 
      Caption         =   "Label59"
      Height          =   255
      Left            =   3480
      TabIndex        =   50
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label60 
      Caption         =   "Label60"
      Height          =   255
      Left            =   3480
      TabIndex        =   49
      Top             =   2400
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label61 
      Caption         =   "Label61"
      Height          =   255
      Left            =   1080
      TabIndex        =   48
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label62 
      Caption         =   "Label62"
      Height          =   255
      Left            =   1080
      TabIndex        =   47
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label63 
      Caption         =   "Label63"
      Height          =   255
      Left            =   1080
      TabIndex        =   46
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label64 
      Caption         =   "Label64"
      Height          =   255
      Left            =   1080
      TabIndex        =   45
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label65 
      Caption         =   "Label65"
      Height          =   255
      Left            =   1080
      TabIndex        =   44
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label66 
      Caption         =   "Label66"
      Height          =   255
      Left            =   1080
      TabIndex        =   43
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label67 
      Caption         =   "Label67"
      Height          =   255
      Left            =   1080
      TabIndex        =   42
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label68 
      Caption         =   "Label68"
      Height          =   255
      Left            =   1080
      TabIndex        =   41
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label69 
      Caption         =   "Label69"
      Height          =   255
      Left            =   1080
      TabIndex        =   40
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label70 
      Caption         =   "Label70"
      Height          =   255
      Left            =   1080
      TabIndex        =   39
      Top             =   1680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label71 
      Caption         =   "Label71"
      Height          =   255
      Left            =   11160
      TabIndex        =   38
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label72 
      Caption         =   "Label72"
      Height          =   255
      Left            =   11160
      TabIndex        =   37
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label73 
      Caption         =   "Label73"
      Height          =   255
      Left            =   11160
      TabIndex        =   36
      Top             =   2040
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label74 
      Caption         =   "Label74"
      Height          =   135
      Left            =   9000
      TabIndex        =   35
      Top             =   2160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label75 
      Caption         =   "Label75"
      Height          =   255
      Left            =   6240
      TabIndex        =   34
      Top             =   8160
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label76 
      Caption         =   "Label76"
      Height          =   255
      Left            =   7320
      TabIndex        =   33
      Top             =   8160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Menu MnuInicioTOP 
      Caption         =   "Inicia"
      Visible         =   0   'False
      Begin VB.Menu MnuSeleccionTOP 
         Caption         =   "Que desea hacer?"
         Begin VB.Menu MnuSeleccion 
            Caption         =   "Insertar una Fila"
            Index           =   0
         End
         Begin VB.Menu MnuSeleccion 
            Caption         =   "Borrar Fila (s)"
            Index           =   1
         End
      End
   End
End
Attribute VB_Name = "PEDIDOMUESTRAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA PEDIDO ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización de la captura del pedido
'             Seleccionando al Cliente, los modelos, telas y costos adicionales
'             que este contenga, asi como las fechas de Anticipo, Toma de Tallas y
'             fecha de entrega del pedido.
'
'Observaciones: La información capturada se almacena en las tablas TPedidos y TPedXMod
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

Dim Query        As String

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim NoPedido           As String

Dim NuevaFecha         As Date

Dim dias               As Integer

Dim Año As Integer

Dim Año1 As Integer

Dim FechaEntrega       As Date

Dim RegTot             As Double

Dim NFila              As Integer, seleccion As Integer

Dim nohay              As Integer, nohay1 As Integer

Dim cantidad           As Integer, cantidadAdic As Integer, Total As Double

Dim ctela              As String, MyStatus As String

Public usersesion      As New Procesos

Public MyError         As New clsError

Private NameConecction As String

Dim ConsultaCriterio   As String, Inserta As String, Actualiza As String, Elimina As String

Dim Error              As Boolean

Dim registro           As Integer

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Call usersesion.conecta(mi_conexion, Error)
    
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", vbCritical, "Uniformes Altima": DesactivaBotones: Exit Sub
    
    'Establecer la Propiedad Inicial a cada Control
    
    LlenaCombo1
    Text4 = 1
    llenamodelos
    llenatelas
    LimpiaControles
    InhabilitaControles
    BotonesInicial
    OcultarControles    'Instrucción de Procedimiento
    CabeceraGrid4       'Instrucción de Procedimiento
    
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set PEDIDOMUESTRAS = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 6                   ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        .TextArray(1) = "Coord"
        .ColWidth(1) = 700
        .TextArray(2) = "Modelo"
        .ColWidth(2) = 1000
        .TextArray(3) = "Cve. Tela"
        .ColWidth(3) = 1300
        .TextArray(4) = "Cantidad"
        .ColWidth(4) = 1300
        .TextArray(5) = "Observación (Tallas)"
        .ColWidth(5) = 5470
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignLeftCenter
              
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid4()

    ' Asignar las cabeceras del grid4 y asignación de valores predeterminados
    Dim i As Long
      
    With Grid4
        '.FixedRows = 1
        '.FixedCols = 1
        '.ScrollBars = flexScrollBarBoth
        '.AllowUserResizing = flexResizeColumns
        .Cols = 7                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500         ' El ancho de la columna 0

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Coord"
        .ColWidth(1) = 700
        .TextArray(2) = "Modelo"
        .ColWidth(2) = 1000
        .TextArray(3) = "Cve. Tela"
        .ColWidth(3) = 1300
        .TextArray(4) = "Cantidad"
        .ColWidth(4) = 1300
        .TextArray(5) = "Observación (Tallas)"
        .ColWidth(5) = 5400
        .TextArray(6) = "CveRuta"
        .ColWidth(6) = 400

        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

    End With

End Sub

Public Sub LimpiaControles()
    'Llena los datos de la consulta en cada control
    
    Text7.Text = ""
    dt1 = Date
    DT3 = Date
    seleccion = 0

End Sub

Public Sub HabilitaControles()
    'Establecer la propiedad inicial a cada control
    
    Text1.Locked = True
    Text7.Locked = False
    Grid2.Enabled = True
    Grid2.Visible = True
    dt1.Enabled = True
    DT3.Enabled = True
    Combo1.Locked = False
End Sub

Public Sub InhabilitaControles()
    'Establecer la propiedad inicial a cada control
    
    Text1.Locked = False
    Text7.Locked = True
    Grid2.Enabled = False
    Grid2.Visible = False
    dt1.Enabled = False
    DT3.Enabled = False
    Combo1.Locked = True
    Grid4.Enabled = False
    Grid4.Visible = False
    
End Sub

Public Sub TamañoControles()
    'Establecer el tamaño inicial a cada control
    
    Text1.MaxLength = 15
    Text8.MaxLength = 2
End Sub

Public Sub DesactivaBotones()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = False
    
End Sub

Public Sub BotonesInicial()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True

End Sub

Public Sub BotonesAgregar()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = True
    cmdGuardar.Enabled = True
    cmdBuscar.Enabled = False
    cmdModificar.Enabled = False
    cmdEliminar.Enabled = False
    cmdCerrar.Enabled = True
    
End Sub

Public Sub BotonesModificar()
    'Establecer los botones a cada control
    
    cmdAgregar.Enabled = False
    cmdGuardar.Enabled = False
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = True
    cmdEliminar.Enabled = True
    cmdCerrar.Enabled = True
    
End Sub

Sub EditKeyCode(MSFlexGrid As Control, _
                Edt As Control, _
                KeyCode As Integer, _
                Shift As Integer)

    ' Procesamiento del control de edición estándar.
   
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89
    
        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89
      
        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

    End Select

End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)
    ' Usar el carácter escrito.
   
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If Grid2.col = 1 Then
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 2 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            ElseIf Grid2.col = 3 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 4 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 5 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            End If

    End Select
    
    If Grid2.col = 2 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    
    ElseIf Grid2.col = 3 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        
    Else
        ' Mostrar Edt en la posición correcta.
        
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    Edt.SetFocus
End Sub

Private Sub Grid2_Click()

    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        seleccion = 0
        Grid2.CellBackColor = &H93BE89
    Else
        seleccion = 1
        Grid2.CellBackColor = &H93BE89
    End If
    
End Sub

Private Sub Grid2_DblClick()
    ' Si es una nueva celda
    
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text10, 32 ' Simula un espacio.
        End If

    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Combo5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text10, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
                
            End If
        
        ElseIf Grid2.col = 3 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        ElseIf Grid2.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
            
        ElseIf Grid2.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text10, KeyAscii
            End If
            
        End If
    
    Else

        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
        
        ElseIf Grid2.col = 2 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
            End If
        
        ElseIf Grid2.col = 3 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Combo5, KeyAscii
                
                Combo5.SelText = Right$(Combo5, Len(Combo5))
                Combo5.SelStart = 1
                Combo5.SelLength = Len(Combo5)
            End If
            
        ElseIf Grid2.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
            
        ElseIf Grid2.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text10, KeyAscii
            End If
            
        End If
    
    End If

End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)
    'copiar y pegar en un flexgrid
    
    Dim s As String

    Dim i As Integer, J As Integer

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

Sub grid2_GotFocus()

    If Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    ElseIf Combo4.Visible = True Then
        Grid2 = Combo4
        Combo4.Visible = False
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf Text10.Visible = True Then
        Grid2 = Text10
        Text10.Visible = False
    Else

        If Text8.Visible = False Then

            Exit Sub

        ElseIf Combo4.Visible = False Then

            Exit Sub

        ElseIf Combo5.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text10.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
    
    Grid2.CellBackColor = &HC0C0C0
        
    If Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    ElseIf Combo4.Visible = True Then
        Grid2 = Combo4
        Combo4.Visible = False
    ElseIf Combo5.Visible = True Then
        Grid2 = Combo5
        Combo5.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf Text10.Visible = True Then
        Grid2 = Text10
        Text10.Visible = False
    Else

        If Text8.Visible = False Then

            Exit Sub

        ElseIf Combo4.Visible = False Then

            Exit Sub

        ElseIf Combo5.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text10.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button <> 2 Then Exit Sub
    If seleccion <> 0 Then
        
        PopupMenu MnuInicioTOP, , Grid2.CellLeft - Screen.TwipsPerPixelX, Screen.Height / 2
    
    End If
    
End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    '
    If Grid2.ColIsVisible(Grid2.col) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    If Grid2.RowIsVisible(Grid2.ROW) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    If ControlVisible Then
        'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)
   
    ' Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        'MostrarCelda    'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &H93BE89
End Sub

Public Sub ActualizaDatos(ByVal filaingresada As Integer)
    'Procedimiento que sirve para actualizar los datos del TpersonalXCan & _
     del TPedXMod, es decir actualizar los consecutivos con respecto al & _
     que se esta insertando.
    
    Dim m             As Integer, Incrementa As Integer

    Dim RegTot        As Integer

    Dim acumulaconsec As Integer
    
    acumulaconsec = Grid2.Rows - 2
    FProceso1.Visible = True
    Set_Barra1
    RegTot = Grid2.Rows - 2
    Incrementa = filaingresada

    For m = acumulaconsec To filaingresada + 1 Step -1
        
        If Incrementa <= RegTot Then
            DibujaBarra1 (Incrementa / RegTot)
        End If
        
        If Grid2.TextMatrix(m, 3) = "" Then
            Grid2.TextMatrix(m, 3) = "S/T"
        End If
        
        If Grid2.TextMatrix(m, 4) = "" Then
            Grid2.TextMatrix(m, 4) = 0
        End If

        If Grid2.TextMatrix(m, 5) = "" Then
            Grid2.TextMatrix(m, 5) = "."
        End If
        
        Actualiza = "Execute Actualizar110 "
        Actualiza = Actualiza & "'" & Text1.Text & "',"
        Actualiza = Actualiza & "" & m & ","
        Actualiza = Actualiza & "" & Grid2.TextMatrix(m, 1) & ","
        Actualiza = Actualiza & "'" & Grid2.TextMatrix(m, 2) & "',"
        Actualiza = Actualiza & "'" & Grid2.TextMatrix(m, 3) & "',"
        Actualiza = Actualiza & "" & Grid2.TextMatrix(m, 4) & ","
        Actualiza = Actualiza & "'" & Grid2.TextMatrix(m, 5) & "'"
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
        
        Incrementa = Incrementa + 1
    Next m
    
    FProceso1.Visible = False
    
    If registro > 0 Then
        MsgBox "Se ha Insertado la fila en la tabla", vbInformation, "Uniformes Altima"
    End If
    
End Sub

Private Sub SiguienteCelda()

    If Grid2.col < Grid2.Cols - 1 Then
        Grid2.col = Grid2.col + 1
    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()
    ' Borrar las filas seleccionadas
    
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim p As Long

    Dim n As Long

    Dim m As Integer

    ' Si está seleccionada la última fila, no borrarla
    
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If

    If Grid2.RowSel - Grid2.ROW = Grid2.Rows - 3 Or Grid2.ROW - Grid2.RowSel = Grid2.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

        Exit Sub

    End If

    ' Borrar siempre desde la fila mayor a la menor
    
    i = Grid2.ROW
    J = Grid2.RowSel

    If i < J Then
        K = i
        i = J
        J = K
        K = i
        p = J
    End If
    
    'Aoarece la pantalla de proceso
    
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere un momento mientra se realiza el proceso."
    LbCaso.Caption = "Eliminando..."
    
    For n = i To J Step -1
        
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If p < K Then
            DibujaBarra (p / K)
        End If
        
        Error = False
        
        Call usersesion.Consulta("Execute Consulta541 '" & Text1 & "'," & n, mi_conexion, mi_recordset, Error, False)

        Set Label36.DataSource = mi_recordset
        Label36.DataField = "Consec"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Label36 = "" Then
            Grid2.RemoveItem n

            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next

        Else

            Elimina = "Execute Eliminar75 "
            Elimina = Elimina & "'" & Text1 & "',"
            Elimina = Elimina & "" & n & ""
            
            Error = False
            registro = 0
            Set mi_comando = Nothing
            'Comando que inserta la nueva Tela en la bd
            Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
           
            Grid2.RemoveItem n
            
            Error = False
            
            Call usersesion.Consulta("Execute Consulta542 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
            
            Set Label37.DataSource = mi_recordset
            Label37.DataField = "Consec"
            
            m = 1
    
            While Not mi_recordset.EOF
                
                'Actualiza de nuevo los datos de la Tabla TPedXMod
                            
                Actualiza = "Execute Actualizar162 "
                Actualiza = Actualiza & "'" & Text1.Text & "',"
                Actualiza = Actualiza & "" & Label37 & ","
                Actualiza = Actualiza & "" & m & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que actualiza la Tela en la bd
                Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                
                m = m + 1
                mi_recordset.MoveNext

            Wend
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next
            
        End If
        
        Grid2.ROW = Grid2.Rows - 1
        Grid2.col = 1
        Grid2.RowSel = Grid2.ROW
        Grid2.ColSel = Grid2.col
        p = p + 1
    Next
     
    FProceso.Visible = False
    
    If registro > 0 Then
        MsgBox "Se ha eliminado la(s) fila(s) seleccionada(s)", vbInformation, "Uniformes Altima"
    End If
    
End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    
    Text8.Visible = False
    Text5.Visible = False
    Text10.Visible = False
    Combo4.Visible = False
    Combo5.Visible = False
End Sub

Private Sub Combo4_Click()
    'Procedimiento para saber si la prenda que selecciono existe
    Error = False
    Call usersesion.Consulta("Execute Consulta544 '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then
        Me.Combo4 = mi_recordset("NoPrenda").value
        nohay = 0
    Else
        nohay = 1
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub Combo4_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        'CONVERTIR A MAYUSCULAS
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo4_Change()

    If Combo4.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
    
        Var = SendMessage(Combo4.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo4))

        If Var >= 0 Then
            Combo4.ListIndex = Var
        Else
            Combo4.Text = ""
        End If

    Else
        'Procedimiento que sirve para que a la hora de ir escribiendo & _
         vaya buscando la informacion en el combo

        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo4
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
                    nohay = 0
                End If

            Else

                If Combo4.Visible = True Then
                    MsgBox "El Modelo que selecciono no existe, Seleccione uno del combo", vbCritical, "Modelo no Valido"

                    If Len(Combo4) <> 0 Then
                        Combo4.SelLength = Len(Combo4)
                        Combo4.SetFocus
                        nohay = 1
                    Else
                        Combo4.SetFocus
                        nohay = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub Combo4_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo4_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo4, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo4, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo4_Validate(KeepFocus As Boolean)
    'Combo para validar que lo que se haya seleccionado del combo & _
     sea correcto
    nohay = 0

    If Combo4 <> "" Then
        If Combo4.Text <> "" Then
            Error = False
            
            Call usersesion.Consulta("Execute Consulta545 '" & Combo4.Text & "'", mi_conexion, mi_recordset, Error, False)
            
            If Not mi_recordset.EOF Then
            
                nohay = 0
                
            Else
                MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
                nohay = 1
                
                If Combo4.Visible = True Then
                    KeepFocus = True
                End If
                
            End If
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
        Else
            MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
            nohay = 1
            
            If Combo4.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
        nohay = 1
        
        If Combo4.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Private Sub Combo5_Click()
    'Procedimiento para saber si la Tela que se selecciono existe
    Error = False
    
    Call usersesion.Consulta("Execute Consulta546 '" & Combo5.Text & "'", mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then
        Me.Combo5.Text = mi_recordset("CveTela").value
        nohay1 = 0
    Else
        nohay1 = 1
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        'CONVERTIR A MAYUSCULAS
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then

        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo5_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo5_Validate (False)

            If nohay1 = 0 Then
                EditKeyCode Grid2, Combo5, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo5, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo5_Validate(KeepFocus As Boolean)
    'Procedimiento que sirve para validar que lo que se haya seleccionado & _
     del combo sea correcto
    nohay1 = 0

    If Combo5 <> "" Then
        
        If Combo5.Text <> "" Then
            Error = False
            
            Call usersesion.Consulta("Execute Consulta547 '" & Combo5.Text & "'", mi_conexion, mi_recordset, Error, False)
            
            If Not mi_recordset.EOF Then
            
                nohay1 = 0
                
            Else
                MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
                nohay1 = 1
                
                If Combo5.Visible = True Then
                    KeepFocus = True
                End If
                
            End If
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
        Else
            MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
            nohay1 = 1
            
            If Combo5.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        MsgBox "La Tela que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Clave de Tela no Valido"
        nohay1 = 1
        
        If Combo5.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Private Sub Combo5_Change()

    If Combo5.Visible = False Then

        'Busca cadbusca en el combo definido por combohwnd
        Dim Var As Long

        Var = SendMessage(Combo5.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo5))

        If Var >= 0 Then
            Combo5.ListIndex = Var
        Else
            Combo5.Text = ""
        End If

    Else
        'Procedimiento que sirve para que a la hora de ir escribiendo & _
         vaya buscando la informacion en el combo

        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo5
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
                    nohay1 = 0
                End If

            Else

                If Combo5.Visible = True Then
                    MsgBox "La Tela que selecciono no existe, Seleccione uno del combo", vbCritical, "Modelo no Valido"

                    If Len(Combo5) <> 0 Then
                        Combo5.SelLength = Len(Combo5)
                        Combo5.SetFocus
                        nohay1 = 1
                    Else
                        Combo5.SetFocus
                        nohay1 = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub MnuSeleccion_Click(Index As Integer)

    Dim filaingresada As Integer
    
    Select Case Index
    
        Case 0
        
            Dim i As Integer
    
            If Grid2.RowSel = Grid2.Rows - 2 Then
                MsgBox "Si quieres ingresar una fila despues del ultimo registro seleccionado, " & vbCrLf & "solo da doble click o Enter en la fila que tiene este simbolo: >>*", vbInformation, "Uniformes Altima"
    
            ElseIf Grid2.RowSel = Grid2.Rows - 1 Then
                MsgBox "Escogiste la ultima fila para insertar una fila, " & vbCrLf & "solamente da doble click o Enter en la fila que tiene este simbolo: >>*", vbInformation, "Uniformes Altima"
    
            Else
    
                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                            If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                Exit Sub

                            Else
                                Eliminafilas (i)
                                Grid2.ROW = Grid2.Rows - 1
                                Grid2.col = 1
                                Grid2.col = Grid2.col
                                Grid2.ROW = Grid2.ROW
                                Grid2.RowSel = Grid2.ROW
                                Grid2.ColSel = Grid2.col
                                MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues puedes insertar una fila nueva", vbInformation

                                Exit Sub

                            End If
                        End If
                    End If

                Next i
    
                If MsgBox("¿Esta seguro que desea Agregar una fila nueva en la tabla.?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    
                    Grid2.AddItem "", Grid2.RowSel + 1
                    Grid2.ROW = Grid2.ROW + 1
                    Grid2.col = Grid2.col + 1
                    
                    'Fila que se ha ingresado
                    filaingresada = Grid2.ROW
    
                    'AsignarCelda    'Instrucción de Procedimiento
                    ' Mostrar los números en las filas
                    For i = 1 To Grid2.Rows - 1
                        Grid2.TextMatrix(i, 0) = i
                    Next
    
                    ' Esto indicará que es una nueva fila
                    ' (asignarla a la primera columna de la última fila)
                    Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    
                    'Si el boton de buscar esta editable
                    If cmdBuscar.Enabled = True Then
    
                        'Evento que Actualiza los datos de las tablas
                        ActualizaDatos (filaingresada)
    
                    End If
    
                End If
            End If
        
        Case 1
            
            ' Borrar las filas seleccionadas
            If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                BorrarFilas     'Instrucción de Procedimiento
            End If
                            
    End Select
        
End Sub

Private Sub Text8_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text8, KeyCode, Shift
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text5_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, Text5, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text5, KeyCode, Shift
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text5_Validate(KeepFocus As Boolean)
    nohay = 0

    If Text5.Text <> "" Then

        Dim cantidad As Double
        
        cantidad = InStr(2, Text5.Text, "-")
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text5 <> "" Then
                KeepFocus = True
                Text5.SelStart = 0
                Text5.SelLength = Len(Text5.Text)
                nohay = 1
            Else
                Text5.SetFocus
                nohay = 1

                Exit Sub

            End If

        Else
            nohay = 0
        End If
    
    Else
        Text5 = 0
        nohay = 0
    End If

End Sub

Private Sub Text10_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text10, KeyCode, Shift
End Sub

Private Sub Text10_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        'CONVERTIR A MAYUSCULAS
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub cmdAgregar_Click()
    
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
            
        If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

            Dim i      As Integer

            Dim cadena As String
            
            Set mi_recordset = New ADODB.Recordset
            
            Error = False
            
            Call usersesion.Consulta("Execute Consulta548", mi_conexion, mi_recordset, Error, False)
            
            Set Label11.DataSource = mi_recordset
            Label11.DataField = "MaxPed"
            
            mi_recordset.Close
            Set mi_recordset = Nothing

            If Label11 = "" Then
                
                Text1 = "MD-0001"
            
            Else
                Set Label11.DataSource = mi_recordset
                Label11.DataField = "MaxPed"
                Text1 = Mid(Label11, 4, 4)
                Text1 = Text1 + 1
                
                If Len(Text1) = 1 Then
                    Text1 = "MD-000" & Text1
                ElseIf Len(Text1) = 2 Then
                    Text1 = "MD-00" & Text1
                ElseIf Len(Text1) = 3 Then
                    Text1 = "MD-0" & Text1
                ElseIf Len(Text1) = 4 Then
                    Text1 = "MD-" & Text1
                Else
                    MsgBox "Rebaso el limite de Consecutivo para el Pedidos de Muestras", vbCritical, "Uniformes Altima"
                    Text1 = ""

                    Exit Sub

                End If
            
            End If
                   
            If Text1.Text = "" Then
                MsgBox "Introduce un numero de Pedido", vbExclamation + vbOKOnly
                Text1.SetFocus
            Else
                'Cambiar el nombre al Botón
                cmdAgregar.Caption = "Cancelar"
                cmdAgregar.Picture = Picture3.Picture
                cmdAgregar.ToolTipText = "Cancelar"
                'Cambiar las propiedades a los controles
                HabilitaControles
                LimpiaControles
                BotonesAgregar
                DT3.Enabled = True
                dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
                CabeceraGrid
                'Primerafecha
                Grid2.ROW = Grid2.ROW
                Grid2.col = Grid2.col
            
                ' Mostrar los números en las filas
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next
    
                ' Esto indicará que es una nueva fila
                ' (asignarla a la primera columna de la última fila)
                Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
            End If
        
            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            'Se cambia de nombre este botón y la imagen
            cmdAgregar.Caption = "&Agregar"
            cmdAgregar.Picture = Picture1.Picture
            cmdAgregar.ToolTipText = "Agregar un Registro"
            Text1 = ""
            Label38 = ""
            Label39 = ""
            LlenaCombo1
            llenamodelos
            llenatelas
            Grid2.Clear
            OcultarControles
            Grid2.Enabled = False
            Grid2.Visible = False
            InhabilitaControles
            LimpiaControles
            BotonesInicial
            Text1.SetFocus
            
        End If

    Else
        'El Expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub cmdBuscar_Click()
    
    If Text1.Text = "" Then
        
        Dim fBusqueda As BusquedaGral

        Set fBusqueda = New BusquedaGral
        'llama la pantalla del busqueda avanzada
        NameConecction = 0
        ConsultaCriterio = "Select NoPedido, NumCliente, ObservacionesPed" & " FROM TPedidos"
                            
        Call fBusqueda.Cargar(NameConecction, ConsultaCriterio)
        
        'Si se selecciono un cliente el valor debe ser diferente de cero
        If NameConecction = "0" Or NameConecction = "" Then
            
        Else
            
            If "MD" = Mid(NameConecction, 1, 2) Then
            
                Text1.Text = NameConecction
                
                MyStatus = Text1.Text
            
                'valida el status del pedido
                Cierre (MyStatus)
                
                If MyStatus = "Permitir" Then
                        
                    If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
                    
                        NoPedido = Text1.Text
                        'Consulta para traer los datos de acuerdo al No de Pedido
                        Error = False
                        
                        Call usersesion.Consulta("Execute Consulta549 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                        
                        If Error = True Then
                            
                            Call MyError.MensajeError
                            
                            Exit Sub

                        End If
                        
                        'Si no hay datos
                        If mi_recordset.BOF Then
                            MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                            Text1.SetFocus
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                            
                        Else
                            'Si hay datos
                            'Se cambia de nombre este botón y la imagen
                            cmdBuscar.Caption = "Cancelar"
                            cmdBuscar.Picture = Picture3.Picture
                            cmdBuscar.ToolTipText = "Cancelar"
                            'El Expediente ya esta cerrado
                            HabilitaControles
                            LimpiaControles
                            BotonesModificar
                            CabeceraGrid
                            
                            'Llena los datos de la consulta en cada control
                            Set Label12.DataSource = mi_recordset
                            Label12.DataField = "NomCliente"
                            Combo1.Text = Label12
                            Text3 = mi_recordset("NumCliente")
                            Set Label13.DataSource = mi_recordset
                            Text4 = mi_recordset("NumSastre")
                            dt1 = mi_recordset("FechaTomaTalla").value
                            dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
                            
                            DT3 = mi_recordset("FechaEntrega").value
                            DT3.ToolTipText = "La Fecha de Entrega es el: " & Format(DT3, "dddd, d mmmm yyyy")
                            
                            If IsNull(mi_recordset("ObservacionesPed").value) Then
                                Text7 = "."
                            Else
                                Text7 = mi_recordset("ObservacionesPed").value
                            End If
                            
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                            
                            CargaGrid2
                            
                        End If
                    
                        'Si se desea Cancelar se cambian las propiedades de los controles
                    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                        'Se cambia de nombre este botón y la imagen
                        cmdBuscar.Caption = "&Buscar"
                        cmdBuscar.Picture = Picture2.Picture
                        cmdBuscar.ToolTipText = "Buscar un Registro"
                        'Cambiar las propiedades de los controles
                        Text1 = ""
                        LlenaCombo1
                        llenamodelos
                        llenatelas
                        OcultarControles
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        InhabilitaControles
                        LimpiaControles
                        BotonesInicial
                        Text1.SetFocus
                        
                    End If

                Else
                    MsgBox "El Nopedido debe comenzar con MD", vbCritical, "Uniformes Altima"
                End If
            
            Else
                MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
                Text1.Text = ""
                Text1.SetFocus
                
            End If
        
        End If
        
    Else
    
        MyStatus = Text1.Text
        
        'valida el status del pedido
        Cierre (MyStatus)
        
        If MyStatus = "Permitir" Then
                
            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
                NoPedido = Text1.Text
                'Consulta para traer los datos de acuerdo al No de Pedido
                '
                Error = False
                
                Call usersesion.Consulta("Execute Consulta551 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
                
                If Error = True Then
                    
                    Call MyError.MensajeError
                    
                    Exit Sub

                End If
                
                'Si no hay datos
                If mi_recordset.BOF Then
                    MsgBox "El Pedido No: " & NoPedido & " que busca no existe", vbCritical, "Error al buscar el Pedido"
                    Text1.SetFocus
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                Else
                    'Si hay datos
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El Expediente ya esta cerrado
                    HabilitaControles
                    LimpiaControles
                    BotonesModificar
                    CabeceraGrid
                    
                    'Llena los datos de la consulta en cada control
                    Set Label12.DataSource = mi_recordset
                    Label12.DataField = "NomCliente"
                    Combo1.Text = Label12
                    Text3 = mi_recordset("NumCliente")
                    Set Label13.DataSource = mi_recordset
                    Text4 = mi_recordset("NumSastre")
                    dt1 = mi_recordset("FechaTomaTalla").value
                    dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
                    
                    DT3 = mi_recordset("FechaEntrega").value
                    DT3.ToolTipText = "La Fecha de Entrega es el: " & Format(DT3, "dddd, d mmmm yyyy")
                    
                    If IsNull(mi_recordset("ObservacionesPed").value) Then
                        Text7 = "."
                    Else
                        Text7 = mi_recordset("ObservacionesPed").value
                    End If
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    CargaGrid2
                    
                End If
            
                'Si se desea Cancelar se cambian las propiedades de los controles
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                'Cambiar las propiedades de los controles
                Text1 = ""
                LlenaCombo1
                llenamodelos
                llenatelas
                OcultarControles
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
                InhabilitaControles
                LimpiaControles
                BotonesInicial
                Text1.SetFocus
                
            End If
        
        Else
            
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
            
        End If
    End If

End Sub

Public Sub CargaGrid2()

    'Procedimiento para llenar el grid2 o tabla
    Dim temp As Integer

    Dim i    As Integer
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta552 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
            
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Coord"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "Modelo"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "CveTela"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "CostoAdicional"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "Observaciones"
    
    Grid2.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 1) = Label15  'Coordinado
        Grid2.TextMatrix(i, 2) = Label16  'Modelo
        Grid2.TextMatrix(i, 3) = Label17  'Clave Tela
        Grid2.TextMatrix(i, 4) = Label42  'Costo Adicional
        Grid2.TextMatrix(i, 5) = Label19  'Observaciones

        mi_recordset.MoveNext
        i = i + 1

    Wend
 
    mi_recordset.Close
    Set mi_recordset = Nothing

    ' Mostrar los números en las filas
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next

    Grid2.ROW = Grid2.ROW
    Grid2.col = Grid2.col

    ' Si es una nueva celda
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With
    
End Sub

Private Sub cmdGuardar_Click()
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
        Dim i As Long

        If Text1.Text = "" Or cmdBuscar.Enabled = True Then
            MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
            Text1.SetFocus
        Else
            'Consulta para saber si el pedido ya esta guardado
            '
            Error = False
            
            Call usersesion.Consulta("Execute Consulta553 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
            Set Label25.DataSource = mi_recordset
            Label25.DataField = "NoPedido"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'El pedido ya esta guardado
            If Label25 <> "" Then
                MsgBox ("El No. de Pedido ya existe, no se puede Guardar"), vbCritical, "Error al Guardar el Pedido"
    
            Else
                'El pedido no esta guardado
                NoPedido = Text1.Text
                
                If Text8.Visible = True Then
                    If Text8.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                    End If
                
                ElseIf Combo4.Visible = True Then

                    If Combo4.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo4.Text
                    End If
                
                ElseIf Combo5.Visible = True Then

                    If Combo5.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo5.Text
                    End If
                
                ElseIf Text5.Visible = True Then

                    If Text5.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                    End If
                
                ElseIf Text10.Visible = True Then

                    If Text10.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text10.Text
                    End If
                End If
                
                'Entrar al evento
                OcultarControles
                
                If Combo1.Text = "" Then
                    MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                    Combo1.SetFocus

                    Exit Sub
                
                ElseIf dt1 = "" Then
                    MsgBox "Proporcione la fecha de Toma de Tallas", vbInformation + vbOKOnly
                    dt1.SetFocus

                    Exit Sub
                
                ElseIf DT3 < dt1 Then
                    MsgBox "La fecha de Entrega no puede ser menor que Fecha Capturada", vbInformation + vbOKOnly
                    DT3.SetFocus

                    Exit Sub
                
                ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 3) = "" Then
                    MsgBox "La tabla de Pedidos debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del pedido", vbInformation + vbOKOnly

                    Exit Sub
                                        
                Else

                    If Text3.Text = "" Then
                        combo1_Click

                        If Text3 = "" Then
                            MsgBox "El Cliente que selecciono no existe, Seleccione uno del combo", vbCritical, "Cliente no Valido"

                            If Len(Combo1) <> 0 Then
                                Combo1.SelLength = Len(Combo1)
                                Combo1.SetFocus

                                Exit Sub

                            Else
                                Combo1.SetFocus

                                Exit Sub

                            End If
                        End If
                    End If
                    
                    If Text4.Text = "" Then
                        Text4.Text = 1
                    End If
                    
                    If Text7.Text = "" Then
                        Text7.Text = "."
                    End If
                                        
                    'Procedimiento para saber si las filas del grid2 & _
                     han sido llenado correctamente

                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                                If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                    Exit Sub

                                Else
                                    Grid2.RemoveItem i

                                    'Actualizamos el grid2
                                    ' Mostrar los números en las filas
                                    Dim m As Integer

                                    For m = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                                            Grid2.TextMatrix(m, 0) = m
                                        End If

                                    Next

                                    Grid2.ROW = Grid2.Rows - 1
                                    Grid2.col = 1
                                    Grid2.col = Grid2.col
                                    Grid2.ROW = Grid2.ROW
                                    Grid2.RowSel = Grid2.ROW
                                    Grid2.ColSel = Grid2.col
                                    MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                                    Exit Sub

                                End If
                            End If
                        End If

                    Next i
                                                          
                    ExportarExcel
                    
                    'Datos a insertar
                    
                    Inserta = "Execute Agregar95 "
                    Inserta = Inserta & "'" & Text1.Text & "',"
                    Inserta = Inserta & "'.',"
                    Inserta = Inserta & "" & Text3.Text & ","
                    Inserta = Inserta & "" & Text4.Text & ","
                    Inserta = Inserta & "'" & Format(dt1, "yyyymmdd") & "',"
                    Inserta = Inserta & "'S/Anticipo',"
                    Inserta = Inserta & "'" & Format(DT3, "yyyymmdd") & "',"
                    Inserta = Inserta & "0,"
                    Inserta = Inserta & "'" & Text7.Text & "',"
                    Inserta = Inserta & "" & oUsuario.UsuarioId & ""
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando para insertar un registro
                    Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                    
                    If Error = True Then
                    
                        Call MyError.MensajeError
                        
                        Exit Sub

                    End If
                    
                    'Aparece la Pantalla de Proceso
                    FProceso.Visible = True
                    LbProceso.Caption = " Espere un momento mientra se guarda el pedido."
                    LbCaso.Caption = "Guardando..."
                    'Entra al procedimiento
                    Set_Barra
                    
                    RegTot = Grid2.Rows - 1

                    'Ciclo para insertar registros
                    For i = 1 To Grid2.Rows - 1
                        
                        'Barra de Estado del porcentaje que se & _
                         va recorriendo de acuerdo al guardado

                        If i < Grid2.Rows Then
                            DibujaBarra (i / RegTot)
                        End If
                        
                        'Inicia la inserción de Registros
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                If Grid2.TextMatrix(i, 3) = "" Then
                                    Grid2.TextMatrix(i, 3) = "S/T"
                                End If
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                'Consulta para saber si la CveTela ya esta dada de alta

                                Error = False
                                
                                Call usersesion.Consulta("Execute Consulta554 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                If Error = True Then
                                    
                                    'Elimina los datos de TPedXMod
                                    
                                    Elimina = "Execute Eliminar76 '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                    'Por ultimo elimina los datos de TPedidos
                                    
                                    Elimina = "Execute Eliminar77 '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                    Call MyError.MensajeError
                                                                      
                                    Exit Sub

                                End If
                                
                                Set Label71.DataSource = mi_recordset
                                Label71.DataField = "CveRuta"
                                Set Label75.DataSource = mi_recordset
                                Label75.DataField = "CvePrenda"
                                Set Label76.DataSource = mi_recordset
                                Label76.DataField = "TipoPrenda"
                                
                                If Label71 = "" Then
                                    Label71 = 1
                                End If
                                
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Se busca la linea de la tela seleccionada
                                '
                                Error = False
                                
                                Call usersesion.Consulta("Execute Consulta555 '" & Grid2.TextMatrix(i, 3) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                If Error = True Then
                                    
                                    'Elimina los datos de TPedXMod
                                    
                                    Elimina = "Execute Eliminar78 '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                    'Por ultimo elimina los datos de TPedidos
                                    
                                    Elimina = "Execute Eliminar79 '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                    Call MyError.MensajeError
                                                                      
                                    Exit Sub

                                End If
                                
                                Set Label50.DataSource = mi_recordset
                                Label50.DataField = "LinTela"
                                                             
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Saca la linea de la tela
                                Dim tela          As String

                                Dim CvePrendaProd As Integer
                                
                                tela = Right(Label50, 2)
                                
                                If Label76 = "Saco" Or Label76 = "Chaleco" Or Label76 = "Abrigo" Then
                                    If tela = "CD" Then
                                        CvePrendaProd = Label75 + 1
                                        
                                    Else
                                        CvePrendaProd = Label75
                                    End If

                                Else
                                    CvePrendaProd = Label75
                                End If
                                    
                                'Datos a insertar
                                
                                Inserta = "Execute Agregar96 "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 1) & ","
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "',"
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 3) & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 4) & ","
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 5) & "',"
                                Inserta = Inserta & "0,"
                                Inserta = Inserta & "" & Label71 & ","
                                Inserta = Inserta & "" & CvePrendaProd & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 4) & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que inserta la nueva Tela en la bd
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                
                                If Error = True Then
                                    
                                    Elimina = "Execute Eliminar80 '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                                                        
                                    'Por ultimo elimina los datos de TPedidos
                                    
                                    Elimina = "Execute Eliminar81 '" & Text1 & "'"
                                    
                                    Error = False
                                    registro = 0
                                    Set mi_comando = Nothing
                                    'Comando que inserta la nueva Tela en la bd
                                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                                    
                                    Call MyError.MensajeError
                                                                      
                                    Exit Sub

                                End If
                                
                            End If
                        End If

                    Next
        
                    'La pantalla del proceso se oculta
                    FProceso.Visible = False
                    
                    If registro > 0 Then
                        MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
                        cmdAgregar.Caption = "&Agregar"
                        cmdAgregar.Picture = Picture1.Picture
                        cmdAgregar.ToolTipText = "Agrega un Registro"
                        cmdAgregar.Enabled = True
                        Text1 = ""
                        LimpiaControles
                        LlenaCombo1
                        llenamodelos
                        llenatelas
                        OcultarControles
                        Grid2.Clear
                        Grid2.Enabled = False
                        Grid2.Visible = False
                        InhabilitaControles
                        BotonesInicial
                        Text1.SetFocus
                        
                    End If
                End If
            End If
        End If

    Else
        'El pedido o expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub cmdModificar_Click()
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
        If Text1.Text = "" Or cmdAgregar.Enabled = True Then
            MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
        Else

            If Combo1.Text = "" Then
                MsgBox "Proporcione el Cliente", vbInformation + vbOKOnly
                Combo1.SetFocus

                Exit Sub
            
            ElseIf dt1 = "" Then
                MsgBox "Proporcione la fecha de Toma de Tallas", vbInformation + vbOKOnly
                dt1.SetFocus

                Exit Sub
            
            ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 3) = "" Then
                MsgBox "La tabla de Pedidos debe tener al menos un registro para guardar. Llena los campos de la fila 1 o si lo prefieres Cancela la captura del pedido", vbInformation + vbOKOnly

                Exit Sub
            
            Else

                If Text8.Visible = True Then
                    If Text8.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                    End If
                
                ElseIf Combo4.Visible = True Then

                    If Combo4.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo4.Text
                    End If
                
                ElseIf Combo5.Visible = True Then

                    If Combo5.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo5.Text
                    End If
                
                ElseIf Text5.Visible = True Then

                    If Text5.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                    End If
                
                ElseIf Text10.Visible = True Then

                    If Text10.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text10.Text
                    End If
                End If
                
                'Entrar al procedimiento
                OcultarControles
                
                If Text3.Text = "" Then
                    combo1_Click

                    If Text3 = "" Then
                        MsgBox "El Cliente que selecciono no existe, Seleccione uno del combo", vbCritical, "Cliente no Valido"

                        If Len(Combo1) <> 0 Then
                            Combo1.SelLength = Len(Combo1)
                            Combo1.SetFocus

                            Exit Sub

                        Else
                            Combo1.SetFocus

                            Exit Sub

                        End If
                    End If
                End If
                
                If Text4.Text = "" Then
                    Text4 = 1
                End If
                
                If Text7.Text = "" Then
                    Text7.Text = "."
                End If
                
                Dim i As Integer
                
                'Procedimiento para que la fila del & _
                 grid2 este llenada correctamente

                For i = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                            If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                Exit Sub

                            Else
                                Eliminafilas (i)
                                Grid2.ROW = Grid2.Rows - 1
                                Grid2.col = 1
                                Grid2.col = Grid2.col
                                Grid2.ROW = Grid2.ROW
                                Grid2.RowSel = Grid2.ROW
                                Grid2.ColSel = Grid2.col
                                MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                                Exit Sub

                            End If
                        End If
                    End If

                Next i
                
                ExportarExcel
                
                'En otro caso si el botón de Modificar esta editable
                        
                Actualiza = "Execute Actualizar111 "
                Actualiza = Actualiza & "'" & Text1.Text & "',"
                Actualiza = Actualiza & "" & Text3.Text & ","
                Actualiza = Actualiza & "'.',"
                Actualiza = Actualiza & "" & Text4.Text & ","
                Actualiza = Actualiza & "'" & Format(dt1, "yyyymmdd") & "',"
                Actualiza = Actualiza & "'S/Anticipo',"
                Actualiza = Actualiza & "'" & Format(DT3, "yyyymmdd") & "',"
                Actualiza = Actualiza & "0,"
                Actualiza = Actualiza & "'" & Text7.Text & "',"
                Actualiza = Actualiza & "" & oUsuario.UsuarioId & ""
                
                Error = False
                registro = 0
                Set mi_comando = Nothing
                'Comando que actualiza la Tela en la bd
                Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                
                If Error = True Then
                    
                    Call MyError.MensajeError
                    
                    Exit Sub

                End If
                    
                'Entra al procedimiento
                llenaGrid4
            
                Grid4.Rows = Grid4.Rows
                
                'Aoarece la pantalla de proceso
                FProceso.Visible = True
                Set_Barra
                LbProceso.Caption = " Espere un momento mientra se modifica el pedido."
                LbCaso.Caption = "Modificando..."
                RegTot = Grid2.Rows - 1
                
                'Procedimiento que actualiza registros
                For i = 1 To Grid2.Rows - 1
                    
                    'Barra de Estado del porcentaje que se & _
                     va recorriendo de acuerdo al guardado

                    If i < Grid2.Rows Then
                        DibujaBarra (i / RegTot)
                    End If
                
                    If Grid4.Rows > i Then
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                Error = False
                                
                                Call usersesion.Consulta("Execute Consulta556 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                                           
                                If Error = True Then
                                
                                    Call MyError.MensajeError
                                    
                                    Exit Sub

                                End If
                                
                                Set Label73.DataSource = mi_recordset
                                Label73.DataField = "CveRuta"
                                Set Label75.DataSource = mi_recordset
                                Label75.DataField = "CvePrenda"
                                Set Label76.DataSource = mi_recordset
                                Label76.DataField = "TipoPrenda"
                                
                                If Label73 = "" Then
                                    Label73 = 1
                                End If
                                
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Se busca la linea de la tela seleccionada
                                Error = False
                                
                                Call usersesion.Consulta("Execute Consulta557 '" & Grid2.TextMatrix(i, 3) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                If Error = True Then
                    
                                    Call MyError.MensajeError
                                    
                                    Exit Sub

                                End If
                                
                                Set Label69.DataSource = mi_recordset
                                Label69.DataField = "LinTela"
                                                                                             
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Saca la linea de la tela
                                Dim tela          As String

                                Dim CvePrendaProd As Integer
                                
                                tela = Right(Label69, 2)
                                
                                If Label76 = "Saco" Or Label76 = "Chaleco" Or Label76 = "Abrigo" Then
                                    If tela = "CD" Then
                                        CvePrendaProd = Label75 + 1
                                        
                                    Else
                                        CvePrendaProd = Label75
                                    End If

                                Else
                                    CvePrendaProd = Label75
                                End If
        
                                Actualiza = "Execute Actualizar112 "
                                Actualiza = Actualiza & "'" & Text1.Text & "',"
                                Actualiza = Actualiza & "" & i & ","
                                Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 1) & ","
                                Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 2) & "',"
                                Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 3) & "',"
                                Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 4) & ","
                                Actualiza = Actualiza & "'" & Grid2.TextMatrix(i, 5) & "',"
                                Actualiza = Actualiza & "0,"
                                Actualiza = Actualiza & "" & Label73 & ","
                                Actualiza = Actualiza & "" & Grid2.TextMatrix(i, 4) & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que actualiza la Tela en la bd
                                Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
                                
                                If Error = True Then
                
                                    Call MyError.MensajeError
                                    
                                    Exit Sub

                                End If
                            End If
                        End If

                    Else

                        'Comando que inserta registros
                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" Then
                                
                                If Grid2.TextMatrix(i, 4) = "" Then
                                    Grid2.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid2.TextMatrix(i, 5) = "" Then
                                    Grid2.TextMatrix(i, 5) = "."
                                End If
                                
                                'Se busca la clave de ruta de la prenda
                                Error = False
                                
                                Call usersesion.Consulta("Execute Consulta558 '" & Grid2.TextMatrix(i, 2) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                If Error = True Then
                    
                                    Call MyError.MensajeError
                                    
                                    Exit Sub

                                End If
                                
                                Set Label73.DataSource = mi_recordset
                                Label73.DataField = "CveRuta"
                                Set Label75.DataSource = mi_recordset
                                Label75.DataField = "CvePrenda"
                                Set Label76.DataSource = mi_recordset
                                Label76.DataField = "TipoPrenda"
                                
                                If Label73 = "" Then
                                    Label73 = 1
                                End If
                                
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Se busca la linea de la tela seleccionada
                                Error = False
                                
                                Call usersesion.Consulta("Execute Consulta559 '" & Grid2.TextMatrix(i, 3) & "'", mi_conexion, mi_recordset, Error, False)
                                
                                If Error = True Then
                    
                                    Call MyError.MensajeError
                                    
                                    Exit Sub

                                End If
                                
                                Set Label69.DataSource = mi_recordset
                                Label69.DataField = "LinTela"
                                                                                             
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                                                
                                tela = Right(Label69, 2)
                                
                                If Label76 = "Saco" Or Label76 = "Chaleco" Or Label76 = "Abrigo" Then
                                    If tela = "CD" Then
                                        CvePrendaProd = Label75 + 1
                                        
                                    Else
                                        CvePrendaProd = Label75
                                    End If

                                Else
                                    CvePrendaProd = Label75
                                End If
                                
                                'Datos a insertar
                            
                                Inserta = "Execute Agregar97 "
                                Inserta = Inserta & "'" & Text1.Text & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 0) & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 1) & ","
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 2) & "',"
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 3) & "',"
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 4) & ","
                                Inserta = Inserta & "'" & Grid2.TextMatrix(i, 5) & "',"
                                Inserta = Inserta & "0,"
                                Inserta = Inserta & "" & Label73 & ","
                                Inserta = Inserta & "" & CvePrendaProd & ","
                                Inserta = Inserta & "" & Grid2.TextMatrix(i, 4) & ""
                                
                                Error = False
                                registro = 0
                                Set mi_comando = Nothing
                                'Comando que inserta la nueva Tela en la bd
                                Call usersesion.InsertarDatos(Inserta, mi_conexion, mi_comando, registro, Error)
                                
                                If Error = True Then
                
                                    Call MyError.MensajeError
                                    
                                    Exit Sub

                                End If
                                
                            End If
                        End If
                    End If

                Next i
                
                'Oculta la pantalla de proceso
                FProceso.Visible = False
                
                If registro > 0 Then
                    Grid4.Clear
                    MsgBox "El registro ha sido modificado", vbInformation + vbOKOnly
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1 = ""
                    LimpiaControles
                    LlenaCombo1
                    llenamodelos
                    llenatelas
                    OcultarControles
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    BotonesInicial
                    Text1.SetFocus
                    
                End If
            End If
        End If

    Else
        'El pedido o expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Public Sub llenaGrid4()

    Dim i As Integer
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta560 '" & Text1.Text & "'", mi_conexion, mi_recordset, Error, False)

    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Coord"
    Label4 = Label4
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Modelo"
    Label14 = Label14
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "CveTela"
    Label20 = Label20
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "CostoAdicional"
    Label33 = Label33
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Observaciones"
    Label22 = Label22
    Set Label72.DataSource = mi_recordset
    Label72.DataField = "CveRuta"
    Label72 = Label72

    Grid4.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 1) = Label4  'Coordinado
        Grid4.TextMatrix(i, 2) = Label14  'Modelo
        Grid4.TextMatrix(i, 3) = Label20  'Clave Tela
        Grid4.TextMatrix(i, 4) = Label33  'Costo Adicional
        Grid4.TextMatrix(i, 5) = Label22  'Observaciones
        Grid4.TextMatrix(i, 6) = Label72  'CveRuta
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m As Integer

    'Elimina el registro de la tabla TPedXMod
    
    Elimina = "Execute Eliminar82 "
    Elimina = Elimina & "'" & Text1 & "',"
    Elimina = Elimina & "" & Grid2.TextMatrix(i, 0) & ""
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    'Comando que inserta la nueva Tela en la bd
    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
    
    'Elimina el registro de la tabla TPersonalXCan
    
    Elimina = "Execute Eliminar83 "
    Elimina = Elimina & "'" & Text1 & "',"
    Elimina = Elimina & "" & Grid2.TextMatrix(i, 0) & ""
    
    Error = False
    registro = 0
    Set mi_comando = Nothing
    'Comando que inserta la nueva Tela en la bd
    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
      
    'Se borra el registro del grid2
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    
    'Consulta para actualizar los consecutivos de TPedXMod
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta561 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Consec"
        
    m = 1
    
    While Not mi_recordset.EOF
        
        'Actualiza de nuevo los datos de la Tabla TPedXMod
            
        Actualiza = "Execute Actualizar114 "
        Actualiza = Actualiza & "'" & Text1.Text & "',"
        Actualiza = Actualiza & "" & Label34 & ","
        Actualiza = Actualiza & "" & m & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que actualiza
        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
    
        'Actualiza de nuevo los datos de la Tabla TPersonalXCan
            
        Actualiza = "Execute Actualizar115 "
        Actualiza = Actualiza & "'" & Text1.Text & "',"
        Actualiza = Actualiza & "" & Label34 & ","
        Actualiza = Actualiza & "" & m & ""
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que actualiza la Tela en la bd
        Call usersesion.ActualizarDatos(Actualiza, mi_conexion, mi_comando, registro, Error)
        
        m = m + 1
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Actualizamos el grid2
    ' Mostrar los números en las filas
    For m = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
            Grid2.TextMatrix(m, 0) = m
        End If

    Next
    
    'Consulta para saber si ya se calcularon totales en & _
     el pedido
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta562 '" & Text1 & "'", mi_conexion, mi_recordset, Error, False)
    
    Set Label41.DataSource = mi_recordset
    Label41.DataField = "NoPedido"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Si ya se calcularon totales, entonces los borra
    If Label41 <> "" Then
        
        Elimina = "Execute Eliminar84 '" & Text1 & "'"
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        'Comando que inserta la nueva Tela en la bd
        Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)

    End If

End Sub

Private Sub cmdEliminar_Click()
    MyStatus = Text1.Text
    
    'valida el status del pedido
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then
        
        If Text1.Text = "" Or cmdAgregar.Enabled = True Then
            MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
        Else
            'Clave de Acceso para poder eliminar un registro
            NoPedido = Text1.Text

            If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    
                Dim Borra As String

                Do
                    Borra = UCase(InputBox("Ingresa  tu  clave  para  que  puedas  realizar  la  acción  de  eliminar", Space(22) & "¡Uniformes Altima ! "))

                    If Borra <> "CLEARDAT" Then
                        MsgBox "Tu clave no es valida, intentalo de nuevo o Cancela", vbCritical, "Clave Incorrecta"
                    End If

                Loop Until Trim(Borra) = "" Or Trim(Borra) = "CLEARDAT"
                     
                If Trim(Borra) = "" Then
                    MsgBox "Se ha cancelado la acción para eliminar.", vbExclamation, "Uniformes Altima"
                ElseIf Trim(Borra) = "CLEARDAT" Then
                
                    OcultarControles
                    
                    'Aoarece la pantalla de proceso
                    FProceso.Visible = True
                    Set_Barra
                    LbProceso.Caption = " Espere un momento mientra se elimina el pedido."
                    LbCaso.Caption = "Eliminando..."
                    
                    DibujaBarra (1 / 2)
                    
                    'Elimina los datos de TPedXMod
                    
                    Elimina = "Execute Eliminar85 '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                    DibujaBarra (2 / 2)
                    
                    'Por ultimo elimina los datos de TPedidos
                    
                    Elimina = "Execute Eliminar86 '" & Text1 & "'"
                    
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    'Comando que inserta la nueva Tela en la bd
                    Call usersesion.EliminarDatos(Elimina, mi_conexion, mi_comando, registro, Error)
                    
                    'DesAparece la pantalla de proceso
                    FProceso.Visible = False
                    
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    
                    'Se cambian las propiedades de los controles
                    Text1 = ""
                    LlenaCombo1
                    llenamodelos
                    llenatelas
                    OcultarControles
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    InhabilitaControles
                    LimpiaControles
                    BotonesInicial
                    Text1.SetFocus
                    
                End If
            End If
        End If

    Else
        'El Expediente ya esta cerrado
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido ya esta en Producción !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Public Sub ExportarExcel()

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
    
    If HayImpresoraInstalada Then
        'Poner los margenes al doc. de excel
        
        With xlsApp.ActiveSheet.PageSetup
            .LeftMargin = .Application.CentimetersToPoints(1)
            .RightMargin = .Application.CentimetersToPoints(1)
            .TopMargin = .Application.CentimetersToPoints(1)
            .BottomMargin = .Application.CentimetersToPoints(1)
        End With

    End If
    
    'Aparece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    For iFila = 0 To Grid2.Rows - 2
            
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
    
    'Hacemos nuestro encabezado
    IColumna = (Grid2.Cols)

    iFila = Abs(IColumna / 2)
    xlsWkHoja.Cells(1, iFila) = Me.Caption
    xlsWkHoja.Cells(1, iFila).HorizontalAlignment = 3
    xlsWkHoja.Cells(1, iFila).VerticalAlignment = 2
    
    xlsWkHoja.Cells(3, 2) = "Pedido:"
    xlsWkHoja.Cells(3, 3) = Text1.Text
    xlsWkHoja.Cells(3, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 2).VerticalAlignment = 2
    xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
    xlsWkHoja.Cells(4, 2) = "Cliente:"
    xlsWkHoja.Cells(4, 3) = Me.Combo1
    xlsWkHoja.Cells(4, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, 2).VerticalAlignment = 2
    
    'Desplgamos y abrimos el doc. de excel y los controles
    xlsApp.Visible = True
    'xlsApp.UserControl = True
    
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    FProceso.Visible = False

End Sub

Private Sub combo1_Click()
    'Procedimiento para ver que el cliente que se selecciono & _
     sea correcto
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta563 '" & Combo1.Text & "'", mi_conexion, mi_recordset, Error, False)
    
    If mi_recordset.BOF = True Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Text3.Text = ""
        Combo1.SetFocus
    Else
        Text3 = mi_recordset("NumCliente").value
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
    
End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)

    'Procedimiento que valida la seleccion del combo
    If Combo1.Locked = False Then
        Error = False
        
        Call usersesion.Consulta("Execute Consulta564 '" & Combo1.Text & "'", mi_conexion, mi_recordset, Error, False)
        
        If mi_recordset.BOF = True Then
            MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
            mi_recordset.Close
            Set mi_recordset = Nothing
            KeepFocus = True
        Else
            Text3 = mi_recordset("NumCliente").value
            mi_recordset.Close
            Set mi_recordset = Nothing
        End If
    End If

End Sub

Private Sub Combo1_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select

End Sub

Private Sub Combo1_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If

    With Combo1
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
        End If

    End With

End Sub

Public Sub LlenaCombo1()
    'Procedimiento que llena el combo con los clientes de la bd
    Combo1.Clear
    
    Error = False
    
   
    
    Call usersesion.Consulta("Execute Consulta565", mi_conexion, mi_recordset, Error, False)
    
    While Not mi_recordset.EOF

        Me.Combo1.AddItem mi_recordset("NomCliente").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing
        
End Sub

Public Sub llenamodelos()

    'Llenar combo con los Modelos de la bd
    Combo4.Clear
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta566", mi_conexion, mi_recordset, Error, False)
    
    While Not mi_recordset.EOF

        Me.Combo4.AddItem mi_recordset("NoPrenda").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close   'Cerrar Recordset
    Set mi_recordset = Nothing

End Sub

Public Sub llenatelas()

    'Llenar combo con los Modelos de la bd
    Combo5.Clear
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta567", mi_conexion, mi_recordset, Error, False)
        
    While Not mi_recordset.EOF

        Me.Combo5.AddItem mi_recordset("CveTela").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close   'Cerrar Recordset
    Set mi_recordset = Nothing

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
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

Private Sub DibujaBarra1(ByVal Porcentaje1 As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de Porcentaje

    Dim strPorcentaje1 As String

    If Porcentaje1 < 0 Or Porcentaje1 > 100 Then

        Exit Sub

    End If

    strPorcentaje1 = Format(Porcentaje1, "#0 %")
    lblBarra1.Width = Porcentaje1 * lblfondo1.Width

    DoEvents
    lblPercentUp1.Caption = strPorcentaje1

    DoEvents
    lblPercentDown1.Caption = strPorcentaje1

    DoEvents
End Sub

Private Sub Set_Barra1()

    'Procedimiento que va llenando las barras
    With lblPercentDown1
        .Top = 0
        .Left = (lblfondo1.Width / 2) - (lblPercentDown1.Width / 2)
        .ForeColor = lblBarra1.BackColor
        .Height = lblfondo1.Height
    End With
    
    With lblPercentUp1
        .Top = lblPercentDown1.Top
        .Left = lblPercentDown1.Left
        .Height = lblPercentDown1.Height
        .Width = lblPercentDown1.Width
        .ForeColor = lblfondo1.BackColor
    End With

    With lblBarra1
        .Top = lblfondo1.Top
        .Left = lblfondo1.Left
        .Width = 0
        .Height = lblfondo1.Height
        .ZOrder 0
    End With

    DibujaBarra1 0
End Sub

Public Sub Cierre(ByRef vsconecction As String)
    
    'Consulta para Saber Si el Expediente no esta & _
     ya cerrado por produccion
    
    Error = False
    
    Call usersesion.Consulta("Execute Consulta568 '" & vsconecction & "'", mi_conexion, mi_recordset, Error, False)
    
    If mi_recordset.BOF Then
    
        vsconecction = "Permitir"
    
    ElseIf Not mi_recordset.EOF Then
        
        If mi_recordset("StatusCierre").value = "Cerrado" Then
            vsconecction = "Denegado"
        ElseIf mi_recordset("StatusCierre").value = "Abierto" Then
            vsconecction = "Permitir"
        Else
            vsconecction = "Permitir"
        End If
    
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    MyStatus = vsconecction

End Sub
