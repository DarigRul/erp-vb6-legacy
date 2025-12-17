VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatTelasModif 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Mantenimiento al Catálogo de Telas"
   ClientHeight    =   8505
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   12255
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8505
   ScaleWidth      =   12255
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   0
      Left            =   1080
      TabIndex        =   5
      Top             =   1200
      Width           =   1335
      _Version        =   524288
      _ExtentX        =   2355
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   1
      Left            =   9300
      TabIndex        =   7
      Top             =   1200
      Width           =   2775
      _Version        =   524288
      _ExtentX        =   4895
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      DecimalPlaces   =   "0"
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   2
      Left            =   7800
      TabIndex        =   67
      Top             =   9420
      Visible         =   0   'False
      Width           =   1335
      _Version        =   524288
      _ExtentX        =   2355
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      DecimalPlaces   =   "0"
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin VB.Frame FraTela 
      Caption         =   "Muestra de tela"
      Height          =   2175
      Left            =   7680
      TabIndex        =   68
      Top             =   1620
      Width           =   4395
      Begin VB.PictureBox PctTela 
         AutoRedraw      =   -1  'True
         Height          =   1635
         Left            =   1980
         ScaleHeight     =   105
         ScaleMode       =   3  'Pixel
         ScaleWidth      =   141
         TabIndex        =   70
         TabStop         =   0   'False
         Top             =   300
         Width           =   2175
      End
      Begin VB.CommandButton BtnAgregarimg 
         Caption         =   "Agregar Accion"
         Height          =   360
         Left            =   240
         TabIndex        =   69
         Top             =   420
         Width           =   1530
      End
   End
   Begin MSComDlg.CommonDialog OpenFile 
      Left            =   7860
      Top             =   7860
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
      DialogTitle     =   "Imegen de Tela"
      Filter          =   "*.jpg"
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1080
      MaxLength       =   10
      TabIndex        =   0
      Top             =   360
      Width           =   1335
   End
   Begin VB.Frame Frame1 
      Caption         =   "Tonos de habilitación"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3555
      Left            =   180
      TabIndex        =   37
      Top             =   3900
      Width           =   11955
      Begin ACTIVESKINLibCtl.SkinLabel SkiEnContraste 
         Height          =   255
         Index           =   0
         Left            =   4740
         OleObjectBlob   =   "CatTelasModif.frx":0000
         TabIndex        =   64
         Top             =   2460
         Width           =   1095
      End
      Begin VB.TextBox T3 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   5
         Left            =   10380
         Locked          =   -1  'True
         MaxLength       =   15
         TabIndex        =   59
         Top             =   1020
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   6
         Left            =   8940
         MaxLength       =   15
         TabIndex        =   28
         Top             =   1380
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   7
         Left            =   8940
         MaxLength       =   15
         TabIndex        =   58
         Top             =   1740
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   8
         Left            =   10500
         MaxLength       =   15
         TabIndex        =   57
         Top             =   2760
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   9
         Left            =   10500
         MaxLength       =   15
         TabIndex        =   56
         Top             =   3180
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   5
         ItemData        =   "CatTelasModif.frx":006C
         Left            =   6660
         List            =   "CatTelasModif.frx":006E
         TabIndex        =   11
         Top             =   1020
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   6
         ItemData        =   "CatTelasModif.frx":0070
         Left            =   6660
         List            =   "CatTelasModif.frx":0072
         TabIndex        =   15
         Top             =   1380
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   7
         ItemData        =   "CatTelasModif.frx":0074
         Left            =   6660
         List            =   "CatTelasModif.frx":0076
         TabIndex        =   19
         Top             =   1740
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   8
         ItemData        =   "CatTelasModif.frx":0078
         Left            =   8220
         List            =   "CatTelasModif.frx":007A
         TabIndex        =   54
         Top             =   2760
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   9
         ItemData        =   "CatTelasModif.frx":007C
         Left            =   8220
         List            =   "CatTelasModif.frx":007E
         TabIndex        =   53
         Top             =   3120
         Visible         =   0   'False
         Width           =   2175
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   3
         ItemData        =   "CatTelasModif.frx":0080
         Left            =   6660
         List            =   "CatTelasModif.frx":0082
         TabIndex        =   24
         Top             =   3120
         Width           =   1395
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   2
         ItemData        =   "CatTelasModif.frx":0084
         Left            =   4680
         List            =   "CatTelasModif.frx":0086
         TabIndex        =   23
         Top             =   3120
         Width           =   1395
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   1
         ItemData        =   "CatTelasModif.frx":0088
         Left            =   6660
         List            =   "CatTelasModif.frx":008A
         TabIndex        =   22
         Top             =   2760
         Width           =   1395
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         ItemData        =   "CatTelasModif.frx":008C
         Left            =   4680
         List            =   "CatTelasModif.frx":008E
         TabIndex        =   21
         Top             =   2760
         Width           =   1395
      End
      Begin VB.TextBox T1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   9
         Left            =   10380
         MaxLength       =   15
         TabIndex        =   20
         Top             =   1740
         Width           =   1335
      End
      Begin VB.TextBox T1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   8
         Left            =   4620
         MaxLength       =   15
         TabIndex        =   18
         Top             =   1740
         Width           =   1335
      End
      Begin VB.TextBox T1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   6
         Left            =   4620
         MaxLength       =   15
         TabIndex        =   14
         Top             =   1380
         Width           =   1335
      End
      Begin VB.TextBox T1 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   7
         Left            =   10380
         MaxLength       =   15
         TabIndex        =   16
         Top             =   1380
         Width           =   1335
      End
      Begin VB.ComboBox Combo3 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   1
         ItemData        =   "CatTelasModif.frx":0090
         Left            =   8940
         List            =   "CatTelasModif.frx":0092
         TabIndex        =   12
         Top             =   1020
         Width           =   1395
      End
      Begin VB.ComboBox Combo3 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         ItemData        =   "CatTelasModif.frx":0094
         Left            =   3180
         List            =   "CatTelasModif.frx":0096
         TabIndex        =   10
         Top             =   1020
         Width           =   1395
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   4
         Left            =   2280
         MaxLength       =   15
         TabIndex        =   52
         Top             =   3120
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   3
         Left            =   2280
         MaxLength       =   15
         TabIndex        =   51
         Top             =   2760
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   2
         Left            =   3180
         MaxLength       =   15
         TabIndex        =   50
         Top             =   1740
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   1
         Left            =   3180
         MaxLength       =   15
         TabIndex        =   27
         Top             =   1380
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox T3 
         BackColor       =   &H8000000F&
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Index           =   0
         Left            =   4620
         Locked          =   -1  'True
         MaxLength       =   15
         TabIndex        =   49
         Top             =   1020
         Width           =   1335
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   4
         ItemData        =   "CatTelasModif.frx":0098
         Left            =   180
         List            =   "CatTelasModif.frx":009A
         TabIndex        =   48
         Top             =   3120
         Visible         =   0   'False
         Width           =   1995
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   3
         ItemData        =   "CatTelasModif.frx":009C
         Left            =   180
         List            =   "CatTelasModif.frx":009E
         TabIndex        =   47
         Top             =   2760
         Visible         =   0   'False
         Width           =   1995
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   2
         ItemData        =   "CatTelasModif.frx":00A0
         Left            =   900
         List            =   "CatTelasModif.frx":00A2
         TabIndex        =   17
         Top             =   1740
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   1
         ItemData        =   "CatTelasModif.frx":00A4
         Left            =   900
         List            =   "CatTelasModif.frx":00A6
         TabIndex        =   13
         Top             =   1380
         Width           =   2175
      End
      Begin VB.ComboBox Combo2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Index           =   0
         ItemData        =   "CatTelasModif.frx":00A8
         Left            =   900
         List            =   "CatTelasModif.frx":00AA
         TabIndex        =   9
         Top             =   1020
         Width           =   2175
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatTelasModif.frx":00AC
         TabIndex        =   38
         Top             =   1080
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatTelasModif.frx":0114
         TabIndex        =   39
         Top             =   1440
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "CatTelasModif.frx":017A
         TabIndex        =   40
         Top             =   1800
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   270
         Left            =   3840
         OleObjectBlob   =   "CatTelasModif.frx":01E4
         TabIndex        =   41
         Top             =   2760
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   270
         Left            =   3840
         OleObjectBlob   =   "CatTelasModif.frx":0250
         TabIndex        =   42
         Top             =   3120
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   255
         Left            =   4680
         OleObjectBlob   =   "CatTelasModif.frx":02BC
         TabIndex        =   43
         Top             =   660
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   255
         Left            =   10440
         OleObjectBlob   =   "CatTelasModif.frx":0338
         TabIndex        =   44
         Top             =   660
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiMarca 
         Height          =   255
         Index           =   0
         Left            =   1020
         OleObjectBlob   =   "CatTelasModif.frx":03B4
         TabIndex        =   45
         Top             =   660
         Width           =   1935
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   255
         Left            =   3300
         OleObjectBlob   =   "CatTelasModif.frx":041C
         TabIndex        =   46
         Top             =   660
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiMarca 
         Height          =   255
         Index           =   2
         Left            =   6780
         OleObjectBlob   =   "CatTelasModif.frx":0492
         TabIndex        =   55
         Top             =   660
         Width           =   1935
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   255
         Left            =   9060
         OleObjectBlob   =   "CatTelasModif.frx":04FA
         TabIndex        =   60
         Top             =   660
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   255
         Left            =   1020
         OleObjectBlob   =   "CatTelasModif.frx":0570
         TabIndex        =   61
         Top             =   300
         Width           =   4875
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   255
         Left            =   6780
         OleObjectBlob   =   "CatTelasModif.frx":05DC
         TabIndex        =   62
         Top             =   300
         Width           =   4875
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel18 
         Height          =   255
         Index           =   1
         Left            =   5040
         OleObjectBlob   =   "CatTelasModif.frx":0652
         TabIndex        =   63
         Top             =   2220
         Width           =   2955
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiEnContraste 
         Height          =   255
         Index           =   1
         Left            =   6600
         OleObjectBlob   =   "CatTelasModif.frx":06DE
         TabIndex        =   65
         Top             =   2460
         Width           =   1515
      End
   End
   Begin VB.TextBox T1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1155
      Index           =   5
      Left            =   1140
      MaxLength       =   100
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   8
      Top             =   1680
      Width           =   5775
   End
   Begin VB.TextBox T1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   4
      Left            =   3600
      MaxLength       =   30
      TabIndex        =   6
      Top             =   1200
      Width           =   3315
   End
   Begin VB.TextBox T1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   2
      Left            =   1080
      MaxLength       =   5
      TabIndex        =   2
      Top             =   780
      Width           =   1335
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   0
      ItemData        =   "CatTelasModif.frx":0754
      Left            =   9300
      List            =   "CatTelasModif.frx":0756
      TabIndex        =   4
      Top             =   780
      Width           =   2775
   End
   Begin VB.TextBox T1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Index           =   3
      Left            =   3600
      MaxLength       =   100
      TabIndex        =   3
      Top             =   780
      Width           =   3315
   End
   Begin VB.TextBox T1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Index           =   1
      Left            =   3600
      MaxLength       =   100
      TabIndex        =   1
      Top             =   360
      Width           =   8475
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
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
      Index           =   1
      Left            =   11265
      MouseIcon       =   "CatTelasModif.frx":0758
      MousePointer    =   99  'Custom
      Picture         =   "CatTelasModif.frx":0A62
      Style           =   1  'Graphical
      TabIndex        =   26
      Top             =   7620
      Width           =   855
   End
   Begin VB.CommandButton Boton 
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
      Index           =   0
      Left            =   10095
      MouseIcon       =   "CatTelasModif.frx":172C
      MousePointer    =   99  'Custom
      Picture         =   "CatTelasModif.frx":1A36
      Style           =   1  'Graphical
      TabIndex        =   25
      Top             =   7620
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   9060
      Top             =   7860
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   12255
      DesignHeight    =   8505
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   9645
      OleObjectBlob   =   "CatTelasModif.frx":2700
      Top             =   7860
   End
   Begin VB.Label lblCostoPromedio 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Costo Promedio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   1
      Left            =   8040
      TabIndex        =   66
      Top             =   1260
      Width           =   1170
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Ancho Tela"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   180
      TabIndex        =   36
      Top             =   1260
      Width           =   825
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Indicaciones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   180
      TabIndex        =   35
      Top             =   1740
      Width           =   900
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Color Ventas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2580
      TabIndex        =   34
      Top             =   1260
      Width           =   900
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Línea Tela"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   180
      TabIndex        =   33
      Top             =   780
      Width           =   780
   End
   Begin VB.Label lblCostoPromedio 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Familia de Composicion"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   7560
      TabIndex        =   32
      Top             =   840
      Width           =   1650
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Composición"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2580
      TabIndex        =   31
      Top             =   795
      Width           =   900
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   2580
      TabIndex        =   30
      Top             =   420
      Width           =   1125
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Tela"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   180
      TabIndex        =   29
      Top             =   420
      Width           =   1125
   End
End
Attribute VB_Name = "CatTelasModif"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim usersesion         As New Procesos
Dim mi_conexion        As ADODB.Connection
Dim mi_recordset       As ADODB.Recordset
Dim Query              As String
Dim mi_comando         As Command
Dim Error              As Boolean
Dim registro           As Integer
Dim xConta             As Integer
Dim XEmpresaId         As Integer
Dim vFamComposicionId0 As Integer
Dim vMarcaId0          As Integer, vMarcaId1 As Integer, vMarcaId2 As Integer, vMarcaId3 As Integer, vMarcaId4 As Integer
Dim vMarcaId5          As Integer, vMarcaId6 As Integer, vMarcaId7 As Integer, vMarcaId8 As Integer, vMarcaId9 As Integer
Dim vForroId0          As Integer, vForroId1 As Integer
Dim vColorId0          As Integer, vColorId1 As Integer, vColorId2 As Integer, vColorId3 As Integer
Dim FName As String
Dim RutaM As String, RutaN As String




Private Sub Boton_Click(Index As Integer)
    Select Case Index
        Case 0
            guardar
        Case 1
            Unload Me
    End Select
End Sub


Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then
        vFamComposicionId0 = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub Combo1_GotFocus(Index As Integer)
    DesplegarAutoCombo Combo1(Index), True
End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
'    If KeyTrim = 13 Then
'    SendKeys (vbTab)
'    End If
End Sub

Private Sub Combo1_Keyup(Index As Integer, KeyCode As Integer, Shift As Integer)
    AutoCompletarCombo Combo1(Index), Index, KeyCode
End Sub

Private Sub Combo2_Click(Index As Integer)

    If Index = 0 Then
        vMarcaId0 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 1 Then
        vMarcaId1 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 2 Then
        vMarcaId2 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 3 Then
        vMarcaId3 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 4 Then
        vMarcaId4 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 5 Then
        vMarcaId5 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 6 Then
        vMarcaId6 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 7 Then
        vMarcaId7 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 8 Then
        vMarcaId8 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    ElseIf Index = 9 Then
        vMarcaId9 = Combo2(Index).ItemData(Combo2(Index).ListIndex)
    End If

End Sub

Private Sub Combo2_GotFocus(Index As Integer)
    DesplegarAutoCombo Combo2(Index), True
End Sub

Private Sub Combo2_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys (vbTab)
    End If
End Sub

Private Sub Combo2_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    AutoCompletarCombo Combo2(Index), Index, KeyCode
End Sub

Private Sub combo3_Click(Index As Integer)

    If Index = 0 Then
        vForroId0 = Combo3(Index).ItemData(Combo3(Index).ListIndex)
    ElseIf Index = 1 Then
        vForroId1 = Combo3(Index).ItemData(Combo3(Index).ListIndex)
    End If

    xQuery = "Execute Consultaforros2"

    Dim vCadena As String

    Select Case Index

        Case 0
            vCadena = UCase(Combo3(0).Text)

            If vCadena = "SIN DEFINIR" Or vCadena = "S/F" Then
                T3(0).Text = ""
            
            Else
                xQuery = xQuery & "'" & Trim(Combo3(0).Text) & "'"
                vCadena = UCase(Combo3(0).Text)
                '               vCadena = cveforr

                Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
                
                T3(0).Text = mi_recordset.Fields("CveProveedor")
     
            End If

        Case 1
            vCadena = UCase(Combo3(0).Text)

            If vCadena = "SIN DEFINIR" Or vCadena = "S/F" Then
                T3(0).Text = ""
            Else
                xQuery = xQuery & "'" & Trim(Combo3(1).Text) & "'"
                vCadena = UCase(Combo3(1).Text)
                '               vCadena = cveforr

                Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
                
                T3(5).Text = mi_recordset.Fields("CveProveedor")
            End If

    End Select
    
End Sub

Private Sub Combo3_GotFocus(Index As Integer)
    DesplegarAutoCombo Combo3(Index), True
End Sub

Private Sub Combo3_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys (vbTab)
    End If
End Sub

Private Sub Combo3_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    AutoCompletarCombo Combo3(Index), Index, KeyCode
End Sub

Private Sub Combo3_LostFocus(Index As Integer)

    xQuery = "Execute Consultaforros2"

    Dim vCadena As String

    '    Dim cveforr As String

    '    Select Case Index
    '        Case 0
    '              vCadena = UCase(Combo3(0).Text)
    '            If vCadena = "SIN DEFINIR" Or vCadena = "S/F" Then
    '                T3(0).Text = ""
    '            Else
    '                xQuery = xQuery & "'" & Trim(Combo3(0).Text) & "'"
    '                vCadena = UCase(Combo3(0).Text)
    ''               vCadena = cveforr
    '
    '                Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
    '
    '                T3(0).Text = mi_recordset.Fields("CveProveedor")
    '
    '            End If
    '        Case 1
    '             vCadena = UCase(Combo3(0).Text)
    '            If vCadena = "SIN DEFINIR" Or vCadena = "S/F" Then
    '                T3(0).Text = ""
    '            Else
    '                xQuery = xQuery & "'" & Trim(Combo3(1).Text) & "'"
    '                vCadena = UCase(Combo3(1).Text)
    ''               vCadena = cveforr
    '
    '                Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
    '
    '                T3(5).Text = mi_recordset.Fields("CveProveedor")
    '            End If
    '    End Select
End Sub

Private Sub Combo4_Click(Index As Integer)

    If Index = 0 Then
        vColorId0 = Combo4(Index).ItemData(Combo4(Index).ListIndex)
    ElseIf Index = 1 Then
        vColorId1 = Combo4(Index).ItemData(Combo4(Index).ListIndex)
    ElseIf Index = 2 Then
        vColorId2 = Combo4(Index).ItemData(Combo4(Index).ListIndex)
    ElseIf Index = 3 Then
        vColorId3 = Combo4(Index).ItemData(Combo4(Index).ListIndex)
    End If

End Sub

Private Sub Combo4_GotFocus(Index As Integer)
    DesplegarAutoCombo Combo4(Index), True
End Sub

Private Sub Combo4_KeyPress(Index As Integer, KeyAscii As Integer)
If KeyAscii = 13 Then
    SendKeys (vbTab)
    End If
End Sub

Private Sub Combo4_KeyUp(Index As Integer, KeyCode As Integer, Shift As Integer)
    AutoCompletarCombo Combo4(Index), Index, KeyCode
End Sub

Private Sub AutoCompletarCombo(vCombo As ComboBox, vIndex As Integer, vKeyCode As Integer)

    Static cadena As String

    Dim i         As Long

    With vCombo

        ' si pesionamos las teclas de las flechas sale de la rutina
        Select Case vKeyCode

            Case 37 To 40

                Exit Sub

        End Select

        ' verifica que no se presionó la tecla backspace
        If vKeyCode <> vbKeyBack Then
            cadena = Mid(.Text, 1, Len(.Text) - .SelLength)
        Else

            '...tecla backspace
            If cadena <> "" Then
                cadena = Mid(cadena, 1, Len(cadena) - 1)
            End If
        End If

        For i = 0 To .ListCount - 1

            If UCase(cadena) = UCase(Mid(.List(i), 1, Len(cadena))) Then
                .ListIndex = i

                Exit For

            End If

        Next

        ' Selecciona
        .SelStart = Len(cadena)
        .SelLength = Len(.Text)

        If .ListIndex = -1 Then
            ' color de fondo del combo en caso de que no hay coincidencias
            .BackColor = COLOR_NO_ENCONTRADO

            Select Case UCase(vCombo.Name)

                Case "COMBO1"

                    If vIndex = 0 Then
                        vFamComposicionId0 = 0
                    End If

                Case "COMBO2"

                    If vIndex = 0 Then
                        vMarcaId0 = 0
                    ElseIf vIndex = 1 Then
                        vMarcaId1 = 0
                    ElseIf vIndex = 2 Then
                        vMarcaId2 = 0
                    ElseIf vIndex = 3 Then
                        vMarcaId3 = 0
                    ElseIf vIndex = 4 Then
                        vMarcaId4 = 0
                    ElseIf vIndex = 5 Then
                        vMarcaId5 = 0
                    ElseIf vIndex = 6 Then
                        vMarcaId6 = 0
                    ElseIf vIndex = 7 Then
                        vMarcaId7 = 0
                    ElseIf vIndex = 8 Then
                        vMarcaId8 = 0
                    ElseIf vIndex = 9 Then
                        vMarcaId9 = 0
                    End If

                Case "COMBO3"

                    If vIndex = 0 Then
                        vForroId0 = 0
                    ElseIf vIndex = 1 Then
                        vForroId1 = 0
                    End If

                Case "COMBO4"

                    If vIndex = 0 Then
                        vColorId0 = 0
                    ElseIf vIndex = 1 Then
                        vColorId1 = 0
                    ElseIf vIndex = 2 Then
                        vColorId2 = 0
                    ElseIf vIndex = 3 Then
                        vColorId3 = 0
                    End If

            End Select

        Else
            ' Backcolor normal cuando hay coincidencia
            .BackColor = COLOR_NORMAL

            Select Case UCase(vCombo.Name)

                Case "COMBO1"

                    If vIndex = 0 Then
                        vFamComposicionId0 = .ItemData(.ListIndex)
                    End If

                Case "COMBO2"

                    If vIndex = 0 Then
                        vMarcaId0 = .ItemData(.ListIndex)
                    ElseIf vIndex = 1 Then
                        vMarcaId1 = .ItemData(.ListIndex)
                    ElseIf vIndex = 2 Then
                        vMarcaId2 = .ItemData(.ListIndex)
                    ElseIf vIndex = 3 Then
                        vMarcaId3 = .ItemData(.ListIndex)
                    ElseIf vIndex = 4 Then
                        vMarcaId4 = .ItemData(.ListIndex)
                    ElseIf vIndex = 5 Then
                        vMarcaId5 = .ItemData(.ListIndex)
                    ElseIf vIndex = 6 Then
                        vMarcaId6 = .ItemData(.ListIndex)
                    ElseIf vIndex = 7 Then
                        vMarcaId7 = .ItemData(.ListIndex)
                    ElseIf vIndex = 8 Then
                        vMarcaId8 = .ItemData(.ListIndex)
                    ElseIf vIndex = 9 Then
                        vMarcaId9 = .ItemData(.ListIndex)
                    End If

                Case "COMBO3"

                    If vIndex = 0 Then
                        vForroId0 = .ItemData(.ListIndex)
                    ElseIf vIndex = 1 Then
                        vForroId1 = .ItemData(.ListIndex)
                    End If

                Case "COMBO4"

                    If vIndex = 0 Then
                        vColorId0 = .ItemData(.ListIndex)
                    ElseIf vIndex = 1 Then
                        vColorId1 = .ItemData(.ListIndex)
                    ElseIf vIndex = 2 Then
                        vColorId2 = .ItemData(.ListIndex)
                    ElseIf vIndex = 3 Then
                        vColorId3 = .ItemData(.ListIndex)
                    End If

            End Select

        End If

    End With

End Sub










Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        '.SelStart = 0
        '.SelLength = Len(.Text)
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
            SendKeys (vbTab)
   
        Case Else

            Select Case Index

                Case 0, 2, 6 To 9
                    KeyAscii = Asc(UCase(Chr$(KeyAscii)))  'Convierte a mayusculas
            End Select

            '        Case 39 'No admite el apostrofo
            '            KeyAscii = 0
            '        Case 0 To 38, 40 To 255 'admite los demas caracteres
            '            KeyAscii = Asc(Chr(KeyAscii))
            ''        Case Else
            ''            KeyAscii = 0
    End Select

End Sub

Private Sub T2_GotFocus(Index As Integer)

    With T2(Index)
        .SetSelection 0, Len(T2(Index).Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T2_LostFocus(Index As Integer)

    With T2(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T2(Index).Text = Trim(T2(Index).Text)
End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0

                    If T1(4).Enabled Then
                        T1(4).SetFocus
                    End If

                Case 1 To 1
                    SendKeys (vbTab)

                Case 2

                    If T1(0).Enabled Then
                        T1(0).SetFocus
                    Else
                        T1(1).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub T3_GotFocus(Index As Integer)

    With T3(Index)
        .SelStart = Len(.Text)
        '.SelStart = 0
        '.SelLength = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T3_LostFocus(Index As Integer)

    With T3(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T3(Index).Text = Trim(T3(Index).Text)
End Sub

Private Sub T3_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 8

                    SendKeys (vbTab)

                Case 9

                    If T2(1).Enabled Then
                        T2(1).SetFocus
                    End If

            End Select

        Case Else

            Select Case Index

                Case 0, 2, 6 To 9
                    KeyAscii = Asc(UCase(Chr$(KeyAscii)))  'Convierte a mayusculas
            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oDatosCatalogo.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo

        Case "R" 'Reactivar
            Reactivar
    End Select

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

    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If

    Set CatTelas = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vFamComposicionId0 = 0
    vMarcaId0 = 0: vMarcaId1 = 0: vMarcaId2 = 0: vMarcaId3 = 0: vMarcaId4 = 0
    vMarcaId5 = 0: vMarcaId6 = 0: vMarcaId7 = 0: vMarcaId8 = 0: vMarcaId9 = 0
    vForroId0 = 0: vForroId1 = 0
    vColorId0 = 0: vColorId1 = 0: vColorId2 = 0: vColorId3 = 0

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
        LimiteTextoCombo Combo1(xConta), 50
    Next

    For xConta = Combo2.LBound To Combo2.UBound
        Combo2(xConta).Text = ""
        LimiteTextoCombo Combo2(xConta), 20
    Next

    For xConta = Combo3.LBound To Combo3.UBound
        Combo3(xConta).Text = ""
        LimiteTextoCombo Combo3(xConta), 11
    Next

    For xConta = Combo4.LBound To Combo4.UBound
        Combo4(xConta).Text = ""
        LimiteTextoCombo Combo4(xConta), 20
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = ""
    Next

    For xConta = T3.LBound To T3.UBound
        T3(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Enabled = Activar
    Next

    For xConta = Combo2.LBound To Combo2.UBound
        Combo2(xConta).Enabled = Activar
    Next

    For xConta = Combo3.LBound To Combo3.UBound
        Combo3(xConta).Enabled = Activar
    Next

    For xConta = Combo4.LBound To Combo4.UBound
        Combo4(xConta).Enabled = Activar
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Enabled = Activar
        T2(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T2(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    For xConta = T3.LBound To T3.UBound
        T3(xConta).Enabled = Activar
        T3(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T3(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    'T1(0).Locked = IIf(oDatosCatalogo.Boton = "N", False, True)
    T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)
    vFamComposicionId0 = 0
    xQuery = "Execute ComboFamComposicionTelas"

    With Combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0

        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub Llenacombo2(pIndice As Integer)
    vMarcaId0 = 0: vMarcaId1 = 0: vMarcaId2 = 0: vMarcaId3 = 0: vMarcaId4 = 0
    vMarcaId5 = 0: vMarcaId6 = 0: vMarcaId7 = 0: vMarcaId8 = 0: vMarcaId9 = 0
    xQuery = "Execute ComboMarcas"

    With Combo2(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0

        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub LlenaCombo3(pIndice As Integer)
    vForroId0 = 0: vForroId1 = 0
    xQuery = "Execute ComboForros"

    With Combo3(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0

        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")
                mi_recordset.MoveNext
                '                T3(0) = mi_recordset.Fields("ClaveProveedor")
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub LlenaCombo4(pIndice As Integer)
    vColorId0 = 0: vColorId1 = 0: vColorId2 = 0: vColorId3 = 0
    xQuery = "Execute ComboColores"

    With Combo4(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0

        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub Nuevo()
    Controles1 True

    For xConta = Combo1.LBound To Combo1.UBound
        LlenaCombo1 xConta: Combo1(xConta).Text = "Sin Definir" 'Familia Composición
    Next

    For xConta = Combo2.LBound To Combo2.UBound
        Llenacombo2 xConta: Combo2(xConta).Text = "Sin Definir" 'Marcas
    Next

    For xConta = Combo3.LBound To Combo3.UBound
        LlenaCombo3 xConta: Combo3(xConta).Text = "Sin Definir" 'Forros
    Next

    For xConta = Combo4.LBound To Combo4.UBound
        LlenaCombo4 xConta: Combo4(xConta).Text = "Sin Definir" 'Colores
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = 0
    Next

    For xConta = T3.LBound To T3.UBound
        T3(xConta).Text = ""
    Next

    If T1(0).Enabled Then
        T1(0).SetFocus
    Else
        T1(1).SetFocus
    End If
    BtnAgregarimg.Caption = "Seleccionar"
    

End Sub

Private Sub guardar()
    RutaM = "\\192.168.0.242\Base\Catalogo_Digital_Telas\Miniaturas\"
    RutaN = "\\192.168.0.242\Base\Catalogo_Digital_Telas\Normales\"

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarTela "
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(3).Text) & "',"
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "" & Trim(T2(1).value) & ","
        xQuery = xQuery & "" & Trim(T2(2).value) & ","
        xQuery = xQuery & "'" & Trim(T1(5).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(4).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(7).Text) & "',"
        xQuery = xQuery & "" & vFamComposicionId0 & ","
        xQuery = xQuery & "'" & Trim(T1(8).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(9).Text) & "',"
        xQuery = xQuery & "" & vForroId0 & ","
        xQuery = xQuery & "" & vForroId1 & ","
        xQuery = xQuery & "" & vColorId0 & ","
        xQuery = xQuery & "" & vColorId1 & ","
        xQuery = xQuery & "" & vColorId2 & ","
        xQuery = xQuery & "" & vColorId3 & ","
        xQuery = xQuery & "" & vMarcaId0 & ","
        xQuery = xQuery & "" & vMarcaId1 & ","
        xQuery = xQuery & "" & vMarcaId2 & ","
        xQuery = xQuery & "" & vMarcaId3 & ","
        xQuery = xQuery & "" & vMarcaId4 & ","
        xQuery = xQuery & "'" & Trim(T3(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(3).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(4).Text) & "',"
        xQuery = xQuery & "" & vMarcaId5 & ","
        xQuery = xQuery & "" & vMarcaId6 & ","
        xQuery = xQuery & "" & vMarcaId7 & ","
        xQuery = xQuery & "" & vMarcaId8 & ","
        xQuery = xQuery & "" & vMarcaId9 & ","
        xQuery = xQuery & "'" & Trim(T3(5).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(7).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(8).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(9).Text) & "',"
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If FName = "" Then
            MsgBox "La Tela se dio de alta sin imagen"
        Else
        
        
            SavePicture PctTela.Picture, RutaN & T1(0) & ".jpg"
            PctTela.ScaleMode = 1
            PctTela.AutoRedraw = True
            PctTela.PaintPicture PctTela.Picture, 0, 0, PctTela.ScaleWidth, PctTela.ScaleHeight
     
     
            PctTela.Picture = LoadPicture(OpenFile.FileName)
     
            PctTela.ScaleMode = 1
            PctTela.AutoRedraw = True
            PctTela.PaintPicture PctTela.Picture, 0, 0, PctTela.ScaleWidth, PctTela.ScaleHeight
            PctTela.Picture = PctTela.Image
     
            SavePicture PctTela.Picture, RutaM & T1(0) & ".jpg"
            FName = ""
     
        End If
        
        If registro > 0 Then
        
            MsgBox "Se ha agregado el registro", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarTela "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(3).Text) & "',"
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "" & Trim(T2(1).value) & ","
        xQuery = xQuery & "" & Trim(T2(2).value) & ","
        xQuery = xQuery & "'" & Trim(T1(5).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(4).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(7).Text) & "',"
        xQuery = xQuery & "" & vFamComposicionId0 & ","
        xQuery = xQuery & "'" & Trim(T1(8).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(9).Text) & "',"
        xQuery = xQuery & "" & vForroId0 & ","
        xQuery = xQuery & "" & vForroId1 & ","
        xQuery = xQuery & "" & vColorId0 & ","
        xQuery = xQuery & "" & vColorId1 & ","
        xQuery = xQuery & "" & vColorId2 & ","
        xQuery = xQuery & "" & vColorId3 & ","
        xQuery = xQuery & "" & vMarcaId0 & ","
        xQuery = xQuery & "" & vMarcaId1 & ","
        xQuery = xQuery & "" & vMarcaId2 & ","
        xQuery = xQuery & "" & vMarcaId3 & ","
        xQuery = xQuery & "" & vMarcaId4 & ","
        xQuery = xQuery & "'" & Trim(T3(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(1).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(2).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(3).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(4).Text) & "',"
        xQuery = xQuery & "" & vMarcaId5 & ","
        xQuery = xQuery & "" & vMarcaId6 & ","
        xQuery = xQuery & "" & vMarcaId7 & ","
        xQuery = xQuery & "" & vMarcaId8 & ","
        xQuery = xQuery & "" & vMarcaId9 & ","
        xQuery = xQuery & "'" & Trim(T3(5).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(6).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(7).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(8).Text) & "',"
        xQuery = xQuery & "'" & Trim(T3(9).Text) & "',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        If FName <> "" Then
        
            If Dir$(RutaM & T1(0) & ".jpg") <> "" Then
                Kill (RutaM & T1(0) & ".jpg")
            Else
            
            End If
        
            If Dir$(RutaN & T1(0) & ".jpg") <> "" Then
                Kill (RutaN & T1(0) & ".jpg")
            Else
            
            End If
         
            If FName = "" Then
                MsgBox "La Tela se modifico sin imagen"
            Else
                SavePicture PctTela.Picture, RutaN & T1(0) & ".jpg"
                PctTela.ScaleMode = 1
                PctTela.AutoRedraw = True
                PctTela.PaintPicture PctTela.Picture, 1, 1, PctTela.ScaleWidth, PctTela.ScaleHeight
                PctTela.Picture = PctTela.Image
     
                SavePicture PctTela.Picture, RutaM & T1(0) & ".jpg"
        
                PctTela.Picture = LoadPicture(OpenFile.FileName)
                PctTela.Width = 16000
                PctTela.Height = 12000
                    
                PctTela.ScaleMode = 1
                PctTela.AutoRedraw = True
                PctTela.PaintPicture PctTela.Picture, 1, 1, PctTela.ScaleWidth, PctTela.ScaleHeight
                PctTela.Picture = PctTela.Image
     
                
                FName = ""
     
            End If
        
        End If
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    xMsjValidacion = ""

    'Valida la información del formulario

    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave Tela"

        If T1(0).Enabled Then
            T1_GotFocus 0
            T1(0).SetFocus
        End If

    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Tela"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If

    ElseIf Len(Trim(T1(3).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Composición Tela"

        If T1(3).Enabled Then
            T1_GotFocus 3
            T1(3).SetFocus
        End If

    ElseIf Not IsNumeric(Trim(T2(0).Text)) Then
        T2(0).Text = 0



    ElseIf (Len(Trim(Combo3(0).Text)) <= 0) Or (LCase(Trim(Combo3(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Forro al tono"
        Combo3(0).SetFocus

    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Familia Composición"
        Combo1(0).SetFocus

        'Evita la duplicidad de un registro

    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(0).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    End If

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pTelaId As Integer, pCveTela As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaTela " & pTelaId & ",'" & pCveTela & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de tela"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()
RutaM = "\\192.168.0.242\Base\Catalogo_Digital_Telas\Miniaturas\"
RutaN = "\\192.168.0.242\Base\Catalogo_Digital_Telas\Normales\"

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Controles1 True

    For xConta = Combo1.LBound To Combo1.UBound
        LlenaCombo1 xConta: Combo1(xConta).Text = "Sin Definir" 'Familia Composición
    Next

    For xConta = Combo2.LBound To Combo2.UBound
        Llenacombo2 xConta: Combo2(xConta).Text = "Sin Definir" 'Marcas
    Next

    For xConta = Combo3.LBound To Combo3.UBound
        LlenaCombo3 xConta: Combo3(xConta).Text = "Sin Definir" 'Forros
    Next

    For xConta = Combo4.LBound To Combo4.UBound
        LlenaCombo4 xConta: Combo4(xConta).Text = "Sin Definir" 'Colores
    Next
    
    BtnAgregarimg.Caption = "Modificar"
    Error = False
    Call usersesion.Consulta("Execute BuscarTela " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)
    
    With mi_recordset

        If Not .EOF Then
            Combo1(0).Text = .Fields("FamComposicion0")
            vFamComposicionId0 = .Fields("FamComposicionId0")
            Combo2(0).Text = .Fields("Marca0")
            vMarcaId0 = .Fields("MarcaId0")
            Combo2(1).Text = .Fields("Marca1")
            vMarcaId1 = .Fields("MarcaId1")
            Combo2(2).Text = .Fields("Marca2")
            vMarcaId2 = .Fields("MarcaId2")
            Combo2(3).Text = .Fields("Marca3")
            vMarcaId3 = .Fields("MarcaId3")
            Combo2(4).Text = .Fields("Marca4")
            vMarcaId4 = .Fields("MarcaId4")
            Combo2(5).Text = .Fields("Marca0Cont")
            vMarcaId5 = .Fields("MarcaId0Cont")
            Combo2(6).Text = .Fields("Marca1Cont")
            vMarcaId6 = .Fields("MarcaId1Cont")
            Combo2(7).Text = .Fields("Marca2Cont")
            vMarcaId7 = .Fields("MarcaId2Cont")
            Combo2(8).Text = .Fields("Marca3Cont")
            vMarcaId8 = .Fields("MarcaId3Cont")
            Combo2(9).Text = .Fields("Marca4Cont")
            vMarcaId9 = .Fields("MarcaId4Cont")
            Combo3(0).Text = .Fields("Forro0")
            vForroId0 = .Fields("ForroId0")
            Combo3(1).Text = .Fields("Forro1")
            vForroId1 = .Fields("ForroId1")
            Combo4(0).Text = .Fields("Color0")
            vColorId0 = .Fields("ColorId0")
            Combo4(1).Text = .Fields("Color1")
            vColorId1 = .Fields("ColorId1")
            Combo4(2).Text = .Fields("Color2")
            vColorId2 = .Fields("ColorId2")
            Combo4(3).Text = .Fields("Color3")
            vColorId3 = .Fields("ColorId3")
            T1(0).Text = .Fields("CveTela")
            T1(1).Text = .Fields("DesTela")
            T1(2).Text = .Fields("LinTela")
            T1(3).Text = .Fields("Composi")
            T1(4).Text = .Fields("ColorVentas")
            T1(5).Text = .Fields("Indicaciones")
            T1(6).Text = .Fields("CveHilo")
            T1(7).Text = .Fields("CveHiloContraste")
            T1(8).Text = .Fields("CveCierre")
            T1(9).Text = .Fields("CveCierreContraste")
            T2(0).Text = .Fields("Ancho")
            T2(1).Text = .Fields("CosProm")
            T2(2).Text = .Fields("Existen")
            T3(0).Text = .Fields("CveMarca0")
            T3(1).Text = .Fields("CveMarca1")
            T3(2).Text = .Fields("CveMarca2")
            T3(3).Text = .Fields("CveMarca3")
            T3(4).Text = .Fields("CveMarca4")
            T3(5).Text = .Fields("CveMarca0Cont")
            T3(6).Text = .Fields("CveMarca1Cont")
            T3(7).Text = .Fields("CveMarca2Cont")
            T3(8).Text = .Fields("CveMarca3Cont")
            T3(9).Text = .Fields("CveMarca4Cont")

            If Dir$(RutaM & T1(0) & ".jpg") <> "" Then

                PctTela.Picture = LoadPicture(RutaM & T1(0) & ".jpg")
            Else
            
            End If
            
        End If

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    
    If MsgBox("¿ Esta seguro(a) de eliminar la tela ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    Else
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ValidarTela " & oDatosCatalogo.RegistroId & "", mi_conexion, mi_recordset, False, False)
    
        If Not mi_recordset.EOF Then
            If mi_recordset.Fields("Error") = 0 Then
                xQuery = "Execute EliminarTelaPer " & oDatosCatalogo.RegistroId & ""
        
                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
                If registro > 0 Then
                    MsgBox "Se ha eliminado permanentemente la tela", Box_Informacion
                End If

            Else

                If MsgBox("No es posible eliminar permanentemente la tela debido a que esta siendo utilizada en el sistema... " & Chr(10) & Chr(10) & mi_recordset.Fields("Mensaje") & Chr(10) & Chr(10) & "¿ Desea solo desactivar la tela ?", Box_Pregunta) = vbYes Then
                    
                    xQuery = "Execute EliminarTela " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
            
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
                    If registro > 0 Then
                        MsgBox "Ha sido desactivada la tela", Box_Exclamacion
                    End If
                End If
            
            End If
        End If
    End If
    
    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub Reactivar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False

    If MsgBox("¿ Esta seguro(a) de reactivar la tela ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If

    xQuery = "Execute ReactivarTela " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha reactivado la tela", Box_Informacion
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reactivando Información"
    Err.Clear
End Sub

'#Region LoadImg

Private Sub BtnAgregarimg_Click()

    If MsgBox("¿Quieres seleccionar un archivo para la tela?", vbYesNo, "Agregar / Modificar muestra") = vbYes Then

        With OpenFile
            .DialogTitle = "SELECCIONE UNA IMAGEN"
            .Filter = "Imagenes (*.jpg, *jpeg. *.bmp, *.gif, *.png) |*.jpg; *.jpeg; *.bmp; *.gif; *.png|"
            .ShowOpen
     
        End With

        If OpenFile.FileName <> "" Then
            PctTela.Picture = LoadPicture(OpenFile.FileName)
            FName = OpenFile.FileName    'FileName trae, ademas del nombre del archivo, la ruta completa de alojamiento del archivo
'
            PctTela.ScaleMode = 3
            PctTela.AutoRedraw = True
            PctTela.PaintPicture PctTela.Picture, 0, 0, PctTela.ScaleWidth, PctTela.ScaleHeight
'
'            SavePicture PctTela.Picture, "\\192.168.0.242\base\telas\1.jpg"
'
'            PctTela.Picture = LoadPicture(OpenFile.FileName)
'
'            PctTela.ScaleMode = 1
'            PctTela.AutoRedraw = True
'            PctTela.PaintPicture PctTela.Picture, 0, 0, PctTela.ScaleWidth, PctTela.ScaleHeight
'            PctTela.Picture = PctTela.Image
'
'            SavePicture PctTela.Picture, "\\192.168.0.242\base\telas\2.jpg"
'
        Else
            MsgBox "No seleccionó ninguna imagen"
            FName = ""
        End If

    Else

        Exit Sub

    End If

End Sub
'#End Region

