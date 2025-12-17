VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form COPIAPEDIDO 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Copia de Pedido"
   ClientHeight    =   7710
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6015
   Icon            =   "frmcopiapedido.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7710
   ScaleWidth      =   6015
   StartUpPosition =   1  'CenterOwner
   Begin VB.CheckBox Check8 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Lista de Personal y Tallas."
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   1320
      TabIndex        =   3
      Top             =   1560
      Width           =   2175
   End
   Begin VB.CheckBox Check7 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Modelos y Telas."
      Enabled         =   0   'False
      ForeColor       =   &H00404040&
      Height          =   315
      Left            =   1320
      TabIndex        =   22
      Top             =   1320
      Width           =   2175
   End
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Validar"
      Height          =   375
      Left            =   4080
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1440
      Width           =   1455
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   4560
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1320
      TabIndex        =   0
      Top             =   720
      Width           =   1215
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Especificaciones del Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   5655
      Left            =   120
      TabIndex        =   2
      Top             =   1920
      Width           =   5775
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
         Left            =   1560
         TabIndex        =   76
         Top             =   1560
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
            Picture         =   "frmcopiapedido.frx":9F8A
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   79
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
               TabIndex        =   80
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
            Picture         =   "frmcopiapedido.frx":BD1C
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   77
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
               TabIndex        =   78
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmcopiapedido.frx":DAAE
            TabIndex        =   81
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmcopiapedido.frx":DB1A
            TabIndex        =   82
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.CommandButton cmdCancelar 
         BackColor       =   &H00DAC5AD&
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   3240
         MouseIcon       =   "frmcopiapedido.frx":DB80
         MousePointer    =   99  'Custom
         Picture         =   "frmcopiapedido.frx":DE8A
         Style           =   1  'Graphical
         TabIndex        =   16
         ToolTipText     =   "Cancelar Copia"
         Top             =   4800
         Width           =   735
      End
      Begin VB.CommandButton cmdCopiar 
         BackColor       =   &H00DAC5AD&
         Height          =   615
         Left            =   1920
         MouseIcon       =   "frmcopiapedido.frx":E194
         MousePointer    =   99  'Custom
         Picture         =   "frmcopiapedido.frx":E49E
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Crear Copia"
         Top             =   4800
         Width           =   855
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         BackColor       =   &H00E0D3C5&
         Height          =   285
         Left            =   1440
         TabIndex        =   21
         Top             =   480
         Width           =   1215
      End
      Begin VB.CheckBox Check6 
         BackColor       =   &H00E0D3C5&
         Caption         =   "S/Precio"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1440
         TabIndex        =   8
         Top             =   1800
         Width           =   975
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         BackColor       =   &H00E0D3C5&
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "0%"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   3082
            SubFormatType   =   0
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   4200
         TabIndex        =   11
         Top             =   1920
         Width           =   1335
      End
      Begin VB.TextBox Text7 
         BackColor       =   &H00E0D3C5&
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   240
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   14
         Top             =   4200
         Width           =   5295
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Locales"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   4320
         TabIndex        =   9
         Top             =   960
         Width           =   1215
      End
      Begin VB.CheckBox Check2 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Foraneos"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   4320
         TabIndex        =   10
         Top             =   1320
         Width           =   1215
      End
      Begin VB.CheckBox Check3 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Pagaron Anticipo?"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   240
         TabIndex        =   18
         Top             =   2640
         Width           =   1815
      End
      Begin VB.CheckBox Check4 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Nuevos"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1440
         TabIndex        =   6
         Top             =   1080
         Width           =   975
      End
      Begin VB.CheckBox Check5 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Anterior"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   1440
         TabIndex        =   7
         Top             =   1440
         Width           =   975
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H00E0D3C5&
         Height          =   285
         Left            =   4320
         TabIndex        =   5
         Top             =   480
         Width           =   1215
      End
      Begin MSComCtl2.DTPicker dt3 
         Height          =   255
         Left            =   4200
         TabIndex        =   17
         Top             =   3360
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   450
         _Version        =   393216
         CalendarBackColor=   13155752
         CalendarForeColor=   8619131
         CalendarTitleBackColor=   10718561
         CalendarTitleForeColor=   -2147483633
         CalendarTrailingForeColor=   -2147483633
         Format          =   172949505
         CurrentDate     =   38645
      End
      Begin MSComCtl2.DTPicker dt2 
         Height          =   255
         Left            =   4200
         TabIndex        =   12
         Top             =   2400
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   450
         _Version        =   393216
         CalendarBackColor=   13155752
         CalendarForeColor=   8619131
         CalendarTitleBackColor=   10718561
         CalendarTitleForeColor=   -2147483633
         CalendarTrailingForeColor=   -2147483633
         Format          =   172949505
         CurrentDate     =   38534
         MinDate         =   38353
      End
      Begin MSComCtl2.DTPicker dt1 
         Height          =   255
         Left            =   4200
         TabIndex        =   13
         Top             =   2880
         Width           =   1335
         _ExtentX        =   2355
         _ExtentY        =   450
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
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
         Format          =   172949505
         CurrentDate     =   38534
         MinDate         =   38353
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   375
         Left            =   240
         OleObjectBlob   =   "frmcopiapedido.frx":18428
         TabIndex        =   67
         Top             =   480
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   375
         Left            =   240
         OleObjectBlob   =   "frmcopiapedido.frx":18497
         TabIndex        =   68
         Top             =   1320
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
         Height          =   375
         Left            =   3000
         OleObjectBlob   =   "frmcopiapedido.frx":1850E
         TabIndex        =   69
         Top             =   480
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   375
         Left            =   3000
         OleObjectBlob   =   "frmcopiapedido.frx":18585
         TabIndex        =   70
         Top             =   1080
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   375
         Left            =   2760
         OleObjectBlob   =   "frmcopiapedido.frx":185FE
         TabIndex        =   71
         Top             =   1920
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   375
         Left            =   2760
         OleObjectBlob   =   "frmcopiapedido.frx":18677
         TabIndex        =   72
         Top             =   2400
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   375
         Left            =   2760
         OleObjectBlob   =   "frmcopiapedido.frx":186F4
         TabIndex        =   73
         Top             =   2880
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   375
         Left            =   2760
         OleObjectBlob   =   "frmcopiapedido.frx":1876F
         TabIndex        =   74
         Top             =   3360
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "frmcopiapedido.frx":187E4
         TabIndex        =   75
         Top             =   3960
         Width           =   5295
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmcopiapedido.frx":1886F
      Top             =   0
   End
   Begin VB.Label Label57 
      Caption         =   "Label57"
      Height          =   255
      Left            =   2160
      TabIndex        =   66
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label56 
      Caption         =   "Label56"
      Height          =   255
      Left            =   2160
      TabIndex        =   65
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label55 
      Caption         =   "Label55"
      Height          =   255
      Left            =   2160
      TabIndex        =   64
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label54 
      Caption         =   "Label54"
      Height          =   255
      Left            =   2160
      TabIndex        =   63
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label52 
      Caption         =   "Label52"
      Height          =   255
      Left            =   2160
      TabIndex        =   62
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label51 
      Caption         =   "Label51"
      Height          =   255
      Left            =   2160
      TabIndex        =   61
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label50 
      Caption         =   "Label50"
      Height          =   255
      Left            =   2160
      TabIndex        =   60
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label49 
      Caption         =   "Label49"
      Height          =   255
      Left            =   2160
      TabIndex        =   59
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label48 
      Caption         =   "Label48"
      Height          =   255
      Left            =   2160
      TabIndex        =   58
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label47 
      Caption         =   "Label47"
      Height          =   255
      Left            =   2160
      TabIndex        =   57
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label46 
      Caption         =   "Label46"
      Height          =   255
      Left            =   2160
      TabIndex        =   56
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label44 
      Caption         =   "Label44"
      Height          =   255
      Left            =   2160
      TabIndex        =   55
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label43 
      Caption         =   "Label43"
      Height          =   255
      Left            =   2160
      TabIndex        =   54
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label42 
      Caption         =   "Label42"
      Height          =   255
      Left            =   2160
      TabIndex        =   53
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label41 
      Caption         =   "Label41"
      Height          =   255
      Left            =   2160
      TabIndex        =   52
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label40 
      Caption         =   "Label40"
      Height          =   255
      Left            =   2160
      TabIndex        =   51
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label39 
      Caption         =   "Label39"
      Height          =   255
      Left            =   2160
      TabIndex        =   50
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label38 
      Caption         =   "Label38"
      Height          =   255
      Left            =   2160
      TabIndex        =   49
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label37 
      Caption         =   "Label37"
      Height          =   255
      Left            =   2160
      TabIndex        =   48
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label36 
      Caption         =   "Label36"
      Height          =   255
      Left            =   5400
      TabIndex        =   47
      Top             =   120
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label35 
      Caption         =   "Label35"
      Height          =   255
      Left            =   1440
      TabIndex        =   46
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label34 
      Caption         =   "Label34"
      Height          =   255
      Left            =   1440
      TabIndex        =   45
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label33 
      Caption         =   "Label33"
      Height          =   255
      Left            =   1440
      TabIndex        =   44
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label31 
      Caption         =   "Label31"
      Height          =   255
      Left            =   1440
      TabIndex        =   43
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   1440
      TabIndex        =   42
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label28 
      Caption         =   "Label28"
      Height          =   255
      Left            =   1440
      TabIndex        =   41
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label27 
      Caption         =   "Label27"
      Height          =   255
      Left            =   1440
      TabIndex        =   40
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label26 
      Caption         =   "Label26"
      Height          =   255
      Left            =   1440
      TabIndex        =   39
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label25 
      Caption         =   "Label25"
      Height          =   255
      Left            =   1440
      TabIndex        =   38
      Top             =   1080
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label24 
      Caption         =   "Label24"
      Height          =   255
      Left            =   4680
      TabIndex        =   37
      Top             =   1440
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   4560
      TabIndex        =   36
      Top             =   1440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label22 
      Caption         =   "Label22"
      Height          =   255
      Left            =   4560
      TabIndex        =   35
      Top             =   1440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label21 
      Caption         =   "Label21"
      Height          =   255
      Left            =   4680
      TabIndex        =   34
      Top             =   1440
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label20 
      Caption         =   "Label20"
      Height          =   255
      Left            =   4560
      TabIndex        =   33
      Top             =   1440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label19 
      Caption         =   "Label19"
      Height          =   255
      Left            =   4560
      TabIndex        =   32
      Top             =   1440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label18 
      Caption         =   "Label18"
      Height          =   255
      Left            =   840
      TabIndex        =   31
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label17 
      Caption         =   "Label17"
      Height          =   255
      Left            =   840
      TabIndex        =   30
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label16 
      Caption         =   "Label16"
      Height          =   255
      Left            =   840
      TabIndex        =   29
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label15 
      Caption         =   "Label15"
      Height          =   255
      Left            =   840
      TabIndex        =   28
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      Height          =   255
      Left            =   840
      TabIndex        =   27
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   840
      TabIndex        =   26
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   240
      TabIndex        =   25
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   240
      TabIndex        =   24
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image2 
      Height          =   5655
      Left            =   120
      Picture         =   "frmcopiapedido.frx":18AA3
      Stretch         =   -1  'True
      Top             =   1920
      Width           =   5775
   End
   Begin VB.Image Image7 
      Height          =   495
      Left            =   240
      Picture         =   "frmcopiapedido.frx":61ADC
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1305
   End
   Begin VB.Label Label5 
      BackStyle       =   0  'Transparent
      Caption         =   "Elementos a Copiar:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   240
      TabIndex        =   23
      Top             =   1320
      Width           =   855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido Destino:"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   3480
      TabIndex        =   20
      Top             =   600
      Width           =   975
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido Original:"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   495
      Left            =   240
      TabIndex        =   19
      Top             =   600
      Width           =   975
   End
End
Attribute VB_Name = "COPIAPEDIDO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA COPIA PEDIDO ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la Copia del pedido
'             Seleccionando al Cliente, los modelos, telas y costos adicionales
'             que este contenga, asi como las fechas de Anticipo, Toma de Tallas y
'             fecha de entrega del pedido y la lista de personal y sus tallas si se desean.
'
'Observaciones: La información capturada se almacena en las tablas TPedidos, TPedXMod y Tpersonal
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim mi_comando   As Command

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String, MyStatus As String

Dim registro     As Integer

Dim NuevaFecha   As Date

Dim dias         As Integer

Dim Año As Integer

Dim Año1 As Integer

Dim FechaEntrega As Date

Private Sub Form_Load()
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    Text1.Text = ""
    Text3.Text = ""
    Text1.MaxLength = 15
    Text3.MaxLength = 15
    Check7.value = 1
    Frame1.Visible = False
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    mi_conexion.Close
    Set COPIAPEDIDO = Nothing
End Sub

Private Sub Command1_Click()

    If Text1.Text = "" Then
        MsgBox "Ingrese el No. de Pedido Original", vbCritical, "Uniformes Altima"
        Text1.SetFocus

        Exit Sub

    ElseIf Text3.Text = "" Then
        MsgBox "Ingrese el No. de Pedido Destino", vbCritical, "Uniformes Altima"
        Text3.SetFocus

        Exit Sub
    
    ElseIf Check8.value = 0 Then

        If MsgBox("¿Esta seguro que ¡NO! desea Copiar la Lista de Personal y Tallas?", vbQuestion + vbYesNo, "Uniformes Altima") = vbNo Then
            Check8.SetFocus

            Exit Sub

        End If
        
    End If

    MyStatus = Text1.Text
    
    Cierre (MyStatus)
    
    If MyStatus = "Permitir" Then

        'Consulta para Saber Si el Pedido ya existe
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta247 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            mi_recordset.Close
            Set mi_recordset = Nothing
                
            'Consulta para Saber Si el Pedido ya existe
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta249 '" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)
            
            'Si no esta cerrado
            If mi_recordset.BOF Then
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                Frame1.Visible = True
                Text4 = Text3.Text
                Text4.Enabled = False
                Text1.Enabled = False
                Text3.Enabled = False
                Check8.Enabled = False
                Command1.Enabled = False
                Text6.Text = 60
                dt1 = Date
                dt2 = Date
                dt2.Enabled = False
                dt3 = Date
                Text2.SetFocus
                
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
                MsgBox "El pedido destino ya existe, introduzca uno nuevo.", vbCritical, "Uniformes Altima"
                Text3.SetFocus
                
            End If

        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            MsgBox "El pedido Origen No existe, introduzca uno valido.", vbCritical, "Uniformes Altima"
            Text1.SetFocus
        End If

    Else
        MsgBox "El pedido original aún no esta cerrado o no existe, verifique que exista.", vbCritical, "Uniformes Altima"
        Text1.SetFocus
    End If

End Sub

Private Sub cmdCopiar_Click()

    Dim cantidad     As Integer, cantidadAdic As Integer, Total As Double

    Dim RegTot       As Double

    Dim rst          As ADODB.Recordset

    Dim Query        As String, ctela As String

    Dim registro     As Integer, i As Integer

    Dim vsTipoPrecio As String
    
    If Text2 = "" Then
        MsgBox "Introduzca un No. de Pedido Especial", vbInformation, "Uniformes Altima"
        Text2.SetFocus

        Exit Sub
        
    ElseIf Check4.value = 0 And Check5.value = 0 And Check6.value = 0 Then
        MsgBox "Seleccione algún precio a usar", vbInformation, "Uniformes Altima"
        Check4.SetFocus

        Exit Sub
    
    ElseIf Check6.value = 0 Then

        If Check1.value = 0 And Check2.value = 0 Then
            MsgBox "Seleccione algún tipo de precio", vbInformation, "Uniformes Altima"
            Check1.SetFocus

            Exit Sub

        End If
    
    ElseIf Text6.Text = "" Then
        MsgBox "Proporcione los días estimados a Entregar el Pedido", vbInformation + vbOKOnly
        Text6.SetFocus

        Exit Sub
    
    ElseIf dt1 = "" Then
        MsgBox "Proporcione la fecha de Toma de Tallas", vbInformation + vbOKOnly
        dt1.SetFocus

        Exit Sub
        
    ElseIf dt2 = "" Then
        MsgBox "Proporcione la fecha de Anticipo", vbInformation + vbOKOnly
        dt2.SetFocus

        Exit Sub
    
    ElseIf dt3 < dt1 Or dt3 < dt2 Then
        MsgBox "La fecha de Entrega no puede ser menor que la Fecha de Anticipo o la Fecha de Toma de Tallas", vbInformation + vbOKOnly
        dt3.SetFocus

        Exit Sub
        
    End If

    If Text7.Text = "" Then
        Text7.Text = "."
    End If
    
    If Check6.value = 1 Then
        Label13 = 0
        Label14 = 0
        Label15 = 1
        Label16 = "S/Anticipo"
        Label17 = 0
        Label18 = 0
        
    Else
    
        If Check4.value = 1 Then
            Label13 = 1
            Label14 = 0
            Label15 = 0
            
        ElseIf Check5.value = 1 Then
            Label13 = 0
            Label14 = 1
            Label15 = 0
        End If
        
        If Check3.value = 1 Then
            Label16 = dt2
        ElseIf Check3.value = 0 Then
            Label16 = "S/Anticipo"
        End If
        
        If Check1.value = 1 Then
            Label17 = 1
            Label18 = 0
        ElseIf Check2.value = 1 Then
            Label17 = 0
            Label18 = 1
        End If
    
    End If
         
    'Consulta para Saber Si el Pedido ya existe
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta250 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "NumCliente"
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "NumSastre"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Se empiezan a insertar los parametros de inicio & _
     del pedido Nuevo, como son las fechas el cliente, etc.
    
    'Crea el nuevo pedido en la tabla TPedidos
    
    Set mi_comando = New ADODB.Command
    
    Query = "Execute Agregar44 "
    Query = Query & "'" & Text4.Text & "',"
    Query = Query & "'" & Text2.Text & "',"
    Query = Query & "" & Label11 & ","
    Query = Query & "" & Label12 & ","
    Query = Query & "'" & Format(dt1, "yyyymmdd") & "',"
    Query = Query & "'" & Label16 & "',"
    Query = Query & "'" & Format(dt3, "yyyymmdd") & "',"
    Query = Query & "" & Text6.Text & ","
    Query = Query & "'" & Text7.Text & "',"
    Query = Query & "" & Label17 & ","
    Query = Query & "" & Label18 & ","
    Query = Query & "" & Label13 & ","
    Query = Query & "" & Label14 & ","
    Query = Query & "" & Label15 & ","
    Query = Query & "" & oUsuario.UsuarioId & ""
    
    registro = 0
    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
    
    'Realiza la consulta de los Modelo y Telas que & _
     se van a copiar al nuevo pedido
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta251 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "Consec"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Coord"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "Modelo"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "CveTela"
    Set Label23.DataSource = mi_recordset
    Label23.DataField = "CostoAdicional"
    Set Label24.DataSource = mi_recordset
    Label24.DataField = "Observaciones"
    
    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento mientra se guarda la copia del pedido."
    LbCaso.Caption = "Copiando Modelos y Telas..."
    
    Set_Barra
    
    RegTot = mi_recordset.RecordCount
    
    i = 1

    While Not mi_recordset.EOF
        
        'Barra de Estado del porcentaje que se & _
         va recorriendo de acuerdo al guardado

        If i < RegTot Then
            DibujaBarra (i / RegTot)
        End If
        
        If Label15 = 1 Then
                
            'Agrega registros en la tabla TPedXMod
            
            Query = "Execute Agregar45 "
            Query = Query & "'" & Text3.Text & "',"
            Query = Query & "" & Label19 & ","
            Query = Query & "" & Label20 & ","
            Query = Query & "'" & Label21 & "',"
            Query = Query & "'" & Label22 & "',"
            Query = Query & "0,"
            Query = Query & "'" & Label24 & "',"
            Query = Query & "0"
            
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
            
        Else
        
            'Consulta que trae los diferentes precios, la & _
             linea de la tela y el costo adicional de cada consecutivo
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta252 '" & Label21 & "'", mi_conexion, rst, False, False)
            
            Set Label25.DataSource = rst
            Label25.DataField = "PolLoc"
            Label25 = Label25
            Set Label26.DataSource = rst
            Label26.DataField = "OtraLoc"
            Label26 = Label26
            Set Label27.DataSource = rst
            Label27.DataField = "PolFor"
            Label27 = Label27
            Set Label28.DataSource = rst
            Label28.DataField = "OtraFor"
            Label28 = Label28
            Set Label30.DataSource = rst
            Label30.DataField = "PolLocN"
            Label30 = Label30
            Set Label31.DataSource = rst
            Label31.DataField = "OtraLocN"
            Label31 = Label31
            Set Label33.DataSource = rst
            Label33.DataField = "PolForN"
            Label33 = Label33
            Set Label34.DataSource = rst
            Label34.DataField = "OtraForN"
            Label34 = Label34

            rst.Close
            Set rst = Nothing
                        
            'Consulta que trae la linea de la tela
            
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta253 '" & Label22 & "'", mi_conexion, rst, False, False)
            
            Set Label35.DataSource = rst
            Label35.DataField = "LinTela"
            
            'Si label17 es igual a 1 son precios locales
            If Label17 = 1 Then

                'Si label13 es igual a 1 son Precios Locales Nuevos
                If Label13 = 1 Then
                    vsTipoPrecio = "LN"
                    ctela = Mid(Label35, 3, 1)

                    If ctela = "P" Then
                        cantidad = Label30
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    Else
                        cantidad = Label31
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    End If
                    
                    'Si label14 es igual a 1 son Precios Locales Anteriores
                ElseIf Label14 = 1 Then
                    vsTipoPrecio = "LA"
                    ctela = Mid(Label35, 3, 1)

                    If ctela = "P" Then
                        cantidad = Label25
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    Else
                        cantidad = Label26
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    End If
                End If
                
                'Si label18 es igual a 1 son Precios Foraneos
            ElseIf Label18 = 1 Then

                'Si label13 es igual a 1 son Precios Foraneos Nuevos
                If Label13 = 1 Then
                    vsTipoPrecio = "FN"
                    ctela = Mid(Label35, 3, 1)

                    If ctela = "P" Then
                        cantidad = Label33
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    Else
                        cantidad = Label34
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    End If
                    
                    'Si label114 es igual a 1 son Precios Foraneos Anteriores
                ElseIf Label14 = 1 Then
                    vsTipoPrecio = "FA"
                    ctela = Mid(Label35, 3, 1)

                    If ctela = "P" Then
                        cantidad = Label27
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    Else
                        cantidad = Label28
                        cantidadAdic = Label23
                        Label36 = cantidad + cantidadAdic
                    End If
                End If
            End If
            
            'Agrega los registros en la tabla TPedXMod
            
            Query = "Execute AgregarTPedXModCopia "
            Query = Query & "'" & Text3.Text & "',"
            Query = Query & "" & Label19 & ","
            Query = Query & "" & Label20 & ","
            Query = Query & "'" & Label21 & "',"
            Query = Query & "'" & Label22 & "',"
            Query = Query & "" & Label23 & ","
            Query = Query & "'" & Label24 & "',"
            Query = Query & "" & Label36 & ", "
            Query = Query & "'" & vsTipoPrecio & "'"
            
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
              
        End If
        
        mi_recordset.MoveNext
        i = i + 1

    Wend
    
    FProceso.Visible = False
    
    mi_recordset.Close
    Set mi_recordset = Nothing
        
    If Check8.value = 1 Then
        
        'Realiza la consulta de la lista del personal & _
         y tallas del mismo que se van a copiar al nuevo pedido
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta254 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label38.DataSource = mi_recordset
        Label38.DataField = "NoFolio"
        Set Label39.DataSource = mi_recordset
        Label39.DataField = "NomEmp"
        Set Label40.DataSource = mi_recordset
        Label40.DataField = "Sucursal"
        Set Label41.DataSource = mi_recordset
        Label41.DataField = "NoRazonSocial"
        Set Label42.DataSource = mi_recordset
        Label42.DataField = "TallaSaco"
        Set Label43.DataSource = mi_recordset
        Label43.DataField = "TallaChal"
        Set Label44.DataSource = mi_recordset
        Label44.DataField = "TallaFal"
        Set Label46.DataSource = mi_recordset
        Label46.DataField = "TallaPant"
        Set Label47.DataSource = mi_recordset
        Label47.DataField = "TallaBlusa"
        Set Label48.DataSource = mi_recordset
        Label48.DataField = "TallaAbrigo"
        Set Label49.DataSource = mi_recordset
        Label49.DataField = "TallaCamisa"
        Set Label50.DataSource = mi_recordset
        Label50.DataField = "EspSaco"
        Set Label51.DataSource = mi_recordset
        Label51.DataField = "EspPant"
        Set Label52.DataSource = mi_recordset
        Label52.DataField = "EspFal"
        Set Label54.DataSource = mi_recordset
        Label54.DataField = "EspChal"
        Set Label55.DataSource = mi_recordset
        Label55.DataField = "EspBlusa"
        Set Label56.DataSource = mi_recordset
        Label56.DataField = "EspAbrigo"
        Set Label57.DataSource = mi_recordset
        Label57.DataField = "EspCamisa"
        
        FProceso.Visible = True
        LbProceso.Caption = " Espere un momento mientra se guarda la copia del pedido."
        LbCaso.Caption = "Copiando Lista de Personal y Tallas..."
        
        Set_Barra
        
        RegTot = mi_recordset.RecordCount
        
        i = 1

        While Not mi_recordset.EOF
            
            'Barra de Estado del porcentaje que se & _
             va recorriendo de acuerdo al guardado

            If i < RegTot Then
                DibujaBarra (i / RegTot)
            End If
        
            'Agrega los registros en la tabla TPersonal
            
            Query = "Execute Agregar47 "
            Query = Query & "'" & Text3.Text & "',"
            Query = Query & "" & Label38 & ","
            Query = Query & "'" & Label39 & "',"
            Query = Query & "'" & Label40 & "',"
            Query = Query & "" & Label41 & ","
            Query = Query & "'" & Label42 & "',"
            Query = Query & "'" & Label43 & "',"
            Query = Query & "'" & Label44 & "',"
            Query = Query & "'" & Label46 & "',"
            Query = Query & "'" & Label47 & "',"
            Query = Query & "'" & Label48 & "',"
            Query = Query & "'" & Label49 & "',"
            Query = Query & "'" & Label50 & "',"
            Query = Query & "'" & Label51 & "',"
            Query = Query & "'" & Label52 & "',"
            Query = Query & "'" & Label54 & "',"
            Query = Query & "'" & Label55 & "',"
            Query = Query & "'" & Label56 & "',"
            Query = Query & "'" & Label57 & "',"
            Query = Query & "" & oUsuario.UsuarioId & ""
            
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                  
            mi_recordset.MoveNext
            i = i + 1
            
        Wend
        
        FProceso.Visible = False
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    Else
        
    End If
        
    If registro > 0 Then
        MsgBox "¡La Copia del Pedido se realizo exitosamente!", vbInformation, "Uniformes Altima"
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Check1.value = 0
        Check2.value = 0
        Check3.value = 0
        Check4.value = 0
        Check5.value = 0
        Check6.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        Check3.Enabled = False
        Check4.Enabled = False
        Check5.Enabled = False
        Check6.Enabled = False
        dt1 = Date
        dt2 = Date
        dt2.Enabled = False
        dt3 = Date
        Frame1.Visible = False
        Text1.Enabled = True
        Text3.Enabled = True
        Command1.Enabled = True
        Check8.value = 0
        Check8.Enabled = True
        Text1.SetFocus
    End If

End Sub

Private Sub cmdCancelar_Click()

    If MsgBox("¿Esta seguro que desea Cancelar la Copia de Pedido.?", vbQuestion + vbYesNo, "Uniformes Altima") = vbYes Then
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Check1.value = 0
        Check2.value = 0
        Check3.value = 0
        Check4.value = 0
        Check5.value = 0
        Check6.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        Check3.Enabled = False
        Check4.Enabled = False
        Check5.Enabled = False
        Check6.Enabled = False
        dt1 = Date
        dt2 = Date
        dt2.Enabled = False
        dt3 = Date
        Frame1.Visible = False
        Text1.Enabled = True
        Text3.Enabled = True
        Command1.Enabled = True
        Check8.value = 0
        Check8.Enabled = True
        Text1.SetFocus
    End If

End Sub

Private Sub Check1_Click()

    If Check1.value = Checked Then
        Check2.Enabled = False
        Check2.value = 0
    Else
        Check2.Enabled = True
    End If

End Sub

Private Sub Check2_Click()

    If Check2.value = Checked Then
        Check1.Enabled = False
        Check1.value = 0
    Else
        Check1.Enabled = True
    End If

End Sub

Private Sub Check3_Click()

    If Check3.value = Checked Then
        dt2.Enabled = True
        CalculaFechaAnticipo
    Else
        dt2.Enabled = False
        CalculaFechaTomaTalla
        dt2 = Date
    End If

End Sub

Private Sub Check4_Click()

    If Check4.value = Checked Then
        Check5.Enabled = False
        Check6.Enabled = False
        Check5.value = 0
        Check6.value = 0
    Else
        Check5.Enabled = True
        Check6.Enabled = True
    End If

End Sub

Private Sub Check5_Click()

    If Check5.value = Checked Then
        Check4.Enabled = False
        Check6.Enabled = False
        Check4.value = 0
        Check6.value = 0
    Else
        Check4.Enabled = True
        Check6.Enabled = True
    End If

End Sub

Private Sub Check6_Click()

    If Check6.value = Checked Then
        Check1.value = 0
        Check2.value = 0
        Check3.value = 0
        Check4.value = 0
        Check5.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        Check3.Enabled = False
        Check4.Enabled = False
        Check5.Enabled = False
        dt2.Enabled = False
    Else
        Check1.Enabled = True
        Check2.Enabled = True
        Check3.Enabled = True
        Check4.Enabled = True
        Check5.Enabled = True
        dt2.Enabled = False
    End If

End Sub

Private Sub Label8_Click()

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Public Sub CalculaFechaAnticipo()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, en este caso vamos a calcular & _
     la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
    
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt2)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas

    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el di de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
        
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaTomaTalla()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, en este caso calculamos la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt1)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    Select Case DiaMes
            'Seleccionar un caso de acuerdo al dia de la fecha & _
             , esto es por si el dia que estan escogiendo cae en & _
             un dia festivo este se recorra un dia mas

        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt1)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt1_Change()

    Dim Fecha As Date

    If Check3.value = 0 Then

        Select Case Weekday(dt1)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt1, "dddd") = "Sábado" Then
            dt1 = DateAdd("D", 2, dt1)
        
        ElseIf Format$(dt1, "dddd") = "Domingo" Then
            dt1 = DateAdd("D", 1, dt1)
        
        Else
            dt1 = Format$(dt1, "dd/mm/yyyy")
        End If
    
        CalculaFechaTomaTalla
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    
    ElseIf Check3.value = 1 Then
        Fecha = dt1
        FechaTomaTallaNormal Fecha
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt1_Validate(KeepFocus As Boolean)

    Dim Fecha As Date

    If Check3.value = 0 Then
    
        Select Case Weekday(dt1)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt1, "dddd") = "Sábado" Then
            dt1 = DateAdd("D", 2, dt1)
        
        ElseIf Format$(dt1, "dddd") = "Domingo" Then
            dt1 = DateAdd("D", 1, dt1)
        
        Else
            dt1 = Format$(dt1, "dd/mm/yyyy")
        End If
    
        CalculaFechaTomaTalla
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    
    ElseIf Check3.value = 1 Then
        Fecha = dt1
        FechaTomaTallaNormal Fecha
        dt1.ToolTipText = "La Fecha de Toma de Tallas es el: " & Format(dt1, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub FechaTomaTallaNormal(ByVal Fecha As Date)

    Dim dias As Integer

    Select Case Weekday(Fecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    If Format$(Fecha, "dddd") = "Sábado" Then
        dias = dias + 2
        Fecha = DateAdd("D", dias, dt1)
        dt1 = Fecha
    
    ElseIf Format$(Fecha, "dddd") = "Domingo" Then
        dias = dias + 1
        Fecha = DateAdd("D", dias, dt1)
        dt1 = Fecha
        
    Else
        Fecha = Format$(Fecha, "dd/mm/yyyy")
        dt1 = Fecha
        
    End If

End Sub

Private Sub dt2_Change()

    If Check3.value = 1 Then
    
        Select Case Weekday(dt2)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt2, "dddd") = "Sábado" Then
            dt2 = DateAdd("D", 2, dt2)
        
        ElseIf Format$(dt2, "dddd") = "Domingo" Then
            dt2 = DateAdd("D", 1, dt2)
        
        Else
            dt2 = Format$(dt2, "dd/mm/yyyy")
        End If
    
        CalculaFechaAnticipo
        dt2.ToolTipText = "La Fecha de Anticipo es el: " & Format(dt2, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt2_validate(KeepFocus As Boolean)

    If Check3.value = 1 Then
    
        Select Case Weekday(dt2)

            Case vbSunday '   1   Domingo

            Case vbMonday '   2   Lunes

            Case vbTuesday '  3   Martes

            Case vbWednesday  '4   Miércoles

            Case vbThursday ' 5   Jueves

            Case vbFriday '   6   Viernes

            Case vbSaturday ' 7   Sábado
        End Select
    
        If Format$(dt2, "dddd") = "Sábado" Then
            dt2 = DateAdd("D", 2, dt2)
        
        ElseIf Format$(dt2, "dddd") = "Domingo" Then
            dt2 = DateAdd("D", 1, dt2)
        
        Else
            dt2 = Format$(dt2, "dd/mm/yyyy")
        End If
    
        CalculaFechaAnticipo
        dt2.ToolTipText = "La Fecha de Anticipo es el: " & Format(dt2, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub dt3_Change()

    If Check3.value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If

    ElseIf Check3.value = 0 Then

        If dt3 < dt1 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Toma de Talla"
            CalculaFechaTomaTalla
        Else
            Text6.Text = DateDiff("d", dt1, dt3)
            CalculaFechaEntregaT
        End If
    End If

End Sub

Private Sub dt3_validate(KeepFocus As Boolean)

    If Check3.value = 1 Then
        If dt3 < dt2 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Anticipo"
            CalculaFechaAnticipo
        Else
            Text6.Text = DateDiff("d", dt2, dt3)
            CalculaFechaEntregaA
        End If

    ElseIf Check3.value = 0 Then

        If dt3 < dt1 Then
            MsgBox " La fecha de Entrega NO puede ser menor a la fecha de Toma de Talla"
            CalculaFechaTomaTalla
        Else
            Text6.Text = DateDiff("d", dt1, dt3)
            CalculaFechaEntregaT
        End If
    End If

End Sub

Public Sub CalculaFechaEntregaA()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, este caso se va a calcular & _
     la fecha de Entrega con respecto a la fecha de Anticipo.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt2)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas

    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt2)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Public Sub CalculaFechaEntregaT()
    'Este procedimiento nos va a servir para calcular los dias & _
     de una fecha especifica a otra, este caso se va a calcular & _
     la fecha de Entrega con respecto a la fecha de Toma de Tallas.

    Dim enero1       As Date

    Dim febrero5     As Date

    Dim marzo21      As Date

    Dim mayo1        As Date

    Dim septiembre16 As Date

    Dim noviembre1   As Date

    Dim diciembre25  As Date

    Dim DiaMes       As String
        
    dias = Text6.Text
    'Se extrae los dias de las dos fechas a calcular
    NuevaFecha = DateAdd("D", dias, dt1)
    'se extrae el año
    Año = Format(NuevaFecha, "yyyy")
    'Se saca el dia de la fecha
    DiaMes = Left(NuevaFecha, 5)
    
    'Seleccionar un caso de acuerdo al dia de la fecha & _
     , esto es por si el dia que estan escogiendo cae en & _
     un dia festivo este se recorra un dia mas

    Select Case DiaMes
    
        Case "01/01"
        
            enero1 = #1/1/2000#
            Año1 = Format(enero1, "yyyy")
            enero1 = Replace(enero1, Año1, Año)

            If NuevaFecha = enero1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "05/02"
            febrero5 = #2/5/2000#
            Año1 = Format(febrero5, "yyyy")
            febrero5 = Replace(febrero5, Año1, Año)

            If NuevaFecha = febrero5 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "21/03"
            marzo21 = #3/21/2000#
            Año1 = Format(marzo21, "yyyy")
            marzo21 = Replace(marzo21, Año1, Año)

            If NuevaFecha = marzo21 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "01/05"
            mayo1 = #5/1/2000#
            Año1 = Format(mayo1, "yyyy")
            mayo1 = Replace(mayo1, Año1, Año)

            If NuevaFecha = mayo1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "16/09"
            septiembre16 = #9/16/2000#
            Año1 = Format(septiembre16, "yyyy")
            septiembre16 = Replace(septiembre16, Año1, Año)

            If NuevaFecha = septiembre16 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
        Case "20/11"
            noviembre1 = #11/20/2000#
            Año1 = Format(noviembre1, "yyyy")
            noviembre1 = Replace(noviembre1, Año1, Año)

            If NuevaFecha = noviembre1 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
    
        Case "25/12"
            diciembre25 = #12/25/2000#
            Año1 = Format(diciembre25, "yyyy")
            diciembre25 = Replace(diciembre25, Año1, Año)

            If NuevaFecha = diciembre25 Then
                dias = dias + 1
                NuevaFecha = DateAdd("D", dias, dt1)
            End If
        
    End Select
   
    'De acuerdo al dia que haya quedado, se saca el dia de la semana
    Select Case Weekday(NuevaFecha)

        Case vbSunday '   1   Domingo

        Case vbMonday '   2   Lunes

        Case vbTuesday '  3   Martes

        Case vbWednesday  '4   Miércoles

        Case vbThursday ' 5   Jueves

        Case vbFriday '   6   Viernes

        Case vbSaturday ' 7   Sábado
    End Select
    
    'Si la fecha cae en Sabado, la fecha se recorre 2 dias mas
    If Format$(NuevaFecha, "dddd") = "Sábado" Then
        dias = dias + 2
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    
        'Si la fecha cae en Domingo, la fecha se recorre 1 dia mas
    ElseIf Format$(NuevaFecha, "dddd") = "Domingo" Then
        dias = dias + 1
        NuevaFecha = DateAdd("D", dias, dt2)
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    Else
        'La Fecha No cae en dia Festivo, ni en sabado o domingo
        FechaEntrega = Format$(NuevaFecha, "dd/mm/yyyy")
        dt3 = FechaEntrega
        Text6.Text = dias
        dt3.ToolTipText = "La Fecha de Entrega es el: " & Format(FechaEntrega, "dddd, d mmmm yyyy")
    End If

End Sub

Private Sub Text6_Validate(KeepFocus As Boolean)

    If Text6.Text <> "" And Text6.Text <> "0" Then
        If Check3.value = 1 Then
            CalculaFechaAnticipo
        ElseIf Check3.value = 0 Then
            CalculaFechaTomaTalla
        End If

    Else
        KeepFocus = True
        MsgBox "Debes introducir un numero de días estimado o un numero mayor a 0", vbCritical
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

Public Sub Cierre(ByRef vsconecction As String)
    
    'Consulta para Saber Si el Expediente no esta & _
     ya cerrado por produccion
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta260 '" & vsconecction & "'", mi_conexion, mi_recordset, False, False)
    
    If mi_recordset.BOF Then
    
        vsconecction = "Permitir"
    
    ElseIf Not mi_recordset.EOF Then
        
        If mi_recordset("StatusCierre").value = "Cerrado" Then
            vsconecction = "Permitir"
        ElseIf mi_recordset("StatusCierre").value = "Abierto" Then
            vsconecction = "Denegado"
        Else
            vsconecction = "Denegado"
        End If
    
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    MyStatus = vsconecction

End Sub

