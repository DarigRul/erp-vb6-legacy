VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form TOTALES 
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   "Totales de Pedido X Razón Social"
   ClientHeight    =   5130
   ClientLeft      =   60
   ClientTop       =   330
   ClientWidth     =   11295
   FillColor       =   &H00C8BDA8&
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "TOTALES.frx":0000
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5130
   ScaleMode       =   0  'User
   ScaleWidth      =   11295
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCerrar 
      Caption         =   "Cancelar"
      Height          =   420
      Left            =   9960
      TabIndex        =   98
      Top             =   4560
      Width           =   990
   End
   Begin VB.CommandButton CmdEliminar 
      Caption         =   "Eliminar"
      Height          =   420
      Left            =   8760
      TabIndex        =   97
      Top             =   4560
      Width           =   990
   End
   Begin VB.CommandButton CmdGuardar 
      Caption         =   "Guardar"
      Height          =   420
      Left            =   7560
      TabIndex        =   96
      Top             =   4560
      Width           =   990
   End
   Begin VB.CommandButton CmdBuscar 
      Caption         =   "Buscar"
      Height          =   420
      Left            =   6420
      TabIndex        =   95
      Top             =   4560
      Width           =   990
   End
   Begin VB.CheckBox Check3 
      BackColor       =   &H00D5C6B9&
      Caption         =   "%:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   255
      Left            =   3600
      TabIndex        =   19
      Top             =   660
      Width           =   915
   End
   Begin VB.CheckBox Check4 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Monto:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   255
      Left            =   3600
      TabIndex        =   18
      Top             =   1020
      Width           =   915
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0%"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   5
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   4620
      TabIndex        =   17
      Top             =   660
      Width           =   615
   End
   Begin VB.TextBox Text7 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   4620
      TabIndex        =   16
      Top             =   1020
      Width           =   1335
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00D5C6B9&
      Caption         =   "%"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   255
      Left            =   8280
      TabIndex        =   15
      Top             =   540
      Width           =   495
   End
   Begin VB.CheckBox Check2 
      BackColor       =   &H00D5C6B9&
      Caption         =   " Montos"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   255
      Left            =   9360
      TabIndex        =   14
      Top             =   540
      Width           =   1215
   End
   Begin VB.TextBox Text5 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   9000
      TabIndex        =   13
      Top             =   1200
      Width           =   1575
   End
   Begin VB.TextBox Text4 
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   """$""#,##0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   2
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   9000
      TabIndex        =   12
      Top             =   840
      Width           =   1575
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0%"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   5
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   8160
      TabIndex        =   11
      Top             =   1200
      Width           =   615
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0%"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   5
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   8160
      TabIndex        =   10
      Top             =   840
      Width           =   615
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      Height          =   285
      Left            =   1500
      TabIndex        =   9
      Top             =   180
      Width           =   1215
   End
   Begin VB.ComboBox Combo5 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   1500
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   540
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Frame FProceso 
      BackColor       =   &H00CE9611&
      Caption         =   "¡ Uniformes Altima !                "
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
      Height          =   3795
      Left            =   3420
      TabIndex        =   0
      Top             =   660
      Visible         =   0   'False
      Width           =   4245
      Begin VB.PictureBox lblfondo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   600
         Picture         =   "TOTALES.frx":030A
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   3
         TabStop         =   0   'False
         Top             =   2040
         Width           =   2670
         Begin VB.Label lblPercentDown 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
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
            TabIndex        =   4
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
         Left            =   600
         Picture         =   "TOTALES.frx":209C
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   2040
         Width           =   2670
         Begin VB.Label lblPercentUp 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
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
            TabIndex        =   2
            Top             =   0
            Width           =   735
         End
      End
      Begin ACTIVESKINLibCtl.SkinLabel Label54 
         Height          =   735
         Left            =   540
         OleObjectBlob   =   "TOTALES.frx":3E2E
         TabIndex        =   5
         Top             =   480
         Width           =   3255
      End
      Begin ACTIVESKINLibCtl.SkinLabel Label56 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "TOTALES.frx":3F2C
         TabIndex        =   6
         Top             =   1560
         Width           =   3255
      End
      Begin ACTIVESKINLibCtl.SkinLabel LabRZ 
         Height          =   975
         Left            =   600
         OleObjectBlob   =   "TOTALES.frx":3FA0
         TabIndex        =   7
         Top             =   2400
         Width           =   3255
      End
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   2625
      Left            =   120
      TabIndex        =   20
      Top             =   1740
      Width           =   10875
      _ExtentX        =   19182
      _ExtentY        =   4630
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   13155752
      TabCaption(0)   =   "Detalle"
      TabPicture(0)   =   "TOTALES.frx":4012
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Frame1"
         Height          =   1875
         Left            =   60
         TabIndex        =   21
         Top             =   360
         Width           =   10755
         Begin MSFlexGridLib.MSFlexGrid Grid2 
            Height          =   1905
            Left            =   0
            TabIndex        =   22
            Top             =   0
            Width           =   10755
            _ExtentX        =   18971
            _ExtentY        =   3360
            _Version        =   393216
            Rows            =   7
            Cols            =   7
            FixedCols       =   0
            BackColor       =   16777215
            ForeColor       =   8421504
            BackColorFixed  =   8421504
            ForeColorFixed  =   14737632
            BackColorSel    =   13155752
            BackColorBkg    =   14737632
            GridColor       =   16777215
            GridColorFixed  =   16777215
            MousePointer    =   99
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MouseIcon       =   "TOTALES.frx":402E
         End
         Begin VB.Label Label51 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label51"
            Height          =   255
            Left            =   5640
            TabIndex        =   52
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label50 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label50"
            Height          =   255
            Left            =   4800
            TabIndex        =   51
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label49 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label49"
            Height          =   255
            Left            =   4080
            TabIndex        =   50
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label48 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label48"
            Height          =   255
            Left            =   3360
            TabIndex        =   49
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label27 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label27"
            Height          =   255
            Left            =   5520
            TabIndex        =   48
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label26 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label26"
            Height          =   255
            Left            =   2520
            TabIndex        =   47
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label25"
            Height          =   255
            Left            =   2520
            TabIndex        =   46
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label24"
            Height          =   255
            Left            =   2520
            TabIndex        =   45
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label23 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label23"
            Height          =   255
            Left            =   4680
            TabIndex        =   44
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label22 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label22"
            Height          =   255
            Left            =   4680
            TabIndex        =   43
            Top             =   600
            Width           =   735
         End
         Begin VB.Label Label21 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label21"
            Height          =   255
            Left            =   1680
            TabIndex        =   42
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label Label20 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label20"
            Height          =   255
            Left            =   1680
            TabIndex        =   41
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label19 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label19"
            Height          =   255
            Left            =   1680
            TabIndex        =   40
            Top             =   600
            Width           =   735
         End
         Begin VB.Label Label28 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label28"
            Height          =   255
            Left            =   5520
            TabIndex        =   39
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label2"
            Height          =   255
            Left            =   3840
            TabIndex        =   38
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label18 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label18"
            Height          =   255
            Left            =   3840
            TabIndex        =   37
            Top             =   600
            Width           =   735
         End
         Begin VB.Label Label17 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label17"
            Height          =   255
            Left            =   840
            TabIndex        =   36
            Top             =   1080
            Width           =   735
         End
         Begin VB.Label Label16 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label16"
            Height          =   255
            Left            =   840
            TabIndex        =   35
            Top             =   840
            Width           =   735
         End
         Begin VB.Label Label15 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label15"
            Height          =   255
            Left            =   840
            TabIndex        =   34
            Top             =   600
            Width           =   735
         End
         Begin VB.Label Label14 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label14"
            Height          =   255
            Left            =   3120
            TabIndex        =   33
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label13 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label13"
            Height          =   255
            Left            =   3120
            TabIndex        =   32
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label10 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label10"
            Height          =   255
            Left            =   120
            TabIndex        =   31
            Top             =   600
            Width           =   615
         End
         Begin VB.Label Label11 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label11"
            Height          =   255
            Left            =   120
            TabIndex        =   30
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label12 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label12"
            Height          =   255
            Left            =   120
            TabIndex        =   29
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label36"
            Height          =   255
            Left            =   1800
            TabIndex        =   28
            Top             =   240
            Width           =   615
         End
         Begin VB.Label Label37 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label37"
            Height          =   255
            Left            =   2520
            TabIndex        =   27
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label38 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label38"
            Height          =   255
            Left            =   6240
            TabIndex        =   26
            Top             =   480
            Width           =   615
         End
         Begin VB.Label Label39 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label39"
            Height          =   255
            Left            =   6240
            TabIndex        =   25
            Top             =   720
            Width           =   615
         End
         Begin VB.Label LabTA 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Height          =   255
            Left            =   480
            TabIndex        =   24
            Top             =   240
            Width           =   735
         End
         Begin VB.Label Label46 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label46"
            Height          =   255
            Left            =   6960
            TabIndex        =   23
            Top             =   480
            Width           =   735
         End
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "TOTALES.frx":4190
      Top             =   2040
   End
   Begin VB.Label Label73 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   94
      Top             =   2520
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label72 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   5460
      TabIndex        =   93
      Top             =   660
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label71 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   4620
      TabIndex        =   92
      Top             =   660
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label70 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   91
      Top             =   2880
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label69 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   90
      Top             =   2340
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label68 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   89
      Top             =   1800
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label67 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   88
      Top             =   1080
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label66 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   8460
      TabIndex        =   87
      Top             =   420
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label65 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   7740
      TabIndex        =   86
      Top             =   420
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label64 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   7020
      TabIndex        =   85
      Top             =   420
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label63 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   6180
      TabIndex        =   84
      Top             =   420
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label62 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   5460
      TabIndex        =   83
      Top             =   420
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label61 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   4620
      TabIndex        =   82
      Top             =   420
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label60 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   81
      Top             =   2640
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label59 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   80
      Top             =   2100
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label58 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   79
      Top             =   1560
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label57 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   78
      Top             =   840
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label53 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   -60
      TabIndex        =   77
      Top             =   3300
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label52 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   76
      Top             =   2760
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label47 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   75
      Top             =   2280
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label40 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   0
      TabIndex        =   74
      Top             =   660
      Visible         =   0   'False
      Width           =   675
   End
   Begin VB.Label Label41 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   60
      TabIndex        =   73
      Top             =   1620
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label42 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   3960
      TabIndex        =   72
      Top             =   180
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label43 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   4140
      TabIndex        =   71
      Top             =   120
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Label Label44 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   4620
      TabIndex        =   70
      Top             =   300
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label45 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   6180
      TabIndex        =   69
      Top             =   120
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "DESCUENTO Ó CARGO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   3600
      TabIndex        =   68
      Top             =   240
      Width           =   1785
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "FORMA DE PAGO"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   8640
      TabIndex        =   67
      Top             =   240
      Width           =   1395
   End
   Begin VB.Label Label30 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0D3C5&
      BackStyle       =   0  'Transparent
      Caption         =   "Entrega:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   7320
      TabIndex        =   66
      Top             =   1260
      Width           =   705
   End
   Begin VB.Label Label31 
      AutoSize        =   -1  'True
      BackColor       =   &H00E0D3C5&
      BackStyle       =   0  'Transparent
      Caption         =   "Anticipo:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00808080&
      Height          =   195
      Left            =   7320
      TabIndex        =   65
      Top             =   900
      Width           =   735
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   64
      Top             =   3000
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   63
      Top             =   360
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   60
      TabIndex        =   62
      Top             =   60
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   480
      TabIndex        =   61
      Top             =   240
      Width           =   915
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   -60
      TabIndex        =   60
      Top             =   3600
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label33 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   0
      TabIndex        =   59
      Top             =   1380
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label34 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   -120
      TabIndex        =   58
      Top             =   1800
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label35 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   -60
      TabIndex        =   57
      Top             =   2040
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label LRN 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   255
      Left            =   5700
      TabIndex        =   56
      Top             =   2280
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "% I.V.A.:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   480
      TabIndex        =   55
      Top             =   600
      Visible         =   0   'False
      Width           =   720
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   540
      TabIndex        =   54
      Top             =   780
      Visible         =   0   'False
      Width           =   45
   End
   Begin VB.Label Label29 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   195
      Left            =   6180
      TabIndex        =   53
      Top             =   720
      Visible         =   0   'False
      Width           =   45
   End
End
Attribute VB_Name = "TOTALES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************** PROGRAMA TOTALES X R. SOCIAL ****************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización del calculo total X cada Razón
'             Social que se haya capturado en la lista de personal.
'
'Observaciones: La información capturada se almacena en las tablas TPedidosFac
'               y Actualiza TPedXMod
'
'Autor: Ing Darig Rul
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim RowActual As Integer

Dim objAccess As Access.Application

Dim mi_comando    As Command

Dim mi_conexion   As ADODB.Connection

Dim mi_recordset  As ADODB.Recordset

Dim rs            As ADODB.Recordset

Dim rst           As ADODB.Recordset

Dim rst1          As ADODB.Recordset

Dim Query         As String, NoPedido As String, ctela As String

Dim NPrendas      As Integer, NAPrendas As Integer

Dim activo        As Integer, activod As Integer

Dim registro      As Integer, i As Integer, NumRazon As Integer

Dim cantidad      As Integer, cantidadAdic As Integer

Dim r99           As Long, r99total As Long

Dim cantidadTo    As Double, Total As Double, totalEsp As Double

Dim RSubtotal     As Double, RSubtotalEsp As Double

Dim RSubtotal1    As Double, Subtotal2 As Double

Dim MonAnt        As Double, MonEnt As Double

Dim MonDesc       As Double, MonSaldo As Double

Dim CostoTotal    As Double, Iva As Double

Dim DescPorcRS()  As Double, DescMontRS() As Double

Dim AntPorcRS()   As Double, EntPorcRS() As Double

Dim AntMontRS()   As Double, EntMontRS() As Double

Dim FilaActual    As Integer

Dim MyStatus      As String

Private registros As Double

Dim PorIVA        As Double

Dim Impuesto1Id   As Integer

Dim Error         As Boolean

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    Me.Caption = "Total de Pedido X Razón Social"
    
    Text1 = ""
    Text2 = ""
    Text3 = ""
    Text4 = ""
    Text5 = ""
    Text6 = ""
    Text7 = ""
    Text1.MaxLength = 15
    Text2.MaxLength = 5
    Text3.MaxLength = 5
    Text4.MaxLength = 10
    Text5.MaxLength = 10
    Text6.MaxLength = 6
    Text7.MaxLength = 11
    '    Combo5.Enabled = False
    Check1.Enabled = False
    Check2.Enabled = False
    Check3.Enabled = False
    Check4.Enabled = False
    Text2.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    Text6.Enabled = False
    Text7.Enabled = False
    Grid2.Enabled = False
    CmdGuardar.Enabled = False
    CmdEliminar.Enabled = False
    GridInicial
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set TOTALES = Nothing
End Sub

Private Sub GridInicial()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 11                  ' Número de columnas, contando la cabecera
        .Rows = 2
        
        ' el número de filas se asignará dinámicamente
        ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextMatrix(0, 0) = "Razón Social"
        .ColWidth(0) = 1500
        
        .TextMatrix(0, 1) = "Nombre Razón Social"
        .ColWidth(1) = 4000
        
        .TextMatrix(0, 2) = "No. Prendas"
        .ColWidth(2) = 1000
        
        .TextMatrix(0, 3) = Space(5) & "Subtotal1"
        .ColWidth(3) = 1300
        
        .TextMatrix(0, 4) = "Desc/Cargo"
        .ColWidth(4) = 1000
        
        .TextMatrix(0, 5) = Space(5) & "Subtotal2"
        .ColWidth(5) = 1300
        
        .TextMatrix(0, 6) = Space(6) & "IVA"
        .ColWidth(6) = 1000
        
        .TextMatrix(0, 7) = Space(5) & "Total Pedido"
        .ColWidth(7) = 1550
        
        .TextMatrix(0, 8) = Space(5) & "Anticipo"
        .ColWidth(8) = 1238
        
        .TextMatrix(0, 9) = Space(1) & "En la Entrega"
        .ColWidth(9) = 1238
        
        .TextMatrix(0, 10) = Space(3) & "En el Saldo"
        .ColWidth(10) = 1238
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignGeneral
        .ColAlignment(4) = flexAlignGeneral
        .ColAlignment(5) = flexAlignGeneral
        .ColAlignment(6) = flexAlignGeneral
        .ColAlignment(7) = flexAlignGeneral
        .ColAlignment(8) = flexAlignGeneral
        .ColAlignment(9) = flexAlignGeneral
        .ColAlignment(10) = flexAlignGeneral
    End With

End Sub

Private Sub CabeceraGrid()
    'Procedimiento que sirve para formar la cabezera con las distintas razones sociales que contenga el pedido

    'Consulta para saber cuantas razones sociales tiene el pedido
    'Excepto la razon 99(Sin razon Social)
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta398 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    'Variables que traen el total de registros obtenidos en la consulta
    
    LRN = mi_recordset.RecordCount
    
    'Se aumenta una fila mas por el encabezado
    
    NumRazon = mi_recordset.RecordCount + 1
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Consulta para saber si el pedido tiene adicionales, suma el campo CanEsp de la tabla TPersonalXCan
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta399 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    Set LabTA.DataSource = mi_recordset
    LabTA.DataField = ("TOTALA")
        
    'Si hay adicionales
    
    If LabTA > 0 Then 'si el pedido tiene adicionales
        'Se hace una fila mas en el grid
        NumRazon = NumRazon + 1
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Si hay por lo menos una razon social + la cabecera
    
    If NumRazon > 2 Then
        Check2.Enabled = False
        Check4.Enabled = False
        Text4.Enabled = False
        Text5.Enabled = False
        Text7.Enabled = False
    End If
    
    'Si no hay razonez sociales mas que la de el encabezado
    
    If NumRazon = 1 Then
        MsgBox " No hay Razones para mostrar, verifique que " & "el concentrado que lleno haya sido el de " & "especiales", vbCritical, "No Hay datos en el Concentrado Especial"
        cmdBuscar_Click
    End If
    
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 11                  ' Número de columnas, contando la cabecera
        .Rows = NumRazon            ' Número de filas, contando la cabecera
        
        ' el número de filas se asignará dinámicamente
        ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextMatrix(0, 0) = "Razón Social"
        .ColWidth(0) = 1500
        
        .TextMatrix(0, 1) = "Nombre Razón Social"
        .ColWidth(1) = 4000
        
        .TextMatrix(0, 2) = "No. Prendas"
        .ColWidth(2) = 1000
        
        .TextMatrix(0, 3) = Space(5) & "Subtotal1"
        .ColWidth(3) = 1300
        
        .TextMatrix(0, 4) = "Desc/Cargo"
        .ColWidth(4) = 1000
        
        .TextMatrix(0, 5) = Space(5) & "Subtotal2"
        .ColWidth(5) = 1300
        
        .TextMatrix(0, 6) = Space(6) & "IVA"
        .ColWidth(6) = 1000
        
        .TextMatrix(0, 7) = Space(5) & "Total Pedido"
        .ColWidth(7) = 1550
        
        .TextMatrix(0, 8) = Space(5) & "Anticipo"
        .ColWidth(8) = 1238
        
        .TextMatrix(0, 9) = Space(1) & "En la Entrega"
        .ColWidth(9) = 1238
        
        .TextMatrix(0, 10) = Space(3) & "En el Saldo"
        .ColWidth(10) = 1238
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignGeneral
        .ColAlignment(4) = flexAlignGeneral
        .ColAlignment(5) = flexAlignGeneral
        .ColAlignment(6) = flexAlignGeneral
        .ColAlignment(7) = flexAlignGeneral
        .ColAlignment(8) = flexAlignGeneral
        .ColAlignment(9) = flexAlignGeneral
        .ColAlignment(10) = flexAlignGeneral
    End With

End Sub

Private Sub Grid2_Click()
    'Procedimiento que sirve para asignar valores a cada razon social que se seleccione
    
    Dim r As Integer

    Dim c As Integer
    
    FilaActual = Grid2.RowSel
        
    'Ciclo que sirve para pintar la fila seleccionada de un color y las otras del mismo

    For r = 1 To Grid2.Rows - 1
        For c = 1 To Grid2.Cols - 1
            Grid2.ROW = r: Grid2.col = c: Grid2.ColSel = Grid2.Cols - 1 'color azul medio &HB8A081, azul mas elevado &HA38D61
            Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HC8BDA8: Grid2.CellForeColor = &H6A6A6A: Grid2.FillStyle = flexFillSingle
            'Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HC0C0C0: Grid2.CellForeColor = &H6A6A6A: Grid2.FillStyle = flexFillSingle
        Next c
    Next r
        
    'pinta la fila seleccionada
    
    For c = 1 To Grid2.Cols - 1
        Grid2.ROW = FilaActual: Grid2.col = c: Grid2.ColSel = Grid2.Cols - 1 'color azul medio &HB8A081, azul mas elevado &HA38D61
        Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HCE9611: Grid2.CellForeColor = &H8000000E: Grid2.FillStyle = flexFillSingle
    Next c
        
    'Valores que toman los controles
    
    Check1.value = 0
    Check2.value = 0
    Check3.value = 0
    Check4.value = 0
    Check1.Enabled = True
    Check3.Enabled = True
    Check2.Enabled = True
    Check4.Enabled = True
    Text2.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    Text7.Enabled = False
    Text2.Text = 0
    Text3.Text = 0
    Text6.Text = 0
    Text4.Text = 0
    Text5.Text = 0
    Text7.Text = 0
    RowActual = Grid2.TextMatrix(Grid2.RowSel, 0)
    Text6.Text = DescPorcRS(FilaActual)
    Text7.Text = DescMontRS(FilaActual)
    Text2.Text = AntPorcRS(FilaActual)
    Text3.Text = EntPorcRS(FilaActual)
    Text4.Text = AntMontRS(FilaActual)
    Text5.Text = EntMontRS(FilaActual)
    Grid2.Redraw = True
End Sub

Private Sub cmdBuscar_Click()

    Dim i As Integer
    
    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
            
            If Text1.Text = "" Then
                MsgBox "Introduce un numero de Pedido a buscar", vbExclamation + vbOKOnly
                Text1.SetFocus
            Else

                If Left(CmdBuscar.Caption, 7) = "Buscar" Then
                
                    'Consulta para saber si se ha seguido el & _
                     procedimiento adecuado de captura del pedido & _
                     es decir, haber capturado el pedido, la lista & _
                     de personal y el concentrado(s) correspondiente(s).
                 
                    Set mi_recordset = New ADODB.Recordset
                    NoPedido = Text1.Text
                    Call usersesion.Consulta("Execute Consulta400 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                
                    'Si no se ha seguido el procedimiento
                
                    If mi_recordset.BOF Then
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        MsgBox "No hay datos para calcular en el Pedido: " & NoPedido & ", verifique que haya capturado el concentrado adecuado", vbCritical, "Error al buscar el Pedido"
                        Text1.Text = ""
                        Text1.SetFocus
                    Else
                        'Si el procedimiento ha sido correcto
                    
                        r99 = 0
                        r99total = 0
                        RSubtotal = 0
                        RSubtotalEsp = 0
                        RSubtotal1 = 0
                        NPrendas = 0
                        NAPrendas = 0
                    
                        'Se cambia de nombre este botón y la imagen
                    
                        CmdBuscar.Caption = "Buscar"
                        'CmdBuscar.Picture = Picture3.Picture
                        CmdBuscar.ToolTipText = "Buscar"
                    
                        'Se cambian las propiedades de los controles
                    
                        Text2.Text = 0
                        Text3.Text = 0
                        Text4.Text = 0
                        Text5.Text = 0
                        Text6.Text = 0
                        Text7.Text = 0
                        Text1.Locked = True
                        Grid2.Enabled = True
                        CmdCerrar.Enabled = True
                        CmdGuardar.Enabled = True
                        CmdEliminar.Enabled = True
                    
                        'El Id del impuesto lo obtiene de la tabla TPedidos
                    
                        Impuesto1Id = mi_recordset("Impuesto1Id").value

                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    
                        'Consulta para saber si ya se han guardados los calculos anteriormente
                    
                        Set mi_recordset = New ADODB.Recordset
                        Call usersesion.Consulta("Execute Consulta401 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
            
                        Set Label6.DataSource = mi_recordset
                        Label6.DataField = "NoPedido"
                    
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    
                        'Si no se han guardado Calculos de los Totales
                    
                        If Label6 = "" Then
                            'Combo5.Text = ""
                        
                            'Consulta para traer el Precio y el Tipo de Precio a usar del pedido
                        
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute Consulta402 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                    
                            Set Label47.DataSource = mi_recordset
                            Label47.DataField = "Locales"
                            Label47 = Label47
                        
                            Set Label67.DataSource = mi_recordset
                            Label67.DataField = "PNuevos"
                            Label67 = Label67
                        
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                        
                            'Entrar al procedimiento
                        
                            CabeceraGrid
                        
                            'Consulta para traer todas las Razones Sociales que existan del pedido, excepto la razón social 99
                        
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute Consulta403 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                
                            Set Label11.DataSource = mi_recordset
                            Label11.DataField = "NoRazonSocial"
                            Label11 = Label11
                            
                            Set Label29.DataSource = mi_recordset
                            Label29.DataField = "NomRazonSocial"
                            Label29 = Label29
                        
                            Dim rsocial As Integer
                        
                            'Se asigna el total de R. Sociales
                        
                            rsocial = mi_recordset.RecordCount
                        
                            'Si el Total de R. Sociales es <> 0
                        
                            If rsocial <> 0 Then
                                i = 0

                                While Not mi_recordset.EOF

                                    '********************************************************************************
                                    'totaliza el número de prendas y genera el subtotal1 por cada razón social
                                
                                    i = i + 1
                                
                                    'Pone el número de razón social si la columna "R Social" esta vacía
                                
                                    If Grid2.TextMatrix(i, 0) = "" Then
                                        Grid2.TextMatrix(i, 0) = Label11
                                        CalculaTotalN
                                        Grid2.TextMatrix(i, 1) = Label29
                                        Grid2.TextMatrix(i, 2) = NPrendas
                                        Grid2.TextMatrix(i, 3) = RSubtotal

                                        'Si el número de razón social es igual al de la columna "R Social" la primera celda es igual a label11
                                    ElseIf Grid2.TextMatrix(i, 0) = Label11 Then
                                        Grid2.TextMatrix(i, 0) = Label11
                                        CalculaTotalN
                                        Grid2.TextMatrix(i, 1) = Label29
                                        Grid2.TextMatrix(i, 2) = NPrendas
                                        Grid2.TextMatrix(i, 3) = RSubtotal
                                    End If
                                
                                    '********************************************************************************
                                
                                    'Siguiente Registro de la consulta
                                
                                    mi_recordset.MoveNext
                                
                                    'Sa cambian valores
                                
                                    Total = 0
                                    RSubtotal = 0
                                    NPrendas = 0
                                
                                    If Not mi_recordset.EOF Then
                                        totalEsp = 0
                                        RSubtotalEsp = 0
                                        NAPrendas = 0
                                    End If
                                
                                Wend
                            
                                'Si el Total de Prendas Adicionales es mayor a 0
                            
                                If LabTA > 0 Then 'si el pedido tiene adicionales
                                    'Si la ultima celda esta vacia
                                
                                    If Grid2.TextMatrix(Grid2.Rows - 1, 0) = "" Then
                                        Grid2.TextMatrix(Grid2.Rows - 1, 0) = 99
                                        r99 = NAPrendas
                                        r99total = RSubtotalEsp
                                        Grid2.TextMatrix(Grid2.Rows - 1, 2) = r99
                                        Grid2.TextMatrix(Grid2.Rows - 1, 3) = r99total
                                
                                        'Si la ultima celda es igual a 99
                                    ElseIf Grid2.TextMatrix(Grid2.Rows - 1, 0) = 99 Then
                                        Grid2.TextMatrix(Grid2.Rows - 1, 0) = 99
                                        r99 = r99 + NAPrendas
                                        r99total = r99total + RSubtotalEsp
                                        Grid2.TextMatrix(Grid2.Rows - 1, 2) = r99
                                        Grid2.TextMatrix(Grid2.Rows - 1, 3) = r99total
                                    End If
                                                                      
                                End If
                            
                                'Se cambian valores
                            
                                r99 = 0
                                r99total = 0
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                                
                                'Trae el Nombre de la Razón Social No.99 y lo agrega en el Grid2, columna 99.
                                
                                If Grid2.TextMatrix(Grid2.Rows - 1, 0) = 99 Then
                                
                                    Set mi_recordset = New ADODB.Recordset
                                    Call usersesion.Consulta("Execute TraerNombreRazonsocial '" & Text1.Text & "',99", mi_conexion, mi_recordset, False, False)
 
                                    If Not mi_recordset.EOF Then
                                        Grid2.TextMatrix(Grid2.Rows - 1, 1) = mi_recordset.Fields("NombreRazSocial")
                                    Else
                                        Grid2.TextMatrix(Grid2.Rows - 1, 1) = "Sin Razon Social"
                                    End If
                                    
                                    mi_recordset.Close
                                    Set mi_recordset = Nothing
                                
                                End If
                                
                            Else
                                'Si no hay razones Sociales
                            
                                mi_recordset.Close
                                Set mi_recordset = Nothing
                            
                                'Si el total de prendas especiales es mayor de 0
                            
                                If LabTA > 0 Then 'si el pedido tiene adicionales
                                    '********************************************************************************
                                
                                    For i = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(i, 0) = "" Then 'Número Razón Social
                                            Grid2.TextMatrix(i, 0) = 99
                                            CalculaTotalN
                                            Grid2.TextMatrix(i, 2) = NAPrendas 'Número de prendas
                                            Grid2.TextMatrix(i, 3) = RSubtotalEsp 'SubTotal1

                                            Exit For

                                        ElseIf Grid2.TextMatrix(i, 0) = 99 Then
                                            Grid2.TextMatrix(i, 0) = 99
                                            CalculaTotalN
                                            Grid2.TextMatrix(i, 2) = NAPrendas 'Número de prendas
                                            Grid2.TextMatrix(i, 3) = RSubtotalEsp 'SubTotal1

                                            Exit For

                                        End If
                                        
                                        'Trae el Nombre de la Razón Social No.99 y lo agrega en el Grid2, columna 99.
                                        
                                        If Grid2.TextMatrix(i, 0) = 99 Then
                                        
                                            Set mi_recordset = New ADODB.Recordset
                                            Call usersesion.Consulta("Execute TraerNombreRazonsocial '" & Text1.Text & "',99", mi_conexion, mi_recordset, False, False)

                                            If Not mi_recordset.EOF Then
                                                Grid2.TextMatrix(i, 1) = mi_recordset.Fields("NombreRazSocial")
                                            Else
                                                Grid2.TextMatrix(i, 1) = "Sin Razon Social"
                                            End If
                                    
                                            mi_recordset.Close
                                            Set mi_recordset = Nothing
                                            
                                        End If

                                    Next
                                
                                    '********************************************************************************
                                End If

                                Total = 0
                                totalEsp = 0
                                RSubtotal = 0
                                RSubtotalEsp = 0
                                NPrendas = 0
                                NAPrendas = 0
                            End If
                        
                            'Entra al procedimiento
                        
                            CalculaInicial
                        
                        Else
                            'Recalcula los totales y los almacena en la tabla TPedidosFac
                            
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute RecalcularTotRaz '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                            
                            'Los calculos ya han sido guardados
                            'Establecer valores iniciales
                        
                            'ist110510 elimina la matriz
                        
                            Erase AntPorcRS  'MontoAnticipoPorc
                            Erase EntPorcRS  'MontoEntregaPorc
                            Erase DescPorcRS 'MontoDescuentoPorc
                            Erase AntMontRS  'MontoAnticipo
                            Erase EntMontRS  'MontoEntrega
                            Erase DescMontRS 'MontoDescuento
                        
                            'Entrar al procedimiento
                        
                            CabeceraGrid
                        
                            'Consulta para saber si los adicionales son con IVA, es lo trae del campo TPedidos.AdicionalesIVA
                        
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute Consulta404 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                
                            Set Label73.DataSource = mi_recordset
                            Label73.DataField = "AdicionalesIVA"
                            Label73 = Label73
                        
                            mi_recordset.Close
                            Set mi_recordset = Nothing
                        
                            'Consulta para traer los registros de la tabla TPedidosFac
                        
                            Set mi_recordset = New ADODB.Recordset
                            Call usersesion.Consulta("Execute Consulta405 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
                
                            Set Label19.DataSource = mi_recordset
                            Label19.DataField = "NoRazonSocial"
                            Set Label29.DataSource = mi_recordset
                            Label29.DataField = "NomRazonSocial"
                            Set Label20.DataSource = mi_recordset
                            Label20.DataField = "TotalPrendas"
                            Set Label21.DataSource = mi_recordset
                            Label21.DataField = "Subtotal1"
                            Set Label22.DataSource = mi_recordset
                            Label22.DataField = "Descuento"
                            Set Label23.DataSource = mi_recordset
                            Label23.DataField = "Subtotal2"
                            Set Label24.DataSource = mi_recordset
                            Label24.DataField = "CantidadIVA"
                            Set Label25.DataSource = mi_recordset
                            Label25.DataField = "CostoTotal"
                            Set Label26.DataSource = mi_recordset
                            Label26.DataField = "Anticipo"
                            Set Label27.DataSource = mi_recordset
                            Label27.DataField = "Entrega"
                            Set Label28.DataSource = mi_recordset
                            Label28.DataField = "Saldo"
                            Set Label57.DataSource = mi_recordset
                            Label57.DataField = "MontoAnticipoPorc"
                            Set Label58.DataSource = mi_recordset
                            Label58.DataField = "MontoEntregaPorc"
                            Set Label59.DataSource = mi_recordset
                            Label59.DataField = "MontoDescuentoPorc"
                            Set Label60.DataSource = mi_recordset
                            Label60.DataField = "MontoAnticipo"
                            Set Label61.DataSource = mi_recordset
                            Label61.DataField = "MontoEntrega"
                            Set Label62.DataSource = mi_recordset
                            Label62.DataField = "MontoDescuento"
                        
                            i = 0

                            If Not mi_recordset.EOF Then
                                ReDim AntPorcRS(mi_recordset.RecordCount)  'MontoAnticipoPorc
                                ReDim EntPorcRS(mi_recordset.RecordCount)  'MontoEntregaPorc
                                ReDim DescPorcRS(mi_recordset.RecordCount) 'MontoDescuentoPorc
                                ReDim AntMontRS(mi_recordset.RecordCount)  'MontoAnticipo
                                ReDim EntMontRS(mi_recordset.RecordCount)  'MontoEntrega
                                ReDim DescMontRS(mi_recordset.RecordCount) 'MontoDescuento
                            End If
                
                            While Not mi_recordset.EOF

                                '********************************************************************************
                            
                                i = i + 1
                                
                                Grid2.TextMatrix(i, 0) = Label19  'No. Rsocial
                                Grid2.TextMatrix(i, 1) = Label29  'Nombre Rsocial
                                Grid2.TextMatrix(i, 2) = Label20  'Prendas Totales
                                Grid2.TextMatrix(i, 3) = Label21  'subtotal1
                                Grid2.TextMatrix(i, 4) = Label22  'Descuento
                                Grid2.TextMatrix(i, 5) = Label23  'Subtotal2
                                Grid2.TextMatrix(i, 6) = Label24  'IVA
                                Grid2.TextMatrix(i, 7) = Label25  'CostoTotal
                                Grid2.TextMatrix(i, 8) = Label26  'Anticipo
                                Grid2.TextMatrix(i, 9) = Label27  'Entrega
                                Grid2.TextMatrix(i, 10) = Label28  'Saldo
                                AntPorcRS(i) = Label57  'MontoAnticipoPorc
                                EntPorcRS(i) = Label58  'MontoEntregaPorc
                                DescPorcRS(i) = Label59 'MontoDescuentoPorc
                                AntMontRS(i) = Label60  'MontoAnticipo
                                EntMontRS(i) = Label61  'MontoEntrega
                                DescMontRS(i) = Label62 'MontoDescuento
                            
                                '********************************************************************************
                            
                                'Mueve al siguiente registro
                            
                                mi_recordset.MoveNext

                            Wend

                            mi_recordset.Close
                            Set mi_recordset = Nothing
                            
                        End If
                    End If

'
'                    'Si se desea Cancelar se cambian las propiedades de los controles
'                ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'                    'Se cambia de nombre este botón y la imagen
'
'                    CmdBuscar.Caption = "&Buscar"
'                    'CmdBuscar.Picture = Picture2.Picture
'                    CmdBuscar.ToolTipText = "Buscar un Registro"
'                    Text1.Text = ""
'                    Check1.value = 0
'                    Check2.value = 0
'                    Check3.value = 0
'                    Check4.value = 0
'                    Text2.Text = ""
'                    Text3 = ""
'                    Text4 = ""
'                    Text5 = ""
'                    Text6 = ""
'                    Text7 = ""
'
'                    'ist110510 elimina la matriz
'
'                    Erase AntPorcRS
'                    Erase EntPorcRS
'                    Erase DescPorcRS
'                    Erase AntMontRS
'                    Erase EntMontRS
'                    Erase DescMontRS
'
'                    Check1.Enabled = False
'                    Check2.Enabled = False
'                    Check3.Enabled = False
'                    Check4.Enabled = False
'                    Text2.Enabled = False
'                    Text3.Enabled = False
'                    Text4.Enabled = False
'                    Text5.Enabled = False
'                    Text6.Enabled = False
'                    Text7.Enabled = False
'                    Text1.Locked = False
'                    '                Combo5.Clear
'                    '                LlenaCombo5
'                    '                Combo5.Enabled = False
'                    CmdGuardar.Enabled = False
'                    CmdEliminar.Enabled = False
'
'                    RowActual = 0
'                    CmdCerrar.Enabled = True
'                    Text1.SetFocus
'
'                    If NumRazon <> 1 Then
'
'                        With Grid2
'                            .Clear
'                            .Rows = 2
'                            .TextMatrix(0, 0) = "Razón Social"
'                            .ColWidth(0) = 1500
'                            .TextMatrix(0, 1) = "Nombre Razón Social"
'                            .ColWidth(1) = 3000
'                            .TextMatrix(0, 2) = "No. Prendas"
'                            .ColWidth(2) = 1000
'                            .TextMatrix(0, 3) = Space(5) & "Subtotal1"
'                            .ColWidth(3) = 1300
'                            .TextMatrix(0, 4) = "Desc/Cargo"
'                            .ColWidth(4) = 1000
'                            .TextMatrix(0, 5) = Space(5) & "Subtotal2"
'                            .ColWidth(5) = 1300
'                            .TextMatrix(0, 6) = Space(6) & "IVA"
'                            .ColWidth(6) = 1000
'                            .TextMatrix(0, 7) = Space(5) & "Total Pedido"
'                            .ColWidth(7) = 1500
'                            .TextMatrix(0, 8) = Space(5) & "Anticipo"
'                            .ColWidth(8) = 1238
'                            .TextMatrix(0, 9) = Space(1) & "En la Entrega"
'                            .ColWidth(9) = 1238
'                            .TextMatrix(0, 10) = Space(3) & "En el Saldo"
'                            .ColWidth(10) = 1238
'                            .ColAlignment(0) = flexAlignCenterCenter
'                            .ColAlignment(1) = flexAlignCenterCenter
'                            .ColAlignment(2) = flexAlignCenterCenter
'                            .ColAlignment(3) = flexAlignGeneral
'                            .ColAlignment(4) = flexAlignGeneral
'                            .ColAlignment(5) = flexAlignGeneral
'                            .ColAlignment(6) = flexAlignGeneral
'                            .ColAlignment(7) = flexAlignGeneral
'                            .ColAlignment(8) = flexAlignGeneral
'                            .ColAlignment(9) = flexAlignGeneral
'                            .ColAlignment(10) = flexAlignGeneral
'                            .Enabled = False
'                        End With
'
'                    End If
                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Public Sub CalculaTotalN()
    'Procedimiento que realiza los calculos de las R. Sociales
    
    'Consulta para traer solo los Números de Consecutivos del pedido de la tabla tpedxmod
    
    Set rs = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta406 '" & Text1.Text & "'", mi_conexion, rs, False, False)
    
    Set Label12.DataSource = rs
    Label12.DataField = "Consec"
    Label12 = Label12
    
    Dim p As Integer

    p = 1
    registros = rs.RecordCount
    
    'Aparece la Pantalla de Proceso
    
    FProceso.Visible = True
    FProceso.ZOrder
    Set_Barra
    
    'Cambia el titulo del proceso de acuerdo a la R. Social que se este cargando
    
    If Label11 = "" Then 'número de razón social
        LabRZ.Caption = "¡Calculando el total de prendas Adicionales!"
    Else
        LabRZ.Caption = "¡Calculando los totales  de la Razón Social " & Label11 & "!"
    End If
    
    While Not rs.EOF

        Dim rst  As ADODB.Recordset

        Dim masN As Integer

        Dim masA As Integer
        
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardad
        
        If p <= registros Then
            DibujaBarra (p / registros)
        End If
        
        'Si la R. Social viene vacia, entonces la razon es la 99
        
        If Label11 = "" Then 'número de razón social
            'obtiene el total de prendas especiales por No. de pedido y Consecutivo del campo TPersonalXCan.CanEsp
            'Esta información proviene de los concentrados especiales
            
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta407 '" & Text1.Text & "'," & Label12, mi_conexion, rst, False, False)
            
            Set Label36.DataSource = rst
            Label36.DataField = "CanEsp"
            
            If Label36 = "" Then
                masA = 0
            Else
                masA = Label36
            End If
                        
            rst.Close
            Set rst = Nothing
        Else
            'Existen R. Sociales
            'obtiene el total de prendas normales por No. de pedido, No. razón social y Consecutivo del campo TPersonalXCan.CanEsp
            'Esta información proviene de los concentrados normales
            
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta408 '" & Text1.Text & "'," & Label11 & "," & Label12, mi_conexion, rst, False, False)
            
            Set Label13.DataSource = rst
            Label13.DataField = "CanPren"
            
            If Label13 = "" Then
                masN = 0
            Else
                masN = Label13
            End If
            
            rst.Close
            Set rst = Nothing
            
            'Si hay registros de prendas especiales
            
            If LabTA <> 0 Then 'si el pedido tiene adicionales
                'Esta información proviene de los concentrados especiales
                
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta409 '" & Text1.Text & "'," & Label12, mi_conexion, rst, False, False)
                
                Set Label64.DataSource = rst
                Label64.DataField = "CanEsp"
                
                rst.Close
                Set rst = Nothing
                
                'Acumula las prendas normaes y especiales
                
                If Label64 = "" Then
                    masA = 0
                Else
                    masA = Label64
                End If
            End If
        End If
        
        'trae el precio de la prenda por No. de pedido y consecutivo del campo TPedXMod.PrecioUnitario
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta410 '" & Text1.Text & "'," & Label12, mi_conexion, rst, False, False)
         
        Set Label14.DataSource = rst
        Label14.DataField = "PrecioUnitario"
        Label14 = Label14
       
        rst.Close
        Set rst = Nothing
        
        Total = masN * Label14 'se obtiene el subtotal1 de prendas normales
        totalEsp = masA * Label14 'se obtiene el subtotal1 de prendas especiales
        
        'Asigna los valores calculados a cada variable
        
        RSubtotal = RSubtotal + Total 'subtotal1 de prendas normales
        NPrendas = NPrendas + masN 'total prendas normales
        
        RSubtotalEsp = RSubtotalEsp + totalEsp 'subtotal1 de prendas especiales
        NAPrendas = NAPrendas + masA 'total prendas especiales
        
        'mueve al siguiente registro
        
        rs.MoveNext
        p = p + 1

    Wend
    
    'Se oculta la pantalla de proceso
    
    FProceso.Visible = False
    
    rs.Close
    Set rs = Nothing
End Sub

'Public Sub TotalizarPrendsasSubTotal1()
'    'Procedimiento que realiza los calculos de las R. Sociales
'
'    'Consulta para traer solo los Números de Consecutivos del pedido de la tabla tpedxmod
'
'    Set rs = New ADODB.Recordset
'    Call usersesion.Consulta("Execute Consulta406 '" & Text1.Text & "'", mi_conexion, rs, False, False)
'
'    Set Label12.DataSource = rs
'    Label12.DataField = "Consec"
'    Label12 = Label12
'
'    Dim p As Integer
'    p = 1
'    registros = rs.RecordCount
'
'    'Aparece la Pantalla de Proceso
'
'    FProceso.Visible = True
'    FProceso.ZOrder
'    Set_Barra
'
'    'Cambia el titulo del proceso de acuerdo a la R. Social que se este cargando
'
'    If Label11 = "" Then 'número de razón social
'        LabRZ.Caption = "¡Calculando el total de prendas Adicionales!"
'    Else
'        LabRZ.Caption = "¡Calculando los totales  de la Razón Social " & Label11 & "!"
'    End If
'
'    While Not rs.EOF
'        Dim rst As ADODB.Recordset
'        Dim masN As Integer
'        Dim masA As Integer
'
'        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardad
'
'        If p <= registros Then
'            DibujaBarra (p / registros)
'        End If
'
'        'Si la R. Social viene vacia, entonces la razon es la 99
'
'        If Label11 = "" Then 'número de razón social
'            'obtiene el total de prendas especiales por No. de pedido y Consecutivo del campo TPersonalXCan.CanEsp
'            'Esta información proviene de los concentrados especiales
'
'            Set rst = New ADODB.Recordset
'            Call usersesion.Consulta("Execute Consulta407 '" & Text1.Text & "'," & Label12, mi_conexion, rst, False, False)
'
'            Set Label36.DataSource = rst
'            Label36.DataField = "CanEsp"
'
'            If Label36 = "" Then
'                masA = 0
'            Else
'                masA = Label36
'            End If
'
'            rst.Close
'            Set rst = Nothing
'        Else
'            'Existen R. Sociales
'            'obtiene el total de prendas normales por No. de pedido, No. razón social y Consecutivo del campo TPersonalXCan.CanEsp
'            'Esta información proviene de los concentrados normales
'
'            Set rst = New ADODB.Recordset
'            Call usersesion.Consulta("Execute Consulta408 '" & Text1.Text & "'," & Label11 & "," & Label12, mi_conexion, rst, False, False)
'
'            Set Label13.DataSource = rst
'            Label13.DataField = "CanPren"
'
'            If Label13 = "" Then
'                masN = 0
'            Else
'                masN = Label13
'            End If
'
'            rst.Close
'            Set rst = Nothing
'
'            'Si hay registros de prendas especiales
'
'            If LabTA <> 0 Then 'si el pedido tiene adicionales
'                'Esta información proviene de los concentrados especiales
'
'                Set rst = New ADODB.Recordset
'                Call usersesion.Consulta("Execute Consulta409 '" & Text1.Text & "'," & Label12, mi_conexion, rst, False, False)
'
'                Set Label64.DataSource = rst
'                Label64.DataField = "CanEsp"
'
'                rst.Close
'                Set rst = Nothing
'
'                'Acumula las prendas normaes y especiales
'
'                If Label64 = "" Then
'                    masA = 0
'                Else
'                    masA = Label64
'                End If
'            End If
'        End If
'
'        'trae el precio de la prenda por No. de pedido y consecutivo del campo TPedXMod.PrecioUnitario
'
'        Set rst = New ADODB.Recordset
'        Call usersesion.Consulta("Execute Consulta410 '" & Text1.Text & "'," & Label12, mi_conexion, rst, False, False)
'
'        Set Label14.DataSource = rst
'        Label14.DataField = "PrecioUnitario"
'        Label14 = Label14
'
'        rst.Close
'        Set rst = Nothing
'
'        Total = masN * Label14 'se obtiene el subtotal1 de prendas normales
'        totalEsp = masA * Label14 'se obtiene el subtotal1 de prendas especiales
'
'        'Asigna los valores calculados a cada variable
'
'        RSubtotal = RSubtotal + Total 'subtotal1 de prendas normales
'        NPrendas = NPrendas + masN 'total prendas normales
'        RSubtotalEsp = RSubtotalEsp + totalEsp 'subtotal1 de prendas especiales
'        NAPrendas = NAPrendas + masA 'total prendas especiales
'
'        'mueve al siguiente registro
'
'        rs.MoveNext
'        p = p + 1
'    Wend
'
'    'Se oculta la pantalla de proceso
'
'    FProceso.Visible = False
'
'    rs.Close
'    Set rs = Nothing
'End Sub

Public Sub CalculaInicial()
    'Procedimiento que inicia los calculos iniciales cuando no se han guardado calculos anteriormente
    
    Dim z As Integer
    
    'ist110510 elimina la matriz
    
    Erase AntPorcRS
    Erase EntPorcRS
    Erase DescPorcRS
    Erase AntMontRS
    Erase EntMontRS
    Erase DescMontRS
    
    'Consulta para traer la fecha de Anticipo, esta nos sirve para saber si se habilita la opcion & _
     del anticipo en la pantalla.
     
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta411 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label72.DataSource = mi_recordset
    Label72.DataField = "FechaAnticipo"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "SinCosto"
    Set Label73.DataSource = mi_recordset
    Label73.DataField = "AdicionalesIVA"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Obtiene el porcentaje de iva
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
    PorIVA = 0

    If Not mi_recordset.EOF Then
        PorIVA = mi_recordset.Fields("Porcentaje")
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    ReDim AntPorcRS(NumRazon - 1)
    ReDim EntPorcRS(NumRazon - 1)
    ReDim DescPorcRS(NumRazon - 1)
    ReDim AntMontRS(NumRazon - 1)
    ReDim EntMontRS(NumRazon - 1)
    ReDim DescMontRS(NumRazon - 1)
    
    'Ciclo que recorre todas las razones sociales y realiza los calculos iniciales

    For z = 1 To NumRazon - 1

        If Grid2.TextMatrix(z, 3) <> "" Then   '-Rogelio
            
            MonDesc = 0 * Grid2.TextMatrix(z, 3)   '-Rogelio
            Grid2.TextMatrix(z, 4) = MonDesc       '-Rogelio
            RSubtotal1 = Grid2.TextMatrix(z, 3) - Grid2.TextMatrix(z, 4)    '-Rogelio

            If RSubtotal1 <> 0 Then
                RSubtotal1 = Format$(RSubtotal1, "##########.##")

                If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                    RSubtotal1 = Format$(RSubtotal1, "##########")
                End If
            End If

            DescPorcRS(z) = 0
            DescMontRS(z) = 0
                
            Grid2.TextMatrix(z, 5) = RSubtotal1     'Rogelio
                
            If Grid2.TextMatrix(z, 0) = 99 Then
                If Label73 = 1 Then

                    If PorIVA = 0 Then
                        Iva = 0 'Grid2.TextMatrix(z, 4)
                    Else
                        Iva = (PorIVA / 100) * Grid2.TextMatrix(z, 5)   'Rogelio
                    End If

                    If Iva <> 0 Then
                        Iva = Format$(Iva, "##########.##")

                        If Iva = Format$(Iva, "##########.") Then
                            Iva = Format$(Iva, "##########")
                        End If
                    End If

                Else
                    Iva = (0) * Grid2.TextMatrix(z, 5)         '-Rogelio

                    If Iva <> 0 Then
                        Iva = Format$(Iva, "##########.##")

                        If Iva = Format$(Iva, "##########.") Then
                            Iva = Format$(Iva, "##########")
                        End If
                    End If
                  
                End If

            Else

                If PorIVA = 0 Then
                    Iva = 0 'Grid2.TextMatrix(z, 4)
                Else
                    Iva = (PorIVA / 100) * Grid2.TextMatrix(z, 5)   '-Rogelio
                End If

                If Iva <> 0 Then
                    Iva = Format$(Iva, "##########.##")

                    If Iva = Format$(Iva, "##########.") Then
                        Iva = Format$(Iva, "##########")
                    End If
                End If
            End If

            Grid2.TextMatrix(z, 6) = Iva     '-Rogelio
                
            CostoTotal = Grid2.TextMatrix(z, 5) + Iva 'Grid2.TextMatrix(z, 5)  '-Rogelio

            If CostoTotal <> 0 Then
                CostoTotal = Format$(CostoTotal, "##########.##")

                If CostoTotal = Format$(CostoTotal, "##########.") Then
                    CostoTotal = Format$(CostoTotal, "##########")
                End If
            End If
                
            Grid2.TextMatrix(z, 7) = CostoTotal   '-Rogelio
                
            'Si el precio es sin costo
            
            If Label15 = 1 Then
                'Si no hay anticipo en el pedido general
                
                MonAnt = 0 * Grid2.TextMatrix(z, 7)   '-Rogelio

                If MonAnt <> 0 Then
                    MonAnt = Format$(MonAnt, "##########.##")

                    If MonAnt = Format$(MonAnt, "##########.") Then
                        MonAnt = Format$(MonAnt, "##########")
                    End If
                End If

            Else

                'Si hay anticipo en el pedido general
                
                If Label72 <> "S/Anticipo" Then
                    MonAnt = (50 / 100) * Grid2.TextMatrix(z, 7)   '-Rogelio

                    If MonAnt <> 0 Then
                        MonAnt = Format$(MonAnt, "##########.##")

                        If MonAnt = Format$(MonAnt, "##########.") Then
                            MonAnt = Format$(MonAnt, "##########")
                        End If
                    End If

                Else
                    'Si no hay anticipo en el pedido general
                    
                    MonAnt = 0 * Grid2.TextMatrix(z, 7)    '-Rogelio

                    If MonAnt <> 0 Then
                        MonAnt = Format$(MonAnt, "##########.##")

                        If MonAnt = Format$(MonAnt, "##########.") Then
                            MonAnt = Format$(MonAnt, "##########")
                        End If
                    End If
                End If
            End If
                                
            Grid2.TextMatrix(z, 8) = MonAnt    '-Rogeliio
                
            'Si el precio es sin costo
            
            If Label15 = 1 Then
                AntPorcRS(z) = 0
                AntMontRS(z) = MonAnt
            Else

                'Si hay anticipo en el pedido general
                
                If Label72 <> "S/Anticipo" Then
                    AntPorcRS(z) = 50
                    AntMontRS(z) = MonAnt
                Else
                    'Si no hay anticipo en el pedido general
                    
                    AntPorcRS(z) = 0
                    AntMontRS(z) = MonAnt
                End If
            End If
                
            'Si el precio es sin costo
            
            If Label15 = 1 Then
                'Si no hay anticipo en el pedido general
                
                MonEnt = 0

                If MonEnt <> 0 Then
                    MonEnt = Format$(MonEnt, "##########.##")

                    If MonEnt = Format$(MonEnt, "##########.") Then
                        MonEnt = Format$(MonEnt, "##########")
                    End If
                End If

            Else
                'Si hay anticipo en el pedido general
                
                If Label72 <> "S/Anticipo" Then
                    MonEnt = (40 / 100) * Grid2.TextMatrix(z, 7)    '-Rogelio

                    If MonEnt <> 0 Then
                        MonEnt = Format$(MonEnt, "##########.##")

                        If MonEnt = Format$(MonEnt, "##########.") Then
                            MonEnt = Format$(MonEnt, "##########")
                        End If
                    End If

                Else
                    'Si no hay anticipo en el pedido general
                    
                    MonEnt = (100 / 100) * Grid2.TextMatrix(z, 7)    '-Rogelio

                    If MonEnt <> 0 Then
                        MonEnt = Format$(MonEnt, "##########.##")

                        If MonEnt = Format$(MonEnt, "##########.") Then
                            MonEnt = Format$(MonEnt, "##########")
                        End If
                    End If
                End If
            End If
                
            Grid2.TextMatrix(z, 9) = MonEnt    '-Rogelio
                
            'Si el precio es sin costo
            
            If Label15 = 1 Then
                EntPorcRS(z) = 0
                EntMontRS(z) = MonEnt
            Else

                'Si hay anticipo en el pedido general
                
                If Label72 <> "S/Anticipo" Then
                    EntPorcRS(z) = 40
                    EntMontRS(z) = MonEnt
                Else
                    'Si no hay anticipo en el pedido general
                    
                    EntPorcRS(z) = 100
                    EntMontRS(z) = MonEnt
                End If
            End If
                
            MonSaldo = Grid2.TextMatrix(z, 7) - Grid2.TextMatrix(z, 8) - Grid2.TextMatrix(z, 9)   '-Rogelio

            If MonSaldo <> 0 Then
                MonSaldo = Format$(MonSaldo, "##########.##")

                If MonSaldo = Format$(MonSaldo, "##########.") Then
                    MonSaldo = Format$(MonSaldo, "##########")
                End If
            End If
                
            Grid2.TextMatrix(z, 10) = MonSaldo   '-Rogelio
        End If

    Next

End Sub

'Public Sub CalculaImportes()
'    'Procedimiento que recalcula los importes de las razones sociales
'
'    Dim z As Integer
'
'    'ist110510 elimina la matriz
'
'    Erase AntPorcRS
'    Erase EntPorcRS
'    Erase DescPorcRS
'    Erase AntMontRS
'    Erase EntMontRS
'    Erase DescMontRS
'
'    'Consulta para traer la fecha de Anticipo, esta nos sirve para saber si se habilita la opcion & _
'     del anticipo en la pantalla.
'
'    Set mi_recordset = New ADODB.Recordset
'    Call usersesion.Consulta("Execute Consulta411 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
'
'    Set Label72.DataSource = mi_recordset
'    Label72.DataField = "FechaAnticipo"
'    Set Label15.DataSource = mi_recordset
'    Label15.DataField = "SinCosto"
'    Set Label73.DataSource = mi_recordset
'    Label73.DataField = "AdicionalesIVA"
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'    'Obtiene el porcentaje de iva
'
'    Set mi_recordset = New ADODB.Recordset
'    Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
'
'    PorIVA = 0
'
'    If Not mi_recordset.EOF Then
'        PorIVA = mi_recordset.Fields("Porcentaje")
'    End If
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'    ReDim AntPorcRS(NumRazon - 1)
'    ReDim EntPorcRS(NumRazon - 1)
'    ReDim DescPorcRS(NumRazon - 1)
'    ReDim AntMontRS(NumRazon - 1)
'    ReDim EntMontRS(NumRazon - 1)
'    ReDim DescMontRS(NumRazon - 1)
'
'    'Ciclo que recorre todas las razones sociales
'
'    For z = 1 To NumRazon - 1
'
'        If Grid2.TextMatrix(z, 2) <> "" Then
'
'            If Grid2.TextMatrix(z, 0) = 99 Then
'                If Label73 = 1 Then
'
'                    If PorIVA = 0 Then
'                        IVA = 0 'Grid2.TextMatrix(z, 4)
'                    Else
'                        IVA = (PorIVA / 100) * Grid2.TextMatrix(z, 4)
'                    End If
'
'                    If IVA <> 0 Then
'                        IVA = Format$(IVA, "##########.##")
'
'                        If IVA = Format$(IVA, "##########.") Then
'                            IVA = Format$(IVA, "##########")
'                        End If
'                    End If
'
'                Else
'                    IVA = (0) * Grid2.TextMatrix(z, 4)
'
'                    If IVA <> 0 Then
'                        IVA = Format$(IVA, "##########.##")
'
'                        If IVA = Format$(IVA, "##########.") Then
'                            IVA = Format$(IVA, "##########")
'                        End If
'                    End If
'
'                End If
'
'            Else
'
'                If PorIVA = 0 Then
'                    IVA = 0 'Grid2.TextMatrix(z, 4)
'                Else
'                    IVA = (PorIVA / 100) * Grid2.TextMatrix(z, 4)
'                End If
'
'                If IVA <> 0 Then
'                    IVA = Format$(IVA, "##########.##")
'
'                    If IVA = Format$(IVA, "##########.") Then
'                        IVA = Format$(IVA, "##########")
'                    End If
'                End If
'            End If
'
'            Grid2.TextMatrix(z, 5) = IVA
'
'            CostoTotal = Grid2.TextMatrix(z, 4) + IVA 'Grid2.TextMatrix(z, 5)
'
'            If CostoTotal <> 0 Then
'                CostoTotal = Format$(CostoTotal, "##########.##")
'
'                If CostoTotal = Format$(CostoTotal, "##########.") Then
'                    CostoTotal = Format$(CostoTotal, "##########")
'                End If
'            End If
'
'            Grid2.TextMatrix(z, 6) = CostoTotal
'
'            'Si el precio es sin costo
'
'            If Label15 = 1 Then
'                'Si no hay anticipo en el pedido general
'
'                MonAnt = 0 * Grid2.TextMatrix(z, 6)
'
'                If MonAnt <> 0 Then
'                    MonAnt = Format$(MonAnt, "##########.##")
'
'                    If MonAnt = Format$(MonAnt, "##########.") Then
'                        MonAnt = Format$(MonAnt, "##########")
'                    End If
'                End If
'
'            Else
'
'                'Si hay anticipo en el pedido general
'
'                If Label72 <> "S/Anticipo" Then
'                    MonAnt = (50 / 100) * Grid2.TextMatrix(z, 6)
'
'                    If MonAnt <> 0 Then
'                        MonAnt = Format$(MonAnt, "##########.##")
'
'                        If MonAnt = Format$(MonAnt, "##########.") Then
'                            MonAnt = Format$(MonAnt, "##########")
'                        End If
'                    End If
'
'                Else
'                    'Si no hay anticipo en el pedido general
'
'                    MonAnt = 0 * Grid2.TextMatrix(z, 6)
'
'                    If MonAnt <> 0 Then
'                        MonAnt = Format$(MonAnt, "##########.##")
'
'                        If MonAnt = Format$(MonAnt, "##########.") Then
'                            MonAnt = Format$(MonAnt, "##########")
'                        End If
'                    End If
'                End If
'            End If
'
'            Grid2.TextMatrix(z, 7) = MonAnt
'
'            'Si el precio es sin costo
'
'            If Label15 = 1 Then
'                AntPorcRS(z) = 0
'                AntMontRS(z) = MonAnt
'            Else
'
'                'Si hay anticipo en el pedido general
'
'                If Label72 <> "S/Anticipo" Then
'                    AntPorcRS(z) = 50
'                    AntMontRS(z) = MonAnt
'                Else
'                    'Si no hay anticipo en el pedido general
'
'                    AntPorcRS(z) = 0
'                    AntMontRS(z) = MonAnt
'                End If
'            End If
'
'            'Si el precio es sin costo
'
'            If Label15 = 1 Then
'                'Si no hay anticipo en el pedido general
'
'                MonEnt = 0
'
'                If MonEnt <> 0 Then
'                    MonEnt = Format$(MonEnt, "##########.##")
'
'                    If MonEnt = Format$(MonEnt, "##########.") Then
'                        MonEnt = Format$(MonEnt, "##########")
'                    End If
'                End If
'
'            Else
'
'                'Si hay anticipo en el pedido general
'
'                If Label72 <> "S/Anticipo" Then
'                    MonEnt = (40 / 100) * Grid2.TextMatrix(z, 6)
'
'                    If MonEnt <> 0 Then
'                        MonEnt = Format$(MonEnt, "##########.##")
'
'                        If MonEnt = Format$(MonEnt, "##########.") Then
'                            MonEnt = Format$(MonEnt, "##########")
'                        End If
'                    End If
'
'                Else
'                    'Si no hay anticipo en el pedido general
'
'                    MonEnt = (100 / 100) * Grid2.TextMatrix(z, 6)
'
'                    If MonEnt <> 0 Then
'                        MonEnt = Format$(MonEnt, "##########.##")
'
'                        If MonEnt = Format$(MonEnt, "##########.") Then
'                            MonEnt = Format$(MonEnt, "##########")
'                        End If
'                    End If
'                End If
'            End If
'
'            Grid2.TextMatrix(z, 8) = MonEnt
'
'            'Si el precio es sin costo
'
'            If Label15 = 1 Then
'                EntPorcRS(z) = 0
'                EntMontRS(z) = MonEnt
'            Else
'
'                'Si hay anticipo en el pedido general
'
'                If Label72 <> "S/Anticipo" Then
'                    EntPorcRS(z) = 40
'                    EntMontRS(z) = MonEnt
'                Else
'                    'Si no hay anticipo en el pedido general
'
'                    EntPorcRS(z) = 100
'                    EntMontRS(z) = MonEnt
'                End If
'            End If
'
'            MonSaldo = Grid2.TextMatrix(z, 6) - Grid2.TextMatrix(z, 7) - Grid2.TextMatrix(z, 8)
'
'            If MonSaldo <> 0 Then
'                MonSaldo = Format$(MonSaldo, "##########.##")
'
'                If MonSaldo = Format$(MonSaldo, "##########.") Then
'                    MonSaldo = Format$(MonSaldo, "##########")
'                End If
'            End If
'
'            Grid2.TextMatrix(z, 9) = MonSaldo
'        End If
'
'    Next
'
'End Sub

Private Sub cmdGuardar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
    
            If Text1.Text = "" Then
                MsgBox "Verifique que ha ingresado el No. de Pedido y que haya datos relacionados", vbExclamation, "Aviso"
                Text1.SetFocus
            Else

                '----Empieza a guardar las cantidades de cada prenda por consecutivo----
            
                'Consulta que trae todas las R. Sociales existentes
            
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta412 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
                Set Label33.DataSource = mi_recordset
                Label33.DataField = "NoRazonSocial"
                Label33 = Label33
            
                Dim TXRZ As Integer
            
                'Se almacena el total de registros de la consulta
            
                TXRZ = mi_recordset.RecordCount
            
                'Si el total de registros es diferente de 0
            
                If TXRZ <> 0 Then
            
                    While Not mi_recordset.EOF
                    
                        'Entra al procedimiento
                    
                        ActualizaPedXMod
                        mi_recordset.MoveNext

                    Wend
                
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                Else
                    'Si el total de razones sociales es = 0
                
                    mi_recordset.Close
                    Set mi_recordset = Nothing

                    'Si el total de prendas especiales es > 0
                    If LabTA > 0 Then 'si el pedido tiene adicionales
                        'Entra al procedimiento
                    
                        ActualizaPedXMod
                    End If
                End If
                                
                '----Empieza a guardar en la tabla TPedidosFac----
            
                'Consulta para saber si no se han guardado los datos anteriormente
            
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta413 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
                Set Label7.DataSource = mi_recordset
                Label7.DataField = "NoPedido"
            
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                'Obtiene el valor de campo AdicionalesIVA de la tabla TPedidos
            
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta804 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
            
                Set Label9.DataSource = mi_recordset
                Label9.DataField = "AdicionalesIVA"
            
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                Dim i As Integer

                'Si no se han guardado los datos
            
                If Label7 = "" Then
                    'Ciclo que inserta registros
                
                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> 99 Then
                            '***********************************************************
                            'Agrega un registro en la tabla TPedidosFac
                        
                            Set mi_comando = New ADODB.Command
                    
                            Query = "Execute Agregar126 "
                            Query = Query & "'" & Text1.Text & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 4) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 9) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 10) & ","
                            Query = Query & "" & AntPorcRS(i) & ","
                            Query = Query & "" & EntPorcRS(i) & ","
                            Query = Query & "" & DescPorcRS(i) & ","
                            Query = Query & "" & AntMontRS(i) & ","
                            Query = Query & "" & EntMontRS(i) & ","
                            Query = Query & "" & DescMontRS(i) & ","
                            Query = Query & "" & Impuesto1Id & ""
                        
                            registro = 0
                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                            '***********************************************************
                     
                            'Si la R. Social es la No. 99
                        ElseIf Grid2.TextMatrix(i, 0) = 99 Then
                    
                            '***********************************************************
                            'Agrega un registro en la tabla TPedidosFac pero pone en cero el id del impuesto
                        
                            Set mi_comando = New ADODB.Command
                    
                            Query = "Execute Agregar126 "
                            Query = Query & "'" & Text1.Text & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 4) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 9) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 10) & ","
                            Query = Query & "" & AntPorcRS(i) & ","
                            Query = Query & "" & EntPorcRS(i) & ","
                            Query = Query & "" & DescPorcRS(i) & ","
                            Query = Query & "" & AntMontRS(i) & ","
                            Query = Query & "" & EntMontRS(i) & ","
                            Query = Query & "" & DescMontRS(i) & ","

                            'Query = Query & "0"
                            If Label9 = "0" Then
                                Query = Query & "0"
                            Else
                                Query = Query & "" & Impuesto1Id & ""
                            End If
                        
                            registro = 0
                            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                            '***********************************************************
                        End If

                    Next

                Else
                    'Si los datos ya han sido guardados
                
                    'Ciclo para actualizar registros
                
                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> 99 Then
                            '***********************************************************
                            'actualza las razones sociales de la tabla TPedidosFac
                        
                            Set mi_comando = New ADODB.Command
                        
                            Query = "Execute Actualizar167 "
                            Query = Query & "'" & Text1.Text & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 4) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 9) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 10) & ","
                            Query = Query & "" & AntPorcRS(i) & ","
                            Query = Query & "" & EntPorcRS(i) & ","
                            Query = Query & "" & DescPorcRS(i) & ","
                            Query = Query & "" & AntMontRS(i) & ","
                            Query = Query & "" & EntMontRS(i) & ","
                            Query = Query & "" & DescMontRS(i) & ","
                            Query = Query & "" & Impuesto1Id & ""
                        
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                            '***********************************************************
                        
                            'Si la R. Social es la No. 99
                        ElseIf Grid2.TextMatrix(i, 0) = 99 Then
                    
                            '***********************************************************
                            'actualza las razones sociales de la tabla TPedidosFac pero pone en cero el id del impuesto
                    
                            Set mi_comando = New ADODB.Command
                    
                            Query = "Execute Actualizar167 "
                            Query = Query & "'" & Text1.Text & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 3) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 4) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 9) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 10) & ","
                            Query = Query & "" & AntPorcRS(i) & ","
                            Query = Query & "" & EntPorcRS(i) & ","
                            Query = Query & "" & DescPorcRS(i) & ","
                            Query = Query & "" & AntMontRS(i) & ","
                            Query = Query & "" & EntMontRS(i) & ","
                            Query = Query & "" & DescMontRS(i) & ","

                            'Query = Query & "0"
                            If Label9 = "0" Then
                                Query = Query & "0"
                            Else
                                Query = Query & "" & Impuesto1Id & ""
                            End If
                        
                            registro = 0
                            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                            '***********************************************************
                        
                        End If

                    Next

                End If
            
                If registro > 0 Then
                    MsgBox "El registro ha sido almacenado", vbInformation + vbOKOnly
                    Text1.Text = ""
                    CmdBuscar.Caption = "Buscar"
'                    CmdBuscar.Picture = Picture2.Picture
                    CmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Text = ""
                    Check1.value = 0
                    Check2.value = 0
                    Check3.value = 0
                    Check4.value = 0
                    Text2.Text = ""
                    Text3 = ""
                    Text4 = ""
                    Text5 = ""
                    Text6 = ""
                    Text7 = ""
                    Check1.Enabled = False
                    Check2.Enabled = False
                    Check3.Enabled = False
                    Check4.Enabled = False

                    'ist110510 elimina la matriz
                
                    Erase AntPorcRS
                    Erase EntPorcRS
                    Erase DescPorcRS
                    Erase AntMontRS
                    Erase EntMontRS
                    Erase DescMontRS

                    Text2.Enabled = False
                    Text3.Enabled = False
                    Text4.Enabled = False
                    Text5.Enabled = False
                    Text6.Enabled = False
                    Text7.Enabled = False
                    Text1.Locked = False
                    CmdGuardar.Enabled = False
                    CmdEliminar.Enabled = False
                    CmdCerrar.Enabled = True
                    Text1.SetFocus
                
                    With Grid2
                        .Rows = 2
                        .Clear
                        .TextMatrix(0, 0) = "Razón Social"
                        .ColWidth(0) = 1500
                        .TextMatrix(0, 1) = "Nombre Razón Social"
                        .ColWidth(1) = 4000
                        .TextMatrix(0, 2) = "No. Prendas"
                        .ColWidth(2) = 1000
                        .TextMatrix(0, 3) = Space(5) & "Subtotal1"
                        .ColWidth(3) = 1300
                        .TextMatrix(0, 4) = "Desc/Cargo"
                        .ColWidth(4) = 1000
                        .TextMatrix(0, 5) = Space(5) & "Subtotal2"
                        .ColWidth(5) = 1300
                        .TextMatrix(0, 6) = Space(6) & "IVA"
                        .ColWidth(6) = 1000
                        .TextMatrix(0, 7) = Space(5) & "Total Pedido"
                        .ColWidth(7) = 1500
                        .TextMatrix(0, 8) = Space(5) & "Anticipo"
                        .ColWidth(8) = 1238
                        .TextMatrix(0, 9) = Space(1) & "En la Entrega"
                        .ColWidth(9) = 1238
                        .TextMatrix(0, 10) = Space(3) & "En el Saldo"
                        .ColWidth(10) = 1238
                        .ColAlignment(0) = flexAlignCenterCenter
                        .ColAlignment(1) = flexAlignCenterCenter
                        .ColAlignment(2) = flexAlignCenterCenter
                        .ColAlignment(3) = flexAlignGeneral
                        .ColAlignment(4) = flexAlignGeneral
                        .ColAlignment(5) = flexAlignGeneral
                        .ColAlignment(6) = flexAlignGeneral
                        .ColAlignment(7) = flexAlignGeneral
                        .ColAlignment(8) = flexAlignGeneral
                        .ColAlignment(9) = flexAlignGeneral
                        .ColAlignment(10) = flexAlignGeneral
                        .Enabled = False
                    End With

                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Public Sub ActualizaPedXMod()
    'Procedimiento que actualiza la tabla de PedXMod, con los totales de prenda de cada R. Social

    'Consulta para traer los consecutivos del pedido
    
    Set rs = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta414 '" & Text1.Text & "'", mi_conexion, rs, False, False)
    
    Set Label32.DataSource = rs
    Label32.DataField = "Consec"
    Label32 = Label32
    
    Dim p As Integer

    p = 1
    registros = rs.RecordCount
    
    'Aparece la Pantalla de Proceso
    
    FProceso.Visible = True
    FProceso.ZOrder
    Set_Barra
    
    'Cambia el titulo del procedimiento de guardado
    
    If Label33 = "" Then
        LabRZ.Caption = "¡Guardando el total de prendas Adicionales!"
    Else
        LabRZ.Caption = "¡Guardando los totales  de la Razón Social " & Label33 & "!"
    End If
    
    While Not rs.EOF

        Dim rst  As ADODB.Recordset

        Dim SUMN As Integer

        Dim suma As Integer
        
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado

        If p <= registros Then
            DibujaBarra (p / registros)
        End If
        
        'Si no hay razones sociales que no sean la 99
        
        If Label33 = "" Then
            'Consulta que trae las cantidades normales y especiales del pedido
            
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta415 '" & Text1.Text & "'," & Label32, mi_conexion, rst, False, False)
            
            Set Label37.DataSource = rst
            Label37.DataField = "CanEsp"
            
            If Label37 = "" Then
                suma = 0
            Else
                suma = Label37
            End If
            
            rst.Close
            Set rst = Nothing
            
            'Actualiza el campo SumaEsp de TPedXMod
            
            Set mi_comando = New ADODB.Command
            Query = "Execute Actualizar72 "
            Query = Query & "'" & Text1.Text & "',"
            Query = Query & "" & Label32 & ","
            Query = Query & "" & suma & ""
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
        Else
            'Si las razones sociales son <> de la 99
            'Consulta que trae las cantidades de prendas normales y especiales del pedido
            
            Set rst = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta416 '" & Text1.Text & "'," & Label33 & "," & Label32, mi_conexion, rst, False, False)
            
            Set Label34.DataSource = rst
            Label34.DataField = "CanPren"
            
            If Label34 = "" Then
                SUMN = 0
            Else
                SUMN = Label34
            End If
            
            rst.Close
            Set rst = Nothing
            
            'si hay prendas especiales y son > 0
            
            If LabTA <> 0 Then 'si el pedido tiene adicionales
                Set rst = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta417 '" & Text1.Text & "'," & Label32, mi_conexion, rst, False, False)
                
                Set Label66.DataSource = rst
                Label66.DataField = "CanEsp"
                
                If Label66 = "" Then
                    suma = 0
                Else
                    suma = Label66
                End If
                
                rst.Close
                Set rst = Nothing
            End If
          
            '***********************************************************************************
            'ist120510
            Set mi_comando = New ADODB.Command
            
            Query = "Execute Actualizar166 "
            Query = Query & "" & Label33 & ","
            Query = Query & "'" & Text1.Text & "',"
            Query = Query & "" & Label32 & ","
            Query = Query & "" & SUMN & ","
            Query = Query & "" & suma & ""
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            '***********************************************************************************

        End If
        
        rs.MoveNext
        p = p + 1

    Wend
    
    FProceso.Visible = False
    
    rs.Close
    Set rs = Nothing
End Sub

Private Sub cmdEliminar_Click()

    If Not CierreProd(Text1.Text, mi_conexion, mi_recordset, Error) Then 'Valida si el pedido ha sido cerrado por producción
        If Not CierreExp(Text1.Text, mi_conexion, mi_recordset, Error) Or oUsuario.EditarPedCerradoPorExp Then 'Valida si el pedido ha sido cerrado por el departamento de expedientes
        
            If Text1.Text = "" Then
                MsgBox "Verifique que exista el No. de Pedido y que contenga datos", vbExclamation, "Aviso"
            Else
                NoPedido = Text1.Text

                If MsgBox("¿Esta seguro que desea eliminar los totales de cada razon social?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                
                    'Pone en ceros todos los campos SumaRazon de la tabla TPedXMod
                
                    Set mi_comando = New ADODB.Command
                    Query = "Execute Actualizar78 "
                    Query = Query & "'" & Text1.Text & "'"
                
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                    'Elimina el pedido de la tabla TPedidosFac
                
                    Query = "Execute Eliminar39 '" & Text1 & "'"
                    Set mi_comando = New ADODB.Command
                    registro = 0
                    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)

                    'Se cambian las propiedades de los controles
                
                    Text1.Text = ""
                    CmdBuscar.Caption = "Buscar"
                    'CmdBuscar.Picture = Picture2.Picture
                    CmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Text = ""
                    Check1.value = 0
                    Check2.value = 0
                    Check3.value = 0
                    Check4.value = 0
                    Text2 = ""
                    Text3 = ""
                    Text4 = ""
                    Text5 = ""
                    Text6 = ""
                    Text7 = ""
                    Check1.Enabled = False
                    Check2.Enabled = False
                    Check3.Enabled = False
                    Check4.Enabled = False
                
                    'ist110510 elimina la matriz
                
                    Erase AntPorcRS
                    Erase EntPorcRS
                    Erase DescPorcRS
                    Erase AntMontRS
                    Erase EntMontRS
                    Erase DescMontRS

                    Text2.Enabled = False
                    Text3.Enabled = False
                    Text4.Enabled = False
                    Text5.Enabled = False
                    Text6.Enabled = False
                    Text7.Enabled = False
                    Text1.Locked = False
                    CmdGuardar.Enabled = False
                    CmdEliminar.Enabled = False
                    CmdCerrar.Enabled = True
                    Text1.SetFocus
                
                    With Grid2
                        .Clear
                        .Rows = 2
                        .TextMatrix(0, 0) = "Razón Social"
                        .ColWidth(0) = 1500
                        .TextMatrix(0, 1) = "Nombre Razón Social"
                        .ColWidth(1) = 4000
                        .TextMatrix(0, 2) = "No. Prendas"
                        .ColWidth(2) = 1000
                        .TextMatrix(0, 3) = Space(5) & "Subtotal1"
                        .ColWidth(3) = 1300
                        .TextMatrix(0, 4) = "Desc/Cargo"
                        .ColWidth(4) = 1000
                        .TextMatrix(0, 5) = Space(5) & "Subtotal2"
                        .ColWidth(5) = 1300
                        .TextMatrix(0, 6) = Space(6) & "IVA"
                        .ColWidth(6) = 1000
                        .TextMatrix(0, 7) = Space(5) & "Total Pedido"
                        .ColWidth(7) = 1500
                        .TextMatrix(0, 8) = Space(5) & "Anticipo"
                        .ColWidth(8) = 1238
                        .TextMatrix(0, 9) = Space(1) & "En la Entrega"
                        .ColWidth(9) = 1238
                        .TextMatrix(0, 10) = Space(3) & "En el Saldo"
                        .ColWidth(10) = 1238
                        .ColAlignment(0) = flexAlignCenterCenter
                        .ColAlignment(1) = flexAlignCenterCenter
                        .ColAlignment(2) = flexAlignCenterCenter
                        .ColAlignment(3) = flexAlignGeneral
                        .ColAlignment(4) = flexAlignGeneral
                        .ColAlignment(5) = flexAlignGeneral
                        .ColAlignment(6) = flexAlignGeneral
                        .ColAlignment(7) = flexAlignGeneral
                        .ColAlignment(8) = flexAlignGeneral
                        .ColAlignment(9) = flexAlignGeneral
                        .ColAlignment(10) = flexAlignGeneral
                        .Enabled = False
                    End With

                End If
            End If

        Else
            MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de EXPEDIENTES !", vbCritical, "Acceso Denegado"
            Text1.Text = ""
            Text1.SetFocus
        End If

    Else
        MsgBox "No tiene permisos para poder accesar a este pedido. " & vbCrLf & "          ¡ El Pedido fue cerrado por el departamento de PRODUCCIÓN !", vbCritical, "Acceso Denegado"
        Text1.Text = ""
        Text1.SetFocus
    End If

End Sub

Private Sub cmdCerrar_Click()
    'ist110510 elimina la matriz
    Cancelar
    Erase AntPorcRS
    Erase EntPorcRS
    Erase DescPorcRS
    Erase AntMontRS
    Erase EntMontRS
    Erase DescMontRS

    
    
    'Cierra la conexion de la bd y la ventana
    
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Check1_Click()

    'Definimos sus caracteristicas
 
    If Check1.value = Checked Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta418 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label53.DataSource = mi_recordset
        Label53.DataField = "FechaAnticipo"
        Set Label16.DataSource = mi_recordset
        Label16.DataField = "SinCosto"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Label16 = 1 Then
            MsgBox "No se puede realizar ningún cálculo," & vbCrLf & "ya que el pedido no tiene Costo", vbInformation, "Uniformes ALtima"
            Check1.value = 0
            Check1.SetFocus
        Else

            If Label53 <> "S/Anticipo" Then
        
                Text2.Enabled = True
                Text3.Enabled = True
                
                If Check2.Enabled = True Then
                    activo = 1
                    Check2.Enabled = False
                    Check2.value = 0
                    Text4.Enabled = False
                    Text5.Enabled = False
                Else
                    activo = 0
                End If

            Else
                Text2.Enabled = False
                Text3.Enabled = True
                
                If Check2.Enabled = True Then
                    activo = 1
                    Check2.Enabled = False
                    Check2.value = 0
                    Text4.Text = 0
                    Text5.Text = 0
                    Text4.Enabled = False
                    Text5.Enabled = False
                Else
                    activo = 0
                End If
            End If
        End If

    Else
        Text2.Enabled = False
        Text3.Enabled = False
        Text2.Text = 0
        Text3.Text = 0
        Text4.Text = 0
        Text5.Text = 0
        
        If activo = 1 Then
            Check2.Enabled = True
            Check2.value = 0
        End If
        
    End If

End Sub

Private Sub Check2_Click()
    'Definimos sus caracteristicas
 
    If Check2.value = Checked Then
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta419 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label53.DataSource = mi_recordset
        Label53.DataField = "FechaAnticipo"
        Set Label16.DataSource = mi_recordset
        Label16.DataField = "SinCosto"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Label16 = 1 Then
            MsgBox "No se puede realizar ningún cálculo," & vbCrLf & "ya que el pedido no tiene Costo", vbInformation, "Uniformes ALtima"
            Check2.value = 0
            Check2.SetFocus
        Else

            If Label53 <> "S/Anticipo" Then
                
                Text4.Enabled = True
                Text5.Enabled = True
                
                If Check1.Enabled = True Then
                    activo = 1
                    Check1.Enabled = False
                    Check1.value = 0
                    Text2.Enabled = False
                    Text3.Enabled = False
                Else
                    activo = 0
                End If

            Else
                Text4.Enabled = False
                Text5.Enabled = True
                
                If Check1.Enabled = True Then
                    activo = 1
                    Check1.Enabled = False
                    Check1.value = 0
                    Text2.Text = 0
                    Text3.Text = 0
                    Text2.Enabled = False
                    Text3.Enabled = False
                Else
                    activo = 0
                End If
            End If
        End If

    Else
        Text4.Enabled = False
        Text5.Enabled = False
        Text4.Text = 0
        Text5.Text = 0
        Text2.Text = 0
        Text3.Text = 0
        
        If activo = 1 Then
            Check1.Enabled = True
            Check1.value = 0
        End If
    End If

End Sub

Private Sub Check3_Click()
    'Definimos sus caracteristicas
 
    If Check3.value = Checked Then
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta420 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label16.DataSource = mi_recordset
        Label16.DataField = "SinCosto"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Label16 = 1 Then
            MsgBox "No se puede realizar ningún cálculo," & vbCrLf & "ya que el pedido no tiene Costo", vbInformation, "Uniformes ALtima"
            Check3.value = 0
            Check3.SetFocus
        Else
            
            Text6.Enabled = True
            
            If Check4.Enabled = True Then
                activod = 1
                Check4.Enabled = False
                Check4.value = 0
                Text7.Enabled = False
            Else
                activod = 0
            End If
        End If

    Else
        Text6.Enabled = False
        Text6.Text = 0
        Text7.Text = 0
        
        If activod = 1 Then
            Check4.Enabled = True
            Check4.value = 0
        End If
    End If

End Sub

Private Sub Check4_Click()
    'Definimos sus caracteristicas
 
    If Check4.value = Checked Then
    
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta421 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label16.DataSource = mi_recordset
        Label16.DataField = "SinCosto"
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        If Label16 = 1 Then
            MsgBox "No se puede realizar ningún cálculo," & vbCrLf & "ya que el pedido no tiene Costo", vbInformation, "Uniformes ALtima"
            Check4.value = 0
            Check4.SetFocus
        Else
        
            Text7.Enabled = True
            
            If Check3.Enabled = True Then
                activod = 1
                Check3.Enabled = False
                Check3.value = 0
                Text6.Enabled = False
            Else
                activod = 0
            End If
        End If

    Else
        Text7.Enabled = False
        Text7.Text = 0
        Text6.Text = 0
        
        If activod = 1 Then
            Check3.Enabled = True
            Check3.value = 0
        End If
    End If

End Sub

Private Sub Grid2_DblClick()
    'Procedimiento que restaura los valores originales de cada & _
     razon social, es decir se vuelven a establecer & _
     los valores originales de cada R. Social, Descuento=0, & _
     Anticipo=50, Entrega=40, Saldo=10, es el mismo procedimiento & _
     que el Procedimiento de CalculoInicial
    
    '    If Combo5.Text = "" Then
    '        MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
    '        Combo5.SetFocus
    '        Exit Sub
    '    End If
    
    'Consulta para traer la fecha de Anticipo, & _
     esta nos sirve para saber si se habilita la opcion & _
     del anticipo en la pantalla.
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta411 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label72.DataSource = mi_recordset
    Label72.DataField = "FechaAnticipo"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "SinCosto"
    Set Label73.DataSource = mi_recordset
    Label73.DataField = "AdicionalesIVA"
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Obtiene el porcentaje de iva
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
    PorIVA = 0

    If Not mi_recordset.EOF Then
        PorIVA = mi_recordset.Fields("Porcentaje")
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    '*******************************************************************************************
    'ist130510
    
    'MonDesc = 0 * Grid2.TextMatrix(FilaActual, 2)  -Original
    MonDesc = 0 * Grid2.TextMatrix(FilaActual, 3)
    'Grid2.TextMatrix(FilaActual, 3) = MonDesc    -Original
    Grid2.TextMatrix(FilaActual, 4) = MonDesc
    'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - Grid2.TextMatrix(FilaActual, 3)  -Original
    RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - Grid2.TextMatrix(FilaActual, 4)

    If RSubtotal1 <> 0 Then
        RSubtotal1 = Format$(RSubtotal1, "##########.##")

        If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
            RSubtotal1 = Format$(RSubtotal1, "##########")
        End If
    End If
        
    DescPorcRS(FilaActual) = 0
    DescMontRS(FilaActual) = 0
    Text6.Text = DescPorcRS(FilaActual)
    Text7.Text = DescMontRS(FilaActual)
        
    'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
    Grid2.TextMatrix(FilaActual, 5) = RSubtotal1
        
    If Grid2.TextMatrix(FilaActual, 0) = 99 Then
        If Label73 = 1 Then

            If PorIVA = 0 Then
                Iva = 0
            Else
                'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)   -Original
                Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
            End If
            
            If Iva <> 0 Then
                Iva = Format$(Iva, "##########.##")

                If Iva = Format$(Iva, "##########.") Then
                    Iva = Format$(Iva, "##########")
                End If
            End If

        Else
            'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
            Iva = (0) * Grid2.TextMatrix(FilaActual, 5)

            If Iva <> 0 Then
                Iva = Format$(Iva, "##########.##")

                If Iva = Format$(Iva, "##########.") Then
                    Iva = Format$(Iva, "##########")
                End If
            End If
        End If

    Else

        If PorIVA = 0 Then
            Iva = 0
        Else
            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
        End If
        
        If Iva <> 0 Then
            Iva = Format$(Iva, "##########.##")

            If Iva = Format$(Iva, "##########.") Then
                Iva = Format$(Iva, "##########")
            End If
        End If
        
    End If
        
    'Grid2.TextMatrix(FilaActual, 5) = Iva   -Original
    Grid2.TextMatrix(FilaActual, 6) = Iva
        
    'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
    CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

    If CostoTotal <> 0 Then
        CostoTotal = Format$(CostoTotal, "##########.##")

        If CostoTotal = Format$(CostoTotal, "##########.") Then
            CostoTotal = Format$(CostoTotal, "##########")
        End If
    End If
        
    'Grid2.TextMatrix(FilaActual, 6) = CostoTotal   -Original
    Grid2.TextMatrix(FilaActual, 7) = CostoTotal
        
    'Si el precio es sin costo
    
    If Label15 = 1 Then
        MonAnt = 0

        If MonAnt <> 0 Then
            MonAnt = Format$(MonAnt, "##########.##")

            If MonAnt = Format$(MonAnt, "##########.") Then
                MonAnt = Format$(MonAnt, "##########")
            End If
        End If

    Else

        If Label72 <> "S/Anticipo" Then
            'MonAnt = (50 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
            MonAnt = (50 / 100) * Grid2.TextMatrix(FilaActual, 7)

            If MonAnt <> 0 Then
                MonAnt = Format$(MonAnt, "##########.##")

                If MonAnt = Format$(MonAnt, "##########.") Then
                    MonAnt = Format$(MonAnt, "##########")
                End If
            End If

        Else
            'MonAnt = 0 * Grid2.TextMatrix(FilaActual, 6)  -Original
            MonAnt = 0 * Grid2.TextMatrix(FilaActual, 7)

            If MonAnt <> 0 Then
                MonAnt = Format$(MonAnt, "##########.##")

                If MonAnt = Format$(MonAnt, "##########.") Then
                    MonAnt = Format$(MonAnt, "##########")
                End If
            End If
        End If
    End If
        
    'Grid2.TextMatrix(FilaActual, 7) = MonAnt   -Original
    Grid2.TextMatrix(FilaActual, 8) = MonAnt
        
    'Si el precio es sin costo
    
    If Label15 = 1 Then
        AntPorcRS(FilaActual) = 0
        AntMontRS(FilaActual) = MonAnt
        Text2.Text = AntPorcRS(FilaActual)
        Text4.Text = AntMontRS(FilaActual)
    Else

        If Label72 <> "S/Anticipo" Then
            AntPorcRS(FilaActual) = 50
            AntMontRS(FilaActual) = MonAnt
            Text2.Text = AntPorcRS(FilaActual)
            Text4.Text = AntMontRS(FilaActual)
        Else
            AntPorcRS(FilaActual) = 0
            AntMontRS(FilaActual) = MonAnt
            Text2.Text = AntPorcRS(FilaActual)
            Text4.Text = AntMontRS(FilaActual)
        End If
    End If
        
    If Grid2.TextMatrix(FilaActual, 0) = 99 Then
        If Label72 <> "S/Anticipo" Then
            'MonEnt = (40 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
            MonEnt = (40 / 100) * Grid2.TextMatrix(FilaActual, 7)

            If MonEnt <> 0 Then
                MonEnt = Format$(MonEnt, "##########.##")

                If MonEnt = Format$(MonEnt, "##########.") Then
                    MonEnt = Format$(MonEnt, "##########")
                End If
            End If

        Else
            'MonEnt = (100 / 100) * Grid2.TextMatrix(FilaActual, 6)   -Original
            MonEnt = (100 / 100) * Grid2.TextMatrix(FilaActual, 7)

            If MonEnt <> 0 Then
                MonEnt = Format$(MonEnt, "##########.##")

                If MonEnt = Format$(MonEnt, "##########.") Then
                    MonEnt = Format$(MonEnt, "##########")
                End If
            End If
        End If

    Else

        'Si el precio es sin costo
        
        If Label15 = 1 Then
            MonEnt = 0

            If MonEnt <> 0 Then
                MonEnt = Format$(MonEnt, "##########.##")

                If MonEnt = Format$(MonEnt, "##########.") Then
                    MonEnt = Format$(MonEnt, "##########")
                End If
            End If

        Else

            If Label72 <> "S/Anticipo" Then
                'MonEnt = (40 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
                MonEnt = (40 / 100) * Grid2.TextMatrix(FilaActual, 7)

                If MonEnt <> 0 Then
                    MonEnt = Format$(MonEnt, "##########.##")

                    If MonEnt = Format$(MonEnt, "##########.") Then
                        MonEnt = Format$(MonEnt, "##########")
                    End If
                End If

            Else
                'MonEnt = (100 / 100) * Grid2.TextMatrix(FilaActual, 6)   -Original
                MonEnt = (100 / 100) * Grid2.TextMatrix(FilaActual, 7)

                If MonEnt <> 0 Then
                    MonEnt = Format$(MonEnt, "##########.##")

                    If MonEnt = Format$(MonEnt, "##########.") Then
                        MonEnt = Format$(MonEnt, "##########")
                    End If
                End If
            End If
        End If
    End If
        
    'Grid2.TextMatrix(FilaActual, 8) = MonEnt   -Original
    Grid2.TextMatrix(FilaActual, 9) = MonEnt
        
    'Si el precio es sin costo
    
    If Label15 = 1 Then
        EntPorcRS(FilaActual) = 0
        EntMontRS(FilaActual) = MonEnt
        Text3.Text = EntPorcRS(FilaActual)
        Text5.Text = EntMontRS(FilaActual)
    Else

        If Label72 <> "S/Anticipo" Then
            EntPorcRS(FilaActual) = 40
            EntMontRS(FilaActual) = MonEnt
            Text3.Text = EntPorcRS(FilaActual)
            Text5.Text = EntMontRS(FilaActual)
        Else
            EntPorcRS(FilaActual) = 100
            EntMontRS(FilaActual) = MonEnt
            Text3.Text = EntPorcRS(FilaActual)
            Text5.Text = EntMontRS(FilaActual)
        End If
    End If
        
    'MonSaldo = Grid2.TextMatrix(FilaActual, 6) - Grid2.TextMatrix(FilaActual, 7) - Grid2.TextMatrix(FilaActual, 8)   -Original
    MonSaldo = Grid2.TextMatrix(FilaActual, 7) - Grid2.TextMatrix(FilaActual, 8) - Grid2.TextMatrix(FilaActual, 9)

    If MonSaldo <> 0 Then
        MonSaldo = Format$(MonSaldo, "##########.##")

        If MonSaldo = Format$(MonSaldo, "##########.") Then
            MonSaldo = Format$(MonSaldo, "##########")
        End If
    End If
        
    'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
    Grid2.TextMatrix(FilaActual, 10) = MonSaldo
    
    '*******************************************************************************************

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If
If KeyAscii = 13 Then
cmdBuscar_Click

End If
If KeyAscii = 27 Then
Cancelar

End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text2_Validate(KeepFocus As Boolean)

    If Text2.Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text2.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text2.Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            '            If Combo5.Text = "" Then
            '                MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
            '                Combo5.SetFocus
            '                Exit Sub
            '            End If
        
            'Obtiene el porcentaje de iva
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
            PorIVA = 0

            If Not mi_recordset.EOF Then
                PorIVA = mi_recordset.Fields("Porcentaje")
            End If
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If Text2.Text >= 0 And Text2.Text <= 100 Then

                Dim suma    As Double

                Dim AnT     As Double

                Dim EnT     As Double

                Dim RZTOTAL As Double
                
                If Text2.Text <> 0 Then
                    Text2.Text = Format$(Text2.Text, "###.##")

                    If Text2.Text = Format$(Text2.Text, "###.") Then
                        Text2.Text = Format$(Text2.Text, "###")
                    End If
                End If
                
                If Text2.Text <> 0 Then
                    'Text4.Text = (Text2 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
                    Text4.Text = (Text2 / 100) * Grid2.TextMatrix(FilaActual, 7)

                    If Text4.Text <> 0 Then
                        Text4.Text = Format$(Text4.Text, "##########.##")

                        If Text4.Text = Format$(Text4.Text, "##########.") Then
                            Text4.Text = Format$(Text4.Text, "##########")
                        End If
                    End If

                Else
                    Text4.Text = 0
                End If
                
                AnT = Text4.Text
                EnT = Text5.Text
                suma = AnT + EnT
                'RZTOTAL = Grid2.TextMatrix(FilaActual, 6)  -Original
                RZTOTAL = Grid2.TextMatrix(FilaActual, 7)
                
                If suma > RZTOTAL Then
                    MsgBox "La suma del anticipo y entrega no puede ser mayor al Total del Pedido", vbCritical, "Error de Montos"

                    If Text2 <> "" Then
                        KeepFocus = True
                        Text2.SelStart = 0
                        Text2.SelLength = Len(Text2.Text)
                        'Text2.SetFocus
                    Else
                        Text2.SetFocus
                    End If

                Else

                    If Text2.Text = 100 Then
                        Text3.Text = 0
                    End If
                    
                    'ist120510
                    '****************************************************************************
                    
                    If Text2.Text <> 0 Then
                        'Text4.Text = (Text2 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
                        Text4.Text = (Text2 / 100) * Grid2.TextMatrix(FilaActual, 7)

                        If Text4.Text <> 0 Then
                            Text4.Text = Format$(Text4.Text, "##########.##")

                            If Text4.Text = Format$(Text4.Text, "##########.") Then
                                Text4.Text = Format$(Text4.Text, "##########")
                            End If
                        End If

                    Else
                        Text4.Text = 0
                    End If
                        
                    DescPorcRS(FilaActual) = Text6.Text
                    DescMontRS(FilaActual) = Text7.Text
                        
                    'Grid2.TextMatrix(FilaActual, 3) = Text7.Text  -Original
                    Grid2.TextMatrix(FilaActual, 4) = Text7.Text
                        
                    If Text7.Text < 0 Then
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - (Grid2.TextMatrix(FilaActual, 3) * -1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - (Grid2.TextMatrix(FilaActual, 4) * -1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If

                    Else
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) + (Grid2.TextMatrix(FilaActual, 3) * 1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) + (Grid2.TextMatrix(FilaActual, 4) * 1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If
                    End If
                        
                    'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
                    Grid2.TextMatrix(FilaActual, 5) = RSubtotal1
                        
                    If Grid2.TextMatrix(FilaActual, 0) = 99 Then

                        If Label73 = 1 Then

                            If PorIVA = 0 Then
                                Iva = 0
                            Else
                                'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                                Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                            End If

                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")

                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If

                        Else
                            'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (0) * Grid2.TextMatrix(FilaActual, 5)

                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")

                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If
                        End If

                    Else

                        If PorIVA = 0 Then
                            Iva = 0
                        Else
                            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                        End If
                        
                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If
                    End If
                        
                    'Grid2.TextMatrix(FilaActual, 5) = Iva  -Original
                    Grid2.TextMatrix(FilaActual, 6) = Iva
                        
                    'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
                    CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

                    If CostoTotal <> 0 Then
                        CostoTotal = Format$(CostoTotal, "##########.##")

                        If CostoTotal = Format$(CostoTotal, "##########.") Then
                            CostoTotal = Format$(CostoTotal, "##########")
                        End If
                    End If
                        
                    'Grid2.TextMatrix(FilaActual, 6) = CostoTotal  -Original
                    Grid2.TextMatrix(FilaActual, 7) = CostoTotal
                        
                    MonAnt = Text4.Text

                    If MonAnt <> 0 Then
                        MonAnt = Format$(MonAnt, "##########.##")

                        If MonAnt = Format$(MonAnt, "##########.") Then
                            MonAnt = Format$(MonAnt, "##########")
                        End If
                    End If
                        
                    'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                    Grid2.TextMatrix(FilaActual, 8) = MonAnt
                    AntPorcRS(FilaActual) = Text2.Text
                    AntMontRS(FilaActual) = Text4.Text
                        
                    MonEnt = Text5.Text

                    If MonEnt <> 0 Then
                        MonEnt = Format$(MonEnt, "##########.##")

                        If MonEnt = Format$(MonEnt, "##########.") Then
                            MonEnt = Format$(MonEnt, "##########")
                        End If
                    End If
                        
                    'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                    Grid2.TextMatrix(FilaActual, 9) = MonEnt
                    EntPorcRS(FilaActual) = Text3.Text
                    EntMontRS(FilaActual) = Text5.Text
                        
                    If suma <> 0 Then
                        If CostoTotal <> 0 Then
                            MonSaldo = Format$(CostoTotal, "##########.##") - Format$(suma, "##########.##")

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If

                        Else
                            MonSaldo = CostoTotal - suma

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If
                        End If

                    Else

                        If CostoTotal <> 0 Then
                            MonSaldo = Format$(CostoTotal, "##########.##") - suma

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If

                        Else
                            MonSaldo = CostoTotal - suma

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If
                        End If
                    End If
                        
                    'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                    Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                        
                    '****************************************************************************
                        
                End If

            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text2 <> "" Then
                    KeepFocus = True
                    Text2.SelStart = 0
                    Text2.SelLength = Len(Text2.Text)
                Else
                    Text2.SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text2 <> "" Then
                KeepFocus = True
                Text2.SelStart = 0
                Text2.SelLength = Len(Text2.Text)
            Else
                Text2.SetFocus
            End If
        End If

    Else
        MsgBox "No puedes dejar el campo vacio", vbCritical, "Ingresa alguna cantidad"
        KeepFocus = True
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_Validate(KeepFocus As Boolean)

    If Text3.Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text3.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text3.Text, ".")
        Loop

        cuantos = sCuantos
        
        If cuantos = 1 Or cuantos = 0 Then
            '            If Combo5.Text = "" Then
            '                MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
            '                Combo5.SetFocus
            '                Exit Sub
            '            End If
        
            'Obtiene el porcentaje de iva
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
            PorIVA = 0

            If Not mi_recordset.EOF Then
                PorIVA = mi_recordset.Fields("Porcentaje")
            End If
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If Text3.Text >= 0 And Text3.Text <= 100 Then

                Dim suma    As Double

                Dim AnT     As Double

                Dim EnT     As Double

                Dim RZTOTAL As Double
                
                If Text3.Text <> 0 Then
                    Text3.Text = Format$(Text3.Text, "###.##")

                    If Text3.Text = Format$(Text3.Text, "###.") Then
                        Text3.Text = Format$(Text3.Text, "###")
                    End If
                End If
                
                If Text3.Text <> 0 Then
                    'Text5.Text = (Text3 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
                    Text5.Text = (Text3 / 100) * Grid2.TextMatrix(FilaActual, 7)

                    If Text5.Text <> 0 Then
                        Text5.Text = Format$(Text5.Text, "##########.##")

                        If Text5.Text = Format$(Text5.Text, "##########.") Then
                            Text5.Text = Format$(Text5.Text, "##########")
                        End If
                    End If

                Else
                    Text5.Text = 0
                End If
                
                AnT = Text4.Text
                EnT = Text5.Text
                suma = AnT + EnT
                'RZTOTAL = Grid2.TextMatrix(FilaActual, 6)  -Original
                RZTOTAL = Grid2.TextMatrix(FilaActual, 7)
                
                If suma > RZTOTAL Then
                    MsgBox "La suma del anticipo y entrega no puede ser mayor al Total del Pedido", vbCritical, "Error de Montos"

                    If Text3 <> "" Then
                        KeepFocus = True
                        Text3.SelStart = 0
                        Text3.SelLength = Len(Text3.Text)
                    Else
                        Text3.SetFocus
                    End If

                Else

                    If Text3.Text = 100 Then
                        Text2.Text = 0
                    End If
                    
                    'ist120510
                    '****************************************************************************
                    
                    If Text3.Text <> 0 Then
                        'Text5.Text = (Text3 / 100) * Grid2.TextMatrix(FilaActual, 6)  -Original
                        Text5.Text = (Text3 / 100) * Grid2.TextMatrix(FilaActual, 7)

                        If Text5.Text <> 0 Then
                            Text5.Text = Format$(Text5.Text, "##########.###")

                            If Text5.Text = Format$(Text5.Text, "##########.") Then
                                Text5.Text = Format$(Text5.Text, "##########")
                            End If
                        End If

                    Else
                        Text5.Text = 0
                    End If

                    DescPorcRS(FilaActual) = Text6.Text
                    DescMontRS(FilaActual) = Text7.Text

                    'Grid2.TextMatrix(FilaActual, 3) = Text7.Text  -Original
                    Grid2.TextMatrix(FilaActual, 4) = Text7.Text

                    If Text7.Text < 0 Then
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - (Grid2.TextMatrix(FilaActual, 3) * -1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - (Grid2.TextMatrix(FilaActual, 4) * -1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If

                    Else
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) + (Grid2.TextMatrix(FilaActual, 3) * 1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) + (Grid2.TextMatrix(FilaActual, 4) * 1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
                    Grid2.TextMatrix(FilaActual, 5) = RSubtotal1

                    If Grid2.TextMatrix(FilaActual, 0) = 99 Then
                        If Label73 = 1 Then
                            If PorIVA = 0 Then
                                Iva = 0
                            Else
                                'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                                Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                            End If
                    
                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")

                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If

                        Else
                            'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (0) * Grid2.TextMatrix(FilaActual, 5)

                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")

                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If
                        End If

                    Else

                        If PorIVA = 0 Then
                            Iva = 0
                        Else
                            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                        End If

                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 5) = Iva  -Original
                    Grid2.TextMatrix(FilaActual, 6) = Iva

                    'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
                    CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

                    If CostoTotal <> 0 Then
                        CostoTotal = Format$(CostoTotal, "##########.##")

                        If CostoTotal = Format$(CostoTotal, "##########.") Then
                            CostoTotal = Format$(CostoTotal, "##########")
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 6) = CostoTotal  -Original
                    Grid2.TextMatrix(FilaActual, 7) = CostoTotal

                    MonAnt = Text4.Text

                    If MonAnt <> 0 Then
                        MonAnt = Format$(MonAnt, "##########.##")

                        If MonAnt = Format$(MonAnt, "##########.") Then
                            MonAnt = Format$(MonAnt, "##########")
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                    Grid2.TextMatrix(FilaActual, 8) = MonAnt
                    AntPorcRS(FilaActual) = Text2.Text
                    AntMontRS(FilaActual) = Text4.Text

                    MonEnt = Text5.Text

                    If MonEnt <> 0 Then
                        MonEnt = Format$(MonEnt, "##########.##")

                        If MonEnt = Format$(MonEnt, "##########.") Then
                            MonEnt = Format$(MonEnt, "##########")
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                    Grid2.TextMatrix(FilaActual, 9) = MonEnt
                    EntPorcRS(FilaActual) = Text3.Text
                    EntMontRS(FilaActual) = Text5.Text

                    If suma <> 0 Then
                        If CostoTotal <> 0 Then
                            MonSaldo = Format$(CostoTotal, "##########.##") - Format$(suma, "##########.##")

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If

                        Else
                            MonSaldo = CostoTotal - suma

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If
                        End If

                    Else

                        If CostoTotal <> 0 Then
                            MonSaldo = Format$(CostoTotal, "##########.##") - suma

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If

                        Else
                            MonSaldo = CostoTotal - suma

                            If MonSaldo <> 0 Then
                                MonSaldo = Format$(MonSaldo, "##########.##")

                                If MonSaldo = Format$(MonSaldo, "##########.") Then
                                    MonSaldo = Format$(MonSaldo, "##########")
                                End If
                            End If
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                    Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                    
                    '****************************************************************************
                
                End If

            Else
                MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                If Text3 <> "" Then
                    KeepFocus = True
                    Text3.SelStart = 0
                    Text3.SelLength = Len(Text3.Text)
                Else
                    Text3.SetFocus
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text3 <> "" Then
                KeepFocus = True
                Text3.SelStart = 0
                Text3.SelLength = Len(Text3.Text)
            Else
                Text3.SetFocus
            End If
        End If

    Else
        MsgBox "No puedes dejar el campo vacio", vbCritical, "Ingresa alguna cantidad"
        KeepFocus = True
    End If

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text4_Validate(KeepFocus As Boolean)

    If Text4.Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        
        puntos = InStr(Inicio, Text4.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text4.Text, ".")
        Loop

        cuantos = sCuantos
           
        If cuantos = 1 Or cuantos = 0 Then

            Dim suma         As Double

            Dim AnT          As Double

            Dim EnT          As Double

            Dim RZTOTAL      As Double

            Dim TotalAlto    As Double

            Dim cantidadreal As Double
            
            AnT = Text4.Text
            EnT = Text5.Text
            suma = AnT + EnT

            If suma <> 0 Then
                suma = Format$(suma, "##########.##")

                If suma = Format$(suma, "##########.") Then
                    suma = Format$(suma, "##########")
                End If
            End If
            
            'RZTOTAL = Grid2.TextMatrix(FilaActual, 6)  -Original
            RZTOTAL = Grid2.TextMatrix(FilaActual, 7)

            If RZTOTAL <> 0 Then
                RZTOTAL = Format$(RZTOTAL, "##########.##")

                If RZTOTAL = Format$(RZTOTAL, "##########.") Then
                    RZTOTAL = Format$(RZTOTAL, "##########")
                End If
            End If
            
            TotalAlto = RZTOTAL - suma
            
            If TotalAlto < 0 Then
                MsgBox "La suma del anticipo y entrega no puede ser mayor al Total del Pedido", vbCritical, "Error de Montos"

                If Text4 <> "" Then
                    KeepFocus = True
                    Text4.SelStart = 0
                    Text4.SelLength = Len(Text4.Text)
                Else
                    Text4.SetFocus
                End If

            Else

                '                If Combo5.Text = "" Then
                '                    MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                '                    Combo5.SetFocus
                '                    Exit Sub
                '                End If
        
                'Obtiene el porcentaje de iva
    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
                PorIVA = 0

                If Not mi_recordset.EOF Then
                    PorIVA = mi_recordset.Fields("Porcentaje")
                End If
        
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                'ist120510
                '****************************************************************************
                
                If Text4.Text <> 0 Then
                    'cantidadreal = (Text4 / Grid2.TextMatrix(FilaActual, 6)) * 100  -Original
                    cantidadreal = (Text4 / Grid2.TextMatrix(FilaActual, 7)) * 100
                    cantidadreal = Format$(cantidadreal, "###.##")

                    If cantidadreal = Format$(cantidadreal, "###.") Then
                        Text2.Text = Format$(cantidadreal, "###")
                    Else
                        Text2.Text = cantidadreal
                    End If

                Else
                    Text2.Text = 0
                End If

                DescPorcRS(FilaActual) = Text6.Text
                DescMontRS(FilaActual) = Text7.Text

                'Grid2.TextMatrix(FilaActual, 3) = Text7.Text  -Original
                Grid2.TextMatrix(FilaActual, 4) = Text7.Text

                If Text7.Text < 0 Then
                    'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - (Grid2.TextMatrix(FilaActual, 3) * -1)  -Original
                    RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - (Grid2.TextMatrix(FilaActual, 4) * -1)

                    If RSubtotal1 <> 0 Then
                        RSubtotal1 = Format$(RSubtotal1, "##########.##")

                        If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                            RSubtotal1 = Format$(RSubtotal1, "##########")
                        End If
                    End If

                Else
                    'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) + (Grid2.TextMatrix(FilaActual, 3) * 1)  -Original
                    RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) + (Grid2.TextMatrix(FilaActual, 4) * 1)

                    If RSubtotal1 <> 0 Then
                        RSubtotal1 = Format$(RSubtotal1, "##########.##")

                        If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                            RSubtotal1 = Format$(RSubtotal1, "##########")
                        End If
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
                Grid2.TextMatrix(FilaActual, 5) = RSubtotal1

                If Grid2.TextMatrix(FilaActual, 0) = 99 Then

                    If Label73 = 1 Then

                        If PorIVA = 0 Then
                            Iva = 0
                        Else
                            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                        End If
                
                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If

                    Else
                        'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
                        Iva = (0) * Grid2.TextMatrix(FilaActual, 5)

                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If
                    End If

                Else

                    If PorIVA = 0 Then
                        Iva = 0
                    Else
                        'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                        Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                    End If

                    If Iva <> 0 Then
                        Iva = Format$(Iva, "##########.##")

                        If Iva = Format$(Iva, "##########.") Then
                            Iva = Format$(Iva, "##########")
                        End If
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 5) = Iva  -Original
                Grid2.TextMatrix(FilaActual, 6) = Iva

                'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
                CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

                If CostoTotal <> 0 Then
                    CostoTotal = Format$(CostoTotal, "##########.##")

                    If CostoTotal = Format$(CostoTotal, "##########.") Then
                        CostoTotal = Format$(CostoTotal, "##########")
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 6) = CostoTotal  -Original
                Grid2.TextMatrix(FilaActual, 7) = CostoTotal

                MonAnt = Text4.Text

                'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                Grid2.TextMatrix(FilaActual, 8) = MonAnt
                AntPorcRS(FilaActual) = Text2.Text
                AntMontRS(FilaActual) = Text4.Text

                MonEnt = Text5.Text

                'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                Grid2.TextMatrix(FilaActual, 9) = MonEnt
                EntPorcRS(FilaActual) = Text3.Text
                EntMontRS(FilaActual) = Text5.Text

                If suma <> 0 Then
                    If CostoTotal <> 0 Then
                        MonSaldo = Format$(CostoTotal, "##########.##") - Format$(suma, "##########.##")
                    Else
                        MonSaldo = CostoTotal - suma
                    End If

                Else

                    If CostoTotal <> 0 Then
                        MonSaldo = Format$(CostoTotal, "##########.##") - suma
                    Else
                        MonSaldo = CostoTotal - suma
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                    
                '****************************************************************************
            
            End If

        Else
            MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text4 <> "" Then
                KeepFocus = True
                Text4.SelStart = 0
                Text4.SelLength = Len(Text4.Text)
            Else
                Text4.SetFocus
            End If
        End If

    Else
        MsgBox "No puedes dejar el campo vacio", vbCritical, "Ingresa alguna cantidad"
        KeepFocus = True
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text5_Validate(KeepFocus As Boolean)

    If Text5.Text <> "" Then

        Dim puntos    As Double

        Dim cuantos   As Double

        Dim sCuantos  As Double

        Dim Inicio    As Integer

        Dim canintro  As Double

        Dim Subdesglo As Double
        
        canintro = 0
        Subdesglo = 0
        sCuantos = 0
        Inicio = 1
        puntos = InStr(Inicio, Text5.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text5.Text, ".")
        Loop

        cuantos = sCuantos
   
        If cuantos = 1 Or cuantos = 0 Then

            Dim suma         As Double

            Dim AnT          As Double

            Dim EnT          As Double

            Dim RZTOTAL      As Double

            Dim TotalAlto    As Double

            Dim cantidadreal As Double
            
            AnT = Text4.Text
            EnT = Text5.Text
            suma = AnT + EnT

            If suma <> 0 Then
                suma = Format$(suma, "##########.##")

                If suma = Format$(suma, "##########.") Then
                    suma = Format$(suma, "##########")
                End If
            End If
            
            'RZTOTAL = Grid2.TextMatrix(FilaActual, 6)  -Original
            RZTOTAL = Grid2.TextMatrix(FilaActual, 7)

            If RZTOTAL <> 0 Then
                RZTOTAL = Format$(RZTOTAL, "##########.##")

                If RZTOTAL = Format$(RZTOTAL, "##########.") Then
                    RZTOTAL = Format$(RZTOTAL, "##########")
                End If
            End If
            
            TotalAlto = RZTOTAL - suma
            
            If TotalAlto < 0 Then
                MsgBox "La suma del anticipo y entrega no puede ser mayor al Total del Pedido", vbCritical, "Error de Montos"

                If Text5 <> "" Then
                    KeepFocus = True
                    Text5.SelStart = 0
                    Text5.SelLength = Len(Text5.Text)
                Else
                    Text5.SetFocus
                End If

            Else

                '                If Combo5.Text = "" Then
                '                    MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                '                    Combo5.SetFocus
                '                    Exit Sub
                '                End If
        
                'Obtiene el porcentaje de iva
    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
                PorIVA = 0

                If Not mi_recordset.EOF Then
                    PorIVA = mi_recordset.Fields("Porcentaje")
                End If
        
                mi_recordset.Close
                Set mi_recordset = Nothing
            
                'ist120510
                '****************************************************************************
                    
                If Text5.Text <> 0 Then
                    'cantidadreal = (Text5 / Grid2.TextMatrix(FilaActual, 6)) * 100  -Original
                    cantidadreal = (Text5 / Grid2.TextMatrix(FilaActual, 7)) * 100
                    cantidadreal = Format$(cantidadreal, "###.##")

                    If cantidadreal = Format$(cantidadreal, "###.") Then
                        Text3.Text = Format$(cantidadreal, "###")
                    Else
                        Text3.Text = cantidadreal
                    End If

                Else
                    Text3.Text = 0
                End If

                DescPorcRS(FilaActual) = Text6.Text
                DescMontRS(FilaActual) = Text7.Text

                'Grid2.TextMatrix(FilaActual, 3) = Text7.Text  -Original
                Grid2.TextMatrix(FilaActual, 4) = Text7.Text

                If Text7.Text < 0 Then
                    'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - (Grid2.TextMatrix(FilaActual, 3) * -1)  -Original
                    RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - (Grid2.TextMatrix(FilaActual, 4) * -1)

                    If RSubtotal1 <> 0 Then
                        RSubtotal1 = Format$(RSubtotal1, "##########.##")

                        If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                            RSubtotal1 = Format$(RSubtotal1, "##########")
                        End If
                    End If

                Else
                    'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) + (Grid2.TextMatrix(FilaActual, 3) * 1)  -Original
                    RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) + (Grid2.TextMatrix(FilaActual, 4) * 1)

                    If RSubtotal1 <> 0 Then
                        RSubtotal1 = Format$(RSubtotal1, "##########.##")

                        If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                            RSubtotal1 = Format$(RSubtotal1, "##########")
                        End If
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
                Grid2.TextMatrix(FilaActual, 5) = RSubtotal1

                If Grid2.TextMatrix(FilaActual, 0) = 99 Then
                    If Label73 = 1 Then

                        If PorIVA = 0 Then
                            Iva = 0
                        Else
                            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                        End If
                
                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If

                    Else
                        'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
                        Iva = (0) * Grid2.TextMatrix(FilaActual, 5)

                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If
                    End If

                Else

                    If PorIVA = 0 Then
                        Iva = 0
                    Else
                        'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                        Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                    End If

                    If Iva <> 0 Then
                        Iva = Format$(Iva, "##########.##")

                        If Iva = Format$(Iva, "##########.") Then
                            Iva = Format$(Iva, "##########")
                        End If
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 5) = Iva  -Original
                Grid2.TextMatrix(FilaActual, 6) = Iva

                'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
                CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

                If CostoTotal <> 0 Then
                    CostoTotal = Format$(CostoTotal, "##########.##")

                    If CostoTotal = Format$(CostoTotal, "##########.") Then
                        CostoTotal = Format$(CostoTotal, "##########")
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 6) = CostoTotal  -Original
                Grid2.TextMatrix(FilaActual, 7) = CostoTotal

                MonAnt = Text4.Text

                If Grid2.TextMatrix(FilaActual, 0) = 99 Then
                    If MonAnt <> 0 Then
                        MonAnt = Format$(MonAnt, "##########.##")

                        If MonAnt = Format$(MonAnt, "##########.") Then
                            MonAnt = Format$(MonAnt, "##########")
                        End If
                    End If

                Else
                
                End If
                    
                'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                Grid2.TextMatrix(FilaActual, 8) = MonAnt
                AntPorcRS(FilaActual) = Text2.Text
                AntMontRS(FilaActual) = Text4.Text

                MonEnt = Text5.Text

                If Grid2.TextMatrix(FilaActual, 0) = 99 Then
                    If MonEnt <> 0 Then
                        MonEnt = Format$(MonEnt, "##########.##")

                        If MonEnt = Format$(MonEnt, "##########.") Then
                            MonEnt = Format$(MonEnt, "##########")
                        End If
                    End If
                     
                Else
                
                End If

                'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                Grid2.TextMatrix(FilaActual, 9) = MonEnt
                EntPorcRS(FilaActual) = Text3.Text
                EntMontRS(FilaActual) = Text5.Text

                If suma <> 0 Then
                    If CostoTotal <> 0 Then
                        MonSaldo = Format$(CostoTotal, "##########.##") - Format$(suma, "##########.##")
                    Else
                        MonSaldo = CostoTotal - suma
                    End If

                Else

                    If CostoTotal <> 0 Then
                        MonSaldo = Format$(CostoTotal, "##########.##") - suma
                    Else
                        MonSaldo = CostoTotal - suma
                    End If
                End If

                'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                    
                '****************************************************************************
                    
            End If

        Else
            MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text5 <> "" Then
                KeepFocus = True
                Text5.SelStart = 0
                Text5.SelLength = Len(Text5.Text)
            Else
                Text5.SetFocus
            End If
        End If

    Else
        MsgBox "No puedes dejar el campo vacio", vbCritical, "Ingresa alguna cantidad"
        KeepFocus = True
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 45 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text6_Validate(KeepFocus As Boolean)

    If Text6.Text <> "" Then

        Dim cantidad  As Double

        Dim puntos    As Double

        Dim cuantos   As Double

        Dim sCuantos  As Double

        Dim Inicio    As Integer

        Dim canintro  As Double

        Dim Subdesglo As Double

        Dim TotPorc   As Double
        
        canintro = 0
        Subdesglo = 0
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text6.Text, "-")
        puntos = InStr(Inicio, Text6.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text6.Text, ".")
        Loop

        cuantos = sCuantos
        
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text6 <> "" Then
                KeepFocus = True
                Text6.SelStart = 0
                Text6.SelLength = Len(Text6.Text)
            Else
                Text6.SetFocus

                Exit Sub

            End If
        End If
        
        If cuantos = 1 Or cuantos = 0 Then
            
            If cantidad <> 0 Then
            Else
                TotPorc = 100 + Text6.Text
            
                If TotPorc >= 0 Then
                    '                    If Combo5.Text = "" Then
                    '                        MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                    '                        Combo5.SetFocus
                    '                        Exit Sub
                    '                    End If
        
                    'Obtiene el porcentaje de iva
    
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
                    PorIVA = 0

                    If Not mi_recordset.EOF Then
                        PorIVA = mi_recordset.Fields("Porcentaje")
                    End If
        
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    If Text6.Text <> 0 Then
                    
                        Text6.Text = Format$(Text6.Text, "###.##")

                        If Text6.Text = Format$(Text6.Text, "###.") Then
                            Text6.Text = Format$(Text6.Text, "###")
                        End If

                    End If
                    
                    Dim suma    As Double

                    Dim AnT     As Double

                    Dim EnT     As Double

                    Dim RZTOTAL As Double
                    
                    'ist120510
                    '****************************************************************************
                    
                    If Text6.Text <> 0 Then
                        'Text7.Text = (Text6 / 100) * Grid2.TextMatrix(FilaActual, 2)  -Original
                        Text7.Text = (Text6 / 100) * Grid2.TextMatrix(FilaActual, 3)  '-Rogelio

                        If Text7 <> 0 Then
                            Text7.Text = Format$(Text7.Text, "##########.##")

                            If Text7.Text = Format$(Text7.Text, "##########.") Then
                                Text7.Text = Format$(Text7.Text, "##########")
                            End If
                        End If

                    Else
                        Text7.Text = 0
                    End If
                    
                    DescPorcRS(FilaActual) = Text6.Text
                    DescMontRS(FilaActual) = Text7.Text
                    
                    'Grid2.TextMatrix(FilaActual, 3) = Text7.Text   -Original
                    Grid2.TextMatrix(FilaActual, 4) = Text7.Text   '-Rogelio
                    
                    If Text7.Text < 0 Then
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - (Grid2.TextMatrix(FilaActual, 3) * -1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - (Grid2.TextMatrix(FilaActual, 4) * -1)  '-Rogelio

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If

                    Else
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) + (Grid2.TextMatrix(FilaActual, 3) * 1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) + (Grid2.TextMatrix(FilaActual, 4) * 1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If
                    End If
                    
                    'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
                    Grid2.TextMatrix(FilaActual, 5) = RSubtotal1
                    
                    If Grid2.TextMatrix(FilaActual, 0) = 99 Then
                        If Label73 = 1 Then
                            If PorIVA = 0 Then
                                Iva = 0
                            Else
                                'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                                Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                            End If
                    
                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")

                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If

                        Else
                            'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (0) * Grid2.TextMatrix(FilaActual, 5)

                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")

                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If
                        End If

                    Else

                        If PorIVA = 0 Then
                            Iva = 0
                        Else
                            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                        End If
                    
                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If
                    End If
                    
                    'Grid2.TextMatrix(FilaActual, 5) = Iva  -Original
                    Grid2.TextMatrix(FilaActual, 6) = Iva
                    
                    'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
                    CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

                    If CostoTotal <> 0 Then
                        CostoTotal = Format$(CostoTotal, "##########.##")

                        If CostoTotal = Format$(CostoTotal, "##########.") Then
                            CostoTotal = Format$(CostoTotal, "##########")
                        End If
                    End If
                    
                    'Grid2.TextMatrix(FilaActual, 6) = CostoTotal  -Original
                    Grid2.TextMatrix(FilaActual, 7) = CostoTotal
                    
                    AnT = Text4.Text
                    EnT = Text5.Text
                    suma = AnT + EnT
                    'RZTOTAL = Grid2.TextMatrix(FilaActual, 6)  -Original
                    RZTOTAL = Grid2.TextMatrix(FilaActual, 7)
                    
                    If suma > RZTOTAL Then
                        MonAnt = 0
                        MonEnt = 0
                        suma = MonAnt + MonEnt
                        Text2.Text = 0
                        Text4.Text = 0
                        Text3.Text = 0
                        Text5.Text = 0
                        AntPorcRS(FilaActual) = Text2.Text
                        AntMontRS(FilaActual) = Text4.Text
                        EntPorcRS(FilaActual) = Text3.Text
                        EntMontRS(FilaActual) = Text5.Text
                        'Grid2.TextMatrix(FilaActual, 7) = MonAnt   -Original
                        Grid2.TextMatrix(FilaActual, 8) = MonAnt
                        'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                        Grid2.TextMatrix(FilaActual, 9) = MonEnt
                        MonSaldo = CostoTotal - suma
                        'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                        Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                    
                    Else

                        If Text4.Text <> 0 Then
                            'Text2.Text = (Text4 / Grid2.TextMatrix(FilaActual, 6)) * 100  -Original
                            Text2.Text = (Text4 / Grid2.TextMatrix(FilaActual, 7)) * 100
                            Text2.Text = Format$(Text2.Text, "###.##")

                            If Text2.Text = Format$(Text2.Text, "###.") Then
                                Text2.Text = Format$(Text2.Text, "###")
                            End If

                        Else
                            Text2.Text = 0
                        End If
                    
                        MonAnt = Text4.Text

                        If MonAnt <> 0 Then
                            MonAnt = Format$(MonAnt, "##########.##")

                            If MonAnt = Format$(MonAnt, "##########.") Then
                                MonAnt = Format$(MonAnt, "##########")
                            End If
                        End If
                    
                        'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                        Grid2.TextMatrix(FilaActual, 8) = MonAnt
                        AntPorcRS(FilaActual) = Text2.Text
                        AntMontRS(FilaActual) = Text4.Text
                    
                        If Text5.Text <> 0 Then
                            'Text3.Text = (Text5 / Grid2.TextMatrix(FilaActual, 6)) * 100  -Original
                            Text3.Text = (Text5 / Grid2.TextMatrix(FilaActual, 7)) * 100
                            Text3.Text = Format$(Text3.Text, "###.##")

                            If Text3.Text = Format$(Text3.Text, "###.") Then
                                Text3.Text = Format$(Text3.Text, "###")
                            End If

                        Else
                            Text3.Text = 0
                        End If
                    
                        MonEnt = Text5.Text

                        If MonEnt <> 0 Then
                            MonEnt = Format$(MonEnt, "##########.##")

                            If MonEnt = Format$(MonEnt, "##########.") Then
                                MonEnt = Format$(MonEnt, "##########")
                            End If
                        End If
                    
                        'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                        Grid2.TextMatrix(FilaActual, 9) = MonEnt
                        EntPorcRS(FilaActual) = Text3.Text
                        EntMontRS(FilaActual) = Text5.Text
                    
                        If suma <> 0 Then
                            If CostoTotal <> 0 Then
                                MonSaldo = Format$(CostoTotal, "##########.##") - Format$(suma, "##########.##")

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If

                            Else
                                MonSaldo = CostoTotal - suma

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If
                            End If

                        Else

                            If CostoTotal <> 0 Then
                                MonSaldo = Format$(CostoTotal, "##########.##") - suma

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If

                            Else
                                MonSaldo = CostoTotal - suma

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If
                            End If
                        End If
                    
                        'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                        Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                    End If
                    
                    '****************************************************************************
                Else
                    MsgBox " No Puedes introducir un porcentaje mayor al 100%", vbCritical, "Error de porcentaje"

                    If Text6 <> "" Then
                        KeepFocus = True
                        Text6.SelStart = 0
                        Text6.SelLength = Len(Text6.Text)
                    Else
                        Text6.SetFocus
                    End If
                End If
            End If

        Else
            MsgBox "El porcentaje que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien tu porcentaje!", vbCritical, "Cantidad Incorrecta"

            If Text6 <> "" Then
                KeepFocus = True
                Text6.SelStart = 0
                Text6.SelLength = Len(Text6.Text)
            Else
                Text6.SetFocus
            End If
        End If

    Else
        MsgBox "No puedes dejar el campo vacio", vbCritical, "Ingresa alguna cantidad"
        KeepFocus = True
    End If

End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)

    If KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 46 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text7_Validate(KeepFocus As Boolean)
    
    If Text7.Text <> "" Then

        Dim cantidad  As Double

        Dim puntos    As Double

        Dim cuantos   As Double

        Dim sCuantos  As Double

        Dim Inicio    As Integer

        Dim canintro  As Double

        Dim Subdesglo As Double

        Dim TotMonto  As Double
        
        canintro = 0
        Subdesglo = 0
        sCuantos = 0
        Inicio = 1
        cantidad = InStr(2, Text7.Text, "-")
        puntos = InStr(Inicio, Text7.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text7.Text, ".")
        Loop

        cuantos = sCuantos
   
        If cantidad <> 0 Then
            MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text7 <> "" Then
                KeepFocus = True
                Text7.SelStart = 0
                Text7.SelLength = Len(Text7.Text)
            Else
                Text7.SetFocus

                Exit Sub

            End If
        End If
        
        If cuantos = 1 Or cuantos = 0 Then
            If cantidad <> 0 Then
            Else

                If Text7.Text <> 0 Then
                    canintro = Format$(Text7.Text, "##########.##")

                    If canintro = Format$(canintro, "##########.") Then
                        canintro = Format$(canintro, "##########")
                    End If
                    
                    'Subdesglo = Format$(Grid2.TextMatrix(FilaActual, 2), "##########.##")  -Original
                    Subdesglo = Format$(Grid2.TextMatrix(FilaActual, 3), "##########.##")

                    If Subdesglo = Format$(Subdesglo, "##########.") Then
                        Subdesglo = Format$(Subdesglo, "##########")
                    End If
                End If
                
                TotMonto = Subdesglo + canintro
                
                '                If Combo5.Text = "" Then
                '                    MsgBox "Proporcione el impuesto de I.V.A.", vbInformation + vbOKOnly
                '                    Combo5.SetFocus
                '                    Exit Sub
                '                End If
        
                'Obtiene el porcentaje de iva
    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta778 " & Impuesto1Id, mi_conexion, mi_recordset, False, False)
    
                PorIVA = 0

                If Not mi_recordset.EOF Then
                    PorIVA = mi_recordset.Fields("Porcentaje")
                End If
        
                mi_recordset.Close
                Set mi_recordset = Nothing
                
                If TotMonto >= 0 Then

                    Dim suma    As Double

                    Dim AnT     As Double

                    Dim EnT     As Double

                    Dim RZTOTAL As Double
                
                    'ist120510
                    '****************************************************************************
                    
                    If Text7.Text <> 0 Then
                        'Text6.Text = (Text7 / Grid2.TextMatrix(FilaActual, 2)) * 100  -Original
                        Text6.Text = (Text7 / Grid2.TextMatrix(FilaActual, 3)) * 100
                        Text6.Text = Format$(Text6.Text, "###.##")

                        If Text6.Text = Format$(Text6.Text, "###.") Then
                            Text6.Text = Format$(Text6.Text, "###")
                        End If

                    Else
                        Text7.Text = 0
                    End If

                    DescPorcRS(FilaActual) = Text6.Text
                    DescMontRS(FilaActual) = Text7.Text

                    'Grid2.TextMatrix(FilaActual, 3) = Text7.Text  -Original
                    Grid2.TextMatrix(FilaActual, 4) = Text7.Text

                    If Text7.Text < 0 Then
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) - (Grid2.TextMatrix(FilaActual, 3) * -1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) - (Grid2.TextMatrix(FilaActual, 4) * -1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If

                    Else
                        'RSubtotal1 = Grid2.TextMatrix(FilaActual, 2) + (Grid2.TextMatrix(FilaActual, 3) * 1)  -Original
                        RSubtotal1 = Grid2.TextMatrix(FilaActual, 3) + (Grid2.TextMatrix(FilaActual, 4) * 1)

                        If RSubtotal1 <> 0 Then
                            RSubtotal1 = Format$(RSubtotal1, "##########.##")

                            If RSubtotal1 = Format$(RSubtotal1, "##########.") Then
                                RSubtotal1 = Format$(RSubtotal1, "##########")
                            End If
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 4) = RSubtotal1  -Original
                    Grid2.TextMatrix(FilaActual, 5) = RSubtotal1

                    If Grid2.TextMatrix(FilaActual, 0) = 99 Then
                        If Label73 = 1 Then
                    
                            If PorIVA = 0 Then
                                Iva = 0
                            Else
                                'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                                Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                            End If
                    
                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")
                    
                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If
                    
                        Else
                            'Iva = (0) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (0) * Grid2.TextMatrix(FilaActual, 5)
                    
                            If Iva <> 0 Then
                                Iva = Format$(Iva, "##########.##")
                    
                                If Iva = Format$(Iva, "##########.") Then
                                    Iva = Format$(Iva, "##########")
                                End If
                            End If
                        End If

                    Else

                        If PorIVA = 0 Then
                            Iva = 0
                        Else
                            'Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 4)  -Original
                            Iva = (PorIVA / 100) * Grid2.TextMatrix(FilaActual, 5)
                        End If

                        If Iva <> 0 Then
                            Iva = Format$(Iva, "##########.##")

                            If Iva = Format$(Iva, "##########.") Then
                                Iva = Format$(Iva, "##########")
                            End If
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 5) = Iva  -Original
                    Grid2.TextMatrix(FilaActual, 6) = Iva

                    'CostoTotal = Grid2.TextMatrix(FilaActual, 4) + Iva 'Grid2.TextMatrix(z, 5)  -Original
                    CostoTotal = Grid2.TextMatrix(FilaActual, 5) + Iva 'Grid2.TextMatrix(z, 5)

                    If CostoTotal <> 0 Then
                        CostoTotal = Format$(CostoTotal, "##########.##")

                        If CostoTotal = Format$(CostoTotal, "##########.") Then
                            CostoTotal = Format$(CostoTotal, "##########")
                        End If
                    End If

                    'Grid2.TextMatrix(FilaActual, 6) = CostoTotal  -Original
                    Grid2.TextMatrix(FilaActual, 7) = CostoTotal

                    AnT = Text4.Text
                    EnT = Text5.Text
                    suma = AnT + EnT
                    'RZTOTAL = Grid2.TextMatrix(FilaActual, 6)  -Original
                    RZTOTAL = Grid2.TextMatrix(FilaActual, 7)

                    If suma > RZTOTAL Then
                        MonAnt = 0
                        MonEnt = 0
                        suma = MonAnt + MonEnt
                        Text2.Text = 0
                        Text4.Text = 0
                        Text3.Text = 0
                        Text5.Text = 0
                        AntPorcRS(FilaActual) = Text2.Text
                        AntMontRS(FilaActual) = Text4.Text
                        EntPorcRS(FilaActual) = Text3.Text
                        EntMontRS(FilaActual) = Text5.Text
                        'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                        Grid2.TextMatrix(FilaActual, 8) = MonAnt
                        'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                        Grid2.TextMatrix(FilaActual, 9) = MonEnt
                        MonSaldo = CostoTotal - suma
                        'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                        Grid2.TextMatrix(FilaActual, 10) = MonSaldo

                    Else

                        If Text4.Text <> 0 Then
                            'Text2.Text = (Text4 / Grid2.TextMatrix(FilaActual, 6)) * 100  -Original
                            Text2.Text = (Text4 / Grid2.TextMatrix(FilaActual, 7)) * 100
                            Text2.Text = Format$(Text2.Text, "###.##")

                            If Text2.Text = Format$(Text2.Text, "###.") Then
                                Text2.Text = Format$(Text2.Text, "###")
                            End If

                        Else
                            Text2.Text = 0
                        End If

                        MonAnt = Text4.Text

                        If MonAnt <> 0 Then
                            MonAnt = Format$(MonAnt, "##########.##")

                            If MonAnt = Format$(MonAnt, "##########.") Then
                                MonAnt = Format$(MonAnt, "##########")
                            End If
                        End If

                        'Grid2.TextMatrix(FilaActual, 7) = MonAnt  -Original
                        Grid2.TextMatrix(FilaActual, 8) = MonAnt
                        AntPorcRS(FilaActual) = Text2.Text
                        AntMontRS(FilaActual) = Text4.Text

                        If Text5.Text <> 0 Then
                            'Text3.Text = (Text5 / Grid2.TextMatrix(FilaActual, 6)) * 100  -Original
                            Text3.Text = (Text5 / Grid2.TextMatrix(FilaActual, 7)) * 100
                            Text3.Text = Format$(Text3.Text, "###.##")

                            If Text3.Text = Format$(Text3.Text, "###.") Then
                                Text3.Text = Format$(Text3.Text, "###")
                            End If

                        Else
                            Text3.Text = 0
                        End If

                        MonEnt = Text5.Text

                        If MonEnt <> 0 Then
                            MonEnt = Format$(MonEnt, "##########.##")

                            If MonEnt = Format$(MonEnt, "##########.") Then
                                MonEnt = Format$(MonEnt, "##########")
                            End If
                        End If

                        'Grid2.TextMatrix(FilaActual, 8) = MonEnt  -Original
                        Grid2.TextMatrix(FilaActual, 9) = MonEnt
                        EntPorcRS(FilaActual) = Text3.Text
                        EntMontRS(FilaActual) = Text5.Text

                        If suma <> 0 Then
                            If CostoTotal <> 0 Then
                                MonSaldo = Format$(CostoTotal, "##########.##") - Format$(suma, "##########.##")

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If

                            Else
                                MonSaldo = CostoTotal - suma

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If
                            End If

                        Else

                            If CostoTotal <> 0 Then
                                MonSaldo = Format$(CostoTotal, "##########.##") - suma

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If

                            Else
                                MonSaldo = CostoTotal - suma

                                If MonSaldo <> 0 Then
                                    MonSaldo = Format$(MonSaldo, "##########.##")

                                    If MonSaldo = Format$(MonSaldo, "##########.") Then
                                        MonSaldo = Format$(MonSaldo, "##########")
                                    End If
                                End If
                            End If
                        End If

                        'Grid2.TextMatrix(FilaActual, 9) = MonSaldo  -Original
                        Grid2.TextMatrix(FilaActual, 10) = MonSaldo
                    End If
                    
                    '****************************************************************************

                Else
                    MsgBox "La cantidad que intodujiste es mas grande que el Subtotal1" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

                    If Text7 <> "" Then
                        KeepFocus = True
                        Text6.Text = 0
                        Text7.SelStart = 0
                        Text7.SelLength = Len(Text7.Text)

                        Exit Sub

                    Else
                        Text7.SetFocus

                        Exit Sub

                    End If
                End If
            End If

        Else
            MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

            If Text7 <> "" Then
                KeepFocus = True
                Text7.SelStart = 0
                Text7.SelLength = Len(Text7.Text)

                Exit Sub

            Else
                Text7.SetFocus

                Exit Sub

            End If
        End If

    Else
        MsgBox "No puedes dejar el campo vacio", vbCritical, "Ingresa alguna cantidad"
        KeepFocus = True
    End If

End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento de Porcentaje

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

'Private Sub LlenaCombo5()
'  Impuesto1Id = 0
'  With Combo5
'    .Clear
'    Set rst = New ADODB.Recordset
'
'    Call usersesion.Consulta("Execute Consulta777", mi_conexion, rst, False, False)
'
'    Do While Not rst.EOF
'      Me.Combo5.AddItem Trim(rst.Fields("Descripcion"))
'      Me.Combo5.ItemData(Me.Combo5.NewIndex) = rst.Fields("ImpuestoId")
'      rst.MoveNext
'    Loop
'    rst.Close

'    Set rst = Nothing
'  End With
'End Sub

Private Sub Cancelar()
If MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    'Se cambia de nombre este botón y la imagen
                
                    CmdBuscar.Caption = "Buscar"
                    'CmdBuscar.Picture = Picture2.Picture
                    CmdBuscar.ToolTipText = "Buscar un Registro"
                    Text1.Text = ""
                    Check1.value = 0
                    Check2.value = 0
                    Check3.value = 0
                    Check4.value = 0
                    Text2.Text = ""
                    Text3 = ""
                    Text4 = ""
                    Text5 = ""
                    Text6 = ""
                    Text7 = ""
                
                    'ist110510 elimina la matriz
                
                    Erase AntPorcRS
                    Erase EntPorcRS
                    Erase DescPorcRS
                    Erase AntMontRS
                    Erase EntMontRS
                    Erase DescMontRS
                
                    Check1.Enabled = False
                    Check2.Enabled = False
                    Check3.Enabled = False
                    Check4.Enabled = False
                    Text2.Enabled = False
                    Text3.Enabled = False
                    Text4.Enabled = False
                    Text5.Enabled = False
                    Text6.Enabled = False
                    Text7.Enabled = False
                    Text1.Locked = False
                    '                Combo5.Clear
                    '                LlenaCombo5
                    '                Combo5.Enabled = False
                    CmdGuardar.Enabled = False
                    CmdEliminar.Enabled = False
                
                    RowActual = 0
                    CmdCerrar.Enabled = True
                    Text1.SetFocus
                
                    If NumRazon <> 1 Then

                        With Grid2
                            .Clear
                            .Rows = 2
                            .TextMatrix(0, 0) = "Razón Social"
                            .ColWidth(0) = 1500
                            .TextMatrix(0, 1) = "Nombre Razón Social"
                            .ColWidth(1) = 4000
                            .TextMatrix(0, 2) = "No. Prendas"
                            .ColWidth(2) = 1000
                            .TextMatrix(0, 3) = Space(5) & "Subtotal1"
                            .ColWidth(3) = 1300
                            .TextMatrix(0, 4) = "Desc/Cargo"
                            .ColWidth(4) = 1000
                            .TextMatrix(0, 5) = Space(5) & "Subtotal2"
                            .ColWidth(5) = 1300
                            .TextMatrix(0, 6) = Space(6) & "IVA"
                            .ColWidth(6) = 1000
                            .TextMatrix(0, 7) = Space(5) & "Total Pedido"
                            .ColWidth(7) = 1500
                            .TextMatrix(0, 8) = Space(5) & "Anticipo"
                            .ColWidth(8) = 1238
                            .TextMatrix(0, 9) = Space(1) & "En la Entrega"
                            .ColWidth(9) = 1238
                            .TextMatrix(0, 10) = Space(3) & "En el Saldo"
                            .ColWidth(10) = 1238
                            .ColAlignment(0) = flexAlignCenterCenter
                            .ColAlignment(1) = flexAlignCenterCenter
                            .ColAlignment(2) = flexAlignCenterCenter
                            .ColAlignment(3) = flexAlignGeneral
                            .ColAlignment(4) = flexAlignGeneral
                            .ColAlignment(5) = flexAlignGeneral
                            .ColAlignment(6) = flexAlignGeneral
                            .ColAlignment(7) = flexAlignGeneral
                            .ColAlignment(8) = flexAlignGeneral
                            .ColAlignment(9) = flexAlignGeneral
                            .ColAlignment(10) = flexAlignGeneral
                            .Enabled = False
                        End With
                        End If
                        End If
                        
                        

End Sub

