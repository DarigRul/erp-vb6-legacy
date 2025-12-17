VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form Prendasxrecibir 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Prendas X Recibir X Maquilero"
   ClientHeight    =   8490
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   11880
   Icon            =   "Prendasxrecibir.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   195
      Index           =   3
      Left            =   7260
      TabIndex        =   66
      Top             =   1920
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   195
      Index           =   2
      Left            =   7260
      TabIndex        =   65
      Top             =   1500
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   195
      Index           =   1
      Left            =   7260
      TabIndex        =   64
      Top             =   1020
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   195
      Index           =   0
      Left            =   7260
      TabIndex        =   63
      Top             =   300
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   5100
      TabIndex        =   60
      Top             =   1860
      Width           =   2055
   End
   Begin VB.TextBox Text2 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   5100
      TabIndex        =   59
      Top             =   1440
      Width           =   2055
   End
   Begin MSComCtl2.DTPicker DT3 
      Height          =   255
      Left            =   9300
      TabIndex        =   56
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   12632256
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173932545
      CurrentDate     =   39083
      MinDate         =   39083
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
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
      Height          =   315
      Left            =   5100
      TabIndex        =   55
      Top             =   960
      Width           =   2055
   End
   Begin VB.TextBox Text7 
      Alignment       =   2  'Center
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
      Height          =   285
      Left            =   2880
      TabIndex        =   50
      Top             =   960
      Width           =   2055
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Catalogo"
      Height          =   735
      Left            =   9360
      MouseIcon       =   "Prendasxrecibir.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "Prendasxrecibir.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   47
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   240
      Width           =   855
   End
   Begin VB.ComboBox CboMaquilero 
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
      ForeColor       =   &H006A6A6A&
      Height          =   330
      Left            =   4560
      TabIndex        =   3
      Top             =   120
      Width           =   2535
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8160
      MouseIcon       =   "Prendasxrecibir.frx":0AA9
      MousePointer    =   99  'Custom
      Picture         =   "Prendasxrecibir.frx":0DB3
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Buscar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10560
      MouseIcon       =   "Prendasxrecibir.frx":12F6
      MousePointer    =   99  'Custom
      Picture         =   "Prendasxrecibir.frx":1600
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir de la Ventana"
      Top             =   240
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5400
      Left            =   0
      TabIndex        =   5
      Top             =   2280
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   9525
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "Prendasxrecibir.frx":190A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "FProceso"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).ControlCount=   4
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   1800
         Left            =   8280
         TabIndex        =   13
         Top             =   2520
         Visible         =   0   'False
         Width           =   2475
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   45
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   44
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   43
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   42
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   41
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label8 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   40
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   39
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   38
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   37
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   36
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   35
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   34
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   33
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   32
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   31
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   30
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   29
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   28
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   27
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   26
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   1320
            TabIndex        =   24
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   375
            Left            =   1320
            TabIndex        =   23
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   375
            Left            =   1320
            TabIndex        =   22
            Top             =   3240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   375
            Left            =   1320
            TabIndex        =   21
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   2760
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1320
            TabIndex        =   18
            Top             =   3960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1320
            TabIndex        =   17
            Top             =   4200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1320
            TabIndex        =   16
            Top             =   4440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label2 
            Caption         =   "Label1"
            Height          =   375
            Left            =   480
            TabIndex        =   15
            Top             =   4200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "Label3"
            Height          =   375
            Left            =   1200
            TabIndex        =   14
            Top             =   1560
            Visible         =   0   'False
            Width           =   615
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
         Left            =   4560
         TabIndex        =   6
         Top             =   1680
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
            Picture         =   "Prendasxrecibir.frx":1926
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   9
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
               TabIndex        =   10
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
            Picture         =   "Prendasxrecibir.frx":36B8
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   7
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
               TabIndex        =   8
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "Prendasxrecibir.frx":544A
            TabIndex        =   11
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "Prendasxrecibir.frx":54B6
            TabIndex        =   12
            Top             =   1080
            Width           =   2775
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   5400
         Left            =   0
         TabIndex        =   49
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   9525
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
         MouseIcon       =   "Prendasxrecibir.frx":551C
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   5400
         Left            =   0
         Picture         =   "Prendasxrecibir.frx":567E
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "Prendasxrecibir.frx":2224A
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   46
      Top             =   8220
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
            TextSave        =   "19/05/2016"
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
            TextSave        =   "08:59 p.m."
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
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   9600
      Picture         =   "Prendasxrecibir.frx":2247E
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   48
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   8400
      Picture         =   "Prendasxrecibir.frx":22788
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   2
      Top             =   360
      Visible         =   0   'False
      Width           =   525
   End
   Begin MSComCtl2.DTPicker DT2 
      Height          =   255
      Left            =   7500
      TabIndex        =   53
      Top             =   0
      Visible         =   0   'False
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   12632256
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   173932545
      CurrentDate     =   39083
      MinDate         =   39083
   End
   Begin VB.Label Label38 
      BackStyle       =   0  'Transparent
      Caption         =   "Vencido Al:"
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
      Height          =   195
      Left            =   3960
      TabIndex        =   62
      Top             =   1920
      Width           =   1080
   End
   Begin VB.Label Label37 
      BackStyle       =   0  'Transparent
      Caption         =   "Por Día:"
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
      Height          =   195
      Left            =   3960
      TabIndex        =   61
      Top             =   1500
      Width           =   1080
   End
   Begin VB.Label Label36 
      BackStyle       =   0  'Transparent
      Caption         =   "Maquilero:"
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
      Left            =   3360
      TabIndex        =   58
      Top             =   120
      Width           =   915
   End
   Begin VB.Label Label35 
      BackStyle       =   0  'Transparent
      Caption         =   "Final:"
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
      Left            =   6000
      TabIndex        =   57
      Top             =   720
      Width           =   555
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Inicial:"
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
      Left            =   3840
      TabIndex        =   54
      Top             =   720
      Width           =   615
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Planeada Recepción"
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
      Left            =   4500
      TabIndex        =   52
      Top             =   480
      Width           =   2295
   End
   Begin VB.Label LAyuda 
      BackStyle       =   0  'Transparent
      Caption         =   "Para ver el calendario oprima la tecla F6"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   1320
      TabIndex        =   51
      Top             =   1245
      Width           =   3735
   End
   Begin VB.Image Image7 
      Height          =   975
      Left            =   240
      Picture         =   "Prendasxrecibir.frx":22CCB
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2265
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Maquilero:"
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
      Left            =   2940
      TabIndex        =   4
      Top             =   480
      Visible         =   0   'False
      Width           =   315
   End
End
Attribute VB_Name = "Prendasxrecibir"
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

Dim rst          As ADODB.Recordset

Dim Query        As String, stringfecha1 As String, stringfecha2 As String

Dim registro     As Integer, Alterar As Integer, Salir As Integer

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Private LastRow        As Long             ' La última fila en que se editó en el grid2

Private LastCol        As Long             ' La última columna en que se editó en el grid2

Dim NoPedido           As String

Dim nohay              As Integer, nohay1 As Integer, nohay2 As Integer

Dim RegTot             As Double

Private FechaEscogida  As String

Dim Muestra            As Boolean

Private NameReport     As String, CondicionReport As String

Private Sub CboMaquilero_GotFocus()
    Option1(0).value = True
End Sub

Private Sub cmdinforme_Click()
    
    If CboMaquilero = "Todos" And Text7 = "" Then
        
        NameReport = "IPrendasXRecibir"
        CondicionReport = ""
        
    ElseIf CboMaquilero <> "" And Text7 = "" Then
        
        NameReport = "IPrendasXRecibir"
        CondicionReport = "[A.Realizo]='" & CboMaquilero & "'"
        
    ElseIf CboMaquilero = "Todos" And Text7 <> "" Then
        
        stringfecha1 = Format$(DT2, "mm/dd/yyyy")
        
        NameReport = "IPrendasXRecibir"
        CondicionReport = "[A.FecPlanRec]=#" & stringfecha1 & "#"
        
    ElseIf CboMaquilero <> "Todos" And Text7 <> "" Then
        
        stringfecha1 = Format$(DT2, "mm/dd/yyyy")
        
        NameReport = "IPrendasXRecibir"
        CondicionReport = "[A.Realizo]='" & CboMaquilero & "' AND [A.FecPlanRec]=#" & stringfecha1 & "#"
    
    End If
                   
    MuestraMensaje
    
    Muestra = MyReport(NameReport, CondicionReport)
    
    OcultaMensaje
                   
End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    LlenaComboMaquilero
    Grid2.Enabled = False
    Grid2.Visible = False
    Text7.Text = ""
    'Text7.Locked = False
    Text7.Enabled = True
    Text1.Text = ""
    'Text1.Locked = False
    Text1.Enabled = True
    Text2.Text = ""
    'Text2.Locked = False
    Text2.Enabled = True
    Text3.Text = ""
    'Text3.Locked = False
    Text3.Enabled = True
    LAyuda.Visible = False
    cmdInforme.Enabled = False

    CabeceraGrid       'Instrucción de Procedimiento
   
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set Prendasxrecibir = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long

    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 14                  ' Número de columnas, contando la cabecera
        .Rows = 30                   ' Número de filas, contando la cabecera
  
        .TextMatrix(0, 0) = "DATOS GENERALES"
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "DATOS GENERALES"
        .TextMatrix(0, 4) = "DATOS GENERALES"
        .TextMatrix(0, 5) = "DATOS GENERALES"
        .TextMatrix(0, 6) = "TELA"
        .TextMatrix(0, 7) = "TELA"
        .TextMatrix(0, 8) = " "
        .TextMatrix(0, 10) = "SALIDA"
        .TextMatrix(0, 9) = " "
        .TextMatrix(0, 11) = "ENTRADA"
        .TextMatrix(0, 12) = " "
        .TextMatrix(0, 13) = "ENTREGA"
        .ColWidth(0) = 2000
        .ColWidth(1) = 0
        .ColWidth(2) = 2700
        .ColWidth(3) = 700
        .ColWidth(4) = 1200
        .ColWidth(5) = 800
        .ColWidth(6) = 800
        .ColWidth(7) = 2200
        .ColWidth(8) = 700
        .ColWidth(10) = 1350
        .ColWidth(9) = 2500
        .ColWidth(11) = 1350
        .ColWidth(12) = 2200
        .ColWidth(13) = 1250
        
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
        .TextMatrix(1, 10) = "Fec Real"
        .TextMatrix(1, 9) = "Realizo"
        .TextMatrix(1, 11) = "Fec Plan Rec"
        .TextMatrix(1, 12) = "Comentarios"
        .TextMatrix(1, 13) = "Pedido"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignLeftCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignLeftCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub cmdBuscar_Click()

    If CboMaquilero.Text = "" Then
        MsgBox "Seleccione un maquilero del combo" & vbCrLf & "la petición de busqueda.", vbCritical, "Uniformes Altima"
        CboMaquilero.SetFocus

        Exit Sub

    Else
        
        Set mi_recordset = Busqueda()
   
        If mi_recordset Is Nothing Then

            Exit Sub

        End If

        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con la opción que busca", vbCritical, "Uniformes Altima"
            CboMaquilero.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If cmdBuscar.Caption <> "Cancelar" Then
                CabeceraGrid
                CargaGridProceso
                
                If Salir = 1 Then
                    
                    MsgBox "No hay registros para mostrar", vbCritical, "Uniformes Altima"

                    Exit Sub
                   
                End If
                
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                CboMaquilero.Locked = True
                cmdInforme.Enabled = True
                Text7.Enabled = False
                Text1.Enabled = False
                Text2.Enabled = False
                Text3.Enabled = False
                Grid2.Enabled = True
                Grid2.Visible = True
                Grid2.SetFocus
    
            ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                
                CboMaquilero.Locked = False
                LlenaComboMaquilero
                cmdCerrar.Enabled = True
                cmdInforme.Enabled = False
                Text7.Text = ""
                Text7.Enabled = True
                Text1.Text = ""
                Text1.Enabled = True
                Text2.Text = ""
                Text2.Enabled = True
                Text3.Text = ""
                Text3.Enabled = True
                CboMaquilero.SetFocus
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
                
            End If
        End If
    End If

End Sub

Private Function Busqueda() As ADODB.Recordset

    Dim vValida As Boolean
    
    'Validación de información
    
    If Len(Trim(CboMaquilero.Text)) <= 0 Then
        MsgBox "Seleccione un maquilero", Box_Exclamacion, "Validación de maquilero"

        Exit Function

    End If
    
    If Option1(0).value = False Then
        If Option1(1).value = True Then
            If Len(Trim(Text7.Text)) <= 0 Then
                MsgBox "No es una fecha válida", Box_Exclamacion, "Validación de Fecha"

                Exit Function

            ElseIf Len(Trim(Text1.Text)) <= 0 Then
                MsgBox "No es una fecha válida", Box_Exclamacion, "Validación de Fecha"

                Exit Function

            ElseIf Not IsDate(Text7.Text) Then
                MsgBox "No es una fecha válida", Box_Exclamacion, "Validación de Fecha"

                Exit Function

            ElseIf Not IsDate(Text1.Text) Then
                MsgBox "No es una fecha válida", Box_Exclamacion, "Validación de Fecha"

                Exit Function
      
            End If
        
        ElseIf Option1(2).value = True Then

            If Len(Trim(Text2.Text)) <= 0 Then
                MsgBox "Seleccione una fecha", Box_Exclamacion, "Validación de Fecha"

                Exit Function

            ElseIf Not IsDate(Text2.Text) Then
                MsgBox "No es una fecha valida", Box_Exclamacion, "Validación de Fecha"

                Exit Function

            End If
    
        ElseIf Option1(3).value = True Then

            If Len(Trim(Text3.Text)) <= 0 Then
                MsgBox "Seleccione una fecha", Box_Exclamacion, "Validación de Fecha"

                Exit Function

            ElseIf Not IsDate(Text3.Text) Then
                MsgBox "No es una fecha valida", Box_Exclamacion, "Validación de Fecha"

                Exit Function
            
            End If
        
        End If
    End If

    'Cuando el Option1(0) queda seleccionado en CboMaquilero.Text
    
    If Option1(0).value = True Then
    
        If Len(Trim(CboMaquilero.Text)) >= 0 And Text7.Text <> "" And Text1.Text <> "" Then
            Option1(1).value = True
        ElseIf Len(Trim(CboMaquilero.Text)) >= 0 And Text2.Text <> "" Then
            Option1(2).value = True
        ElseIf Len(Trim(CboMaquilero.Text)) >= 0 And Text3.Text <> "" Then
            Option1(3).value = True
        ElseIf Len(Trim(CboMaquilero.Text)) >= 0 Then
            Option1(0).value = True
        End If
        
    End If
    
    '-------------------------------------------------------------------------------------------------------------
    'Ejecución de Stored Procedure que devuelven un recordset
    
    If Option1(0).value = True Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta685 '" & CboMaquilero.Text & "'", mi_conexion, mi_recordset, False, False)
    ElseIf Option1(1).value = True Then
        stringfecha1 = Format$(DT2, "dd/mm/yyyy")
        stringfecha2 = Format$(DT3, "dd/mm/yyyy")
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta687 '" & CboMaquilero.Text & "','" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
    ElseIf Option1(2).value = True Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ConsultaMaquileroFechaPrendasxRecibir '" & CboMaquilero.Text & "','" & Format(Text2.Text, "yyyymmdd") & "',1", mi_conexion, mi_recordset, False, False)
    ElseIf Option1(3).value = True Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ConsultaMaquileroFechaPrendasxRecibir '" & CboMaquilero.Text & "','" & Format(Text3.Text, "yyyymmdd") & "',2", mi_conexion, mi_recordset, False, False)
    End If
    
    Set Busqueda = mi_recordset
End Function

Public Sub CargaGridProceso()
    'Procedimiento para llenar el grid2 o tabla

    Dim i      As Integer, SumaPrendas As Double

    Dim Fecha  As String, fecha1 As String

    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = Busqueda()

    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NoPedido"
    Set Label3.DataSource = mi_recordset
    Label3.DataField = "NomCliente"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Consec"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Coord"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "TipoPrenda"
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "PrendasTotales"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecPlanRec"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label1.DataSource = mi_recordset
    Label1.DataField = "NoPedidoEsp"
    
    If mi_recordset.RecordCount = 0 Then
        Salir = 1
    Else
        Grid2.Rows = mi_recordset.RecordCount + 3
        Salir = 0
    End If
    
    i = 2

    While Not mi_recordset.EOF
                    
        If IsDate(mi_recordset("FecPlanRec").value) Then
            Fecha = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 11) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 12) = ""
        End If
        
        Grid2.TextMatrix(i, 0) = Label4 & "," & Label1 'NoPedido y especiales
        Grid2.TextMatrix(i, 1) = Label5  'Consec
        Grid2.TextMatrix(i, 2) = Label3  'Cliente
        Grid2.TextMatrix(i, 3) = Label14  'Coord
        Grid2.TextMatrix(i, 4) = Label15  'Prenda
        Grid2.TextMatrix(i, 5) = Label31  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'Clave
        Grid2.TextMatrix(i, 7) = Label17  'Color
        Grid2.TextMatrix(i, 8) = Label32  'Prenda totalaes Cantidad
   
        If Label21 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""
        Else
            Grid2.TextMatrix(i, 11) = Label21  'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 10) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 10) = Label33  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 9) = Label34 'realizo

        If Grid2.TextMatrix(i, 9) = "." Then
            Grid2.TextMatrix(i, 9) = ""
        End If
        
        Grid2.TextMatrix(i, 12) = Label20  'comentarios

        If Grid2.TextMatrix(i, 12) = "." Then
            Grid2.TextMatrix(i, 12) = ""
        End If
          
        Grid2.TextMatrix(i, 13) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        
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

        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    If Grid2.TextMatrix(Grid2.Rows - 1, 7) = "" Then
        Grid2.TextMatrix(Grid2.Rows - 1, 7) = "TOTAL"
        SumaPrendas = 0

        For i = 2 To Grid2.Rows - 1
        
            If Grid2.TextMatrix(i, 7) = "TOTAL" Then
                Grid2.TextMatrix(Grid2.Rows - 1, 8) = SumaPrendas
            Else
                SumaPrendas = SumaPrendas + Grid2.TextMatrix(i, 8)
            End If

        Next
        
    End If
    
End Sub

Private Sub cmdCerrar_Click()

    If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        mi_conexion.Close
        Set mi_conexion = Nothing
        Unload Me
    End If

End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)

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

Sub LlenaComboMaquilero()
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta688", mi_conexion, mi_recordset, False, False)
    
    CboMaquilero.Clear
    
    If mi_recordset.RecordCount > 0 Then
        
        CboMaquilero.AddItem "Todos"

        While Not mi_recordset.EOF

            CboMaquilero.AddItem mi_recordset("Maquilero").value
            mi_recordset.MoveNext

        Wend

    End If

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Private Sub Text1_GotFocus()

    Text2.Text = ""
    Text3.Text = ""
    
    If CboMaquilero.Text = "" Then
        MsgBox "Seleccione un maquilero del combo", vbCritical, "Uniformes Altima"
        CboMaquilero.SetFocus
    Else
    
        LAyuda.Visible = True
        Option1(1).value = True
    
    End If
    
End Sub

Private Sub Text1_Validate(KeepFocus As Boolean)

    If Text1 <> "" Then
        If Not IsDate(Text1) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            KeepFocus = True
        Else
            Text1 = Format(Text1, "DD/MM/YYYY")
            DT3 = Text1
        End If
    End If

End Sub

Private Sub Text1_LostFocus()
    LAyuda.Visible = False
    
    If Text7.Text = "" Then
        
        Text7.Text = Text1.Text
        
        If Text7 = "" Then
            Text7.Text = Text7.Text
        Else
            DT2 = Text7
        End If
        
    Else
        Text7.Text = Text7.Text
    End If

End Sub

Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = 115 Or KeyCode = 117 Then
        
        Dim fCal As Calend
        
        Set fCal = New Calend
        
        FechaEscogida = ""
        
        'llama la pantalla del calendario
        Call Calend.Cargar(FechaEscogida)
        
        Set fCal = Nothing
        
        Text1 = ""
        Text1 = FechaEscogida
        
    End If
    
End Sub

Private Sub Text2_GotFocus()

    Text7.Text = ""
    Text1.Text = ""
    Text3.Text = ""

    If CboMaquilero.Text = "" Then
        MsgBox "Seleccione un maquilero del combo", vbCritical, "Uniformes Altima"
        CboMaquilero.SetFocus
    Else
        
        Text2.Text = Format(Now, "DD/MM/YYYY")
        Option1(2).value = True
        
    End If
    
End Sub

Private Sub Text2_Validate(KeepFocus As Boolean)

    If Text2 <> "" Then
        If Not IsDate(Text2) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            KeepFocus = True
        Else
            Text2 = Format(Text2, "DD/MM/YYYY")
            'DT2 = Text7
        End If
    End If

End Sub

Private Sub Text3_GotFocus()

    Text7.Text = ""
    Text1.Text = ""
    Text2.Text = ""

    Option1(3).value = True
    
    If CboMaquilero.Text <> "" Then

        If CboMaquilero.Text <> "Todos" Then
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute BuscarUltimaFechaPrendasxRecibir '" & CboMaquilero.Text & "'", mi_conexion, mi_recordset, False, False)
    
            Text3.Text = Format(mi_recordset.Fields("FechaMaxima").value, "DD/MM/YYYY")

        Else
            Text3.Text = Format(Now - 1, "DD/MM/YYYY")
        End If

    Else

        MsgBox "Seleccione un maquilero del combo", vbCritical, "Uniformes Altima"
        CboMaquilero.SetFocus
        
    End If

End Sub

Private Sub Text3_Validate(KeepFocus As Boolean)

    If Text3 <> "" Then
        If Not IsDate(Text3) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            KeepFocus = True
        Else
            Text3 = Format(Text3, "DD/MM/YYYY")
            'DT2 = Text7
        End If
    End If

End Sub

Private Sub Text7_GotFocus()
    
    Text2.Text = ""
    Text3.Text = ""
    
    If CboMaquilero.Text = "" Then
        MsgBox "Seleccione un maquilero del combo", vbCritical, "Uniformes Altima"
        CboMaquilero.SetFocus
    Else
    
        LAyuda.Visible = True
        Option1(1).value = True
        
    End If
    
End Sub

Private Sub Text7_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = 115 Or KeyCode = 117 Then
        
        Dim fCal As Calend

        Set fCal = New Calend
        FechaEscogida = ""
        
        'llama la pantalla del calendario
        
        Call Calend.Cargar(FechaEscogida)
        Set fCal = Nothing
        Text7 = ""
        Text7 = FechaEscogida
        
    End If
    
End Sub

Private Sub Text7_LostFocus()
    LAyuda.Visible = False
    
    If Text1 = "" Then
    
        Text1.Text = Text7.Text
        
        If Text1 = "" Then
            Text1.Text = Text1.Text
        Else
            DT3 = Text1
        End If

    Else
        Text1.Text = Text1.Text
    End If
    
End Sub

Private Sub Text7_Validate(KeepFocus As Boolean)

    If Text7 <> "" Then
        If Not IsDate(Text7) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            KeepFocus = True
        Else
            Text7 = Format(Text7, "DD/MM/YYYY")
            DT2 = Text7
        End If
    End If

End Sub

Public Sub MuestraMensaje()

    FProceso.Visible = True
    LbProceso.Caption = " Espere un momento mientras se muestra el Reporte."
    LbCaso.Caption = "Abriendo..."
    Set_Barra
    
    DibujaBarra (1 / 2)

End Sub

Public Sub OcultaMensaje()

    DibujaBarra (1 / 2)
    
    FProceso.Visible = False
End Sub
