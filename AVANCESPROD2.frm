VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "tabctl32.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form AvancesProduc 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Avance de Producción"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "AVANCESPROD.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.OptionButton optFiltro 
      Caption         =   "Maquilero"
      Height          =   255
      Index           =   1
      Left            =   4170
      TabIndex        =   82
      Top             =   780
      Width           =   1005
   End
   Begin VB.OptionButton optFiltro 
      Caption         =   "Pedido"
      Height          =   255
      Index           =   0
      Left            =   3120
      TabIndex        =   81
      Top             =   780
      Width           =   1005
   End
   Begin VB.TextBox txtPedido 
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
      Left            =   3450
      TabIndex        =   79
      Top             =   1350
      Width           =   1695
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
      Left            =   3450
      TabIndex        =   77
      Top             =   1350
      Width           =   1815
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Entradas"
      Height          =   255
      Left            =   2400
      TabIndex        =   76
      Top             =   1470
      Width           =   975
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Salidas"
      Height          =   255
      Left            =   2400
      TabIndex        =   75
      Top             =   1170
      Width           =   975
   End
   Begin VB.CheckBox chkTodo 
      BackColor       =   &H00808080&
      Caption         =   "Todo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   5400
      TabIndex        =   70
      Top             =   600
      Width           =   855
   End
   Begin VB.CheckBox chkFecha 
      BackColor       =   &H00808080&
      Caption         =   "Pendientes X Capturar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6840
      TabIndex        =   69
      Top             =   600
      Width           =   1935
   End
   Begin VB.TextBox Text7 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6960
      TabIndex        =   67
      Top             =   960
      Width           =   1815
   End
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   120
      OleObjectBlob   =   "AVANCESPROD.frx":9F8A
      TabIndex        =   65
      Top             =   1200
      Width           =   2175
   End
   Begin VB.TextBox TextOrigen 
      Height          =   375
      Left            =   9720
      TabIndex        =   64
      Top             =   0
      Visible         =   0   'False
      Width           =   2175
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
      ItemData        =   "AVANCESPROD.frx":9FE8
      Left            =   3240
      List            =   "AVANCESPROD.frx":A016
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   2055
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   11040
      MouseIcon       =   "AVANCESPROD.frx":A0A0
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD.frx":A3AA
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Salir de la Ventana"
      Top             =   600
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   9960
      MouseIcon       =   "AVANCESPROD.frx":A6B4
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD.frx":A9BE
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Modificar el Registro"
      Top             =   600
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8880
      MouseIcon       =   "AVANCESPROD.frx":AE13
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD.frx":B11D
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Buscar un Registro"
      Top             =   600
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   3360
      TabIndex        =   27
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6000
      Left            =   0
      TabIndex        =   1
      Top             =   1800
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   10583
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "AVANCESPROD.frx":B660
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "MonthView_txt_StartDate_mmddyyyy"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "GridFechas4"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Frame1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "cboSProceso"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text6"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Text4"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Text2"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "txt_FechaPlan"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "Text5"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "txt_FechaReal"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "CboStatus"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "FProceso"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).ControlCount=   15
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
         TabIndex        =   54
         Top             =   1080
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
            Picture         =   "AVANCESPROD.frx":B67C
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   57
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
               TabIndex        =   58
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
            Picture         =   "AVANCESPROD.frx":D40E
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   55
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
               TabIndex        =   56
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "AVANCESPROD.frx":F1A0
            TabIndex        =   59
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "AVANCESPROD.frx":F20C
            TabIndex        =   60
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.ComboBox CboStatus 
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   360
         Left            =   120
         TabIndex        =   50
         Top             =   2040
         Width           =   855
      End
      Begin VB.TextBox txt_FechaReal 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   49
         Top             =   840
         Width           =   855
      End
      Begin VB.TextBox Text5 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   48
         Top             =   1560
         Width           =   855
      End
      Begin VB.TextBox txt_FechaPlan 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   47
         Top             =   1200
         Width           =   855
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   46
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   45
         Top             =   3120
         Width           =   855
      End
      Begin VB.TextBox Text6 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   44
         Top             =   2400
         Width           =   855
      End
      Begin VB.ComboBox cboSProceso 
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   360
         Left            =   120
         TabIndex        =   42
         Top             =   3480
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   1800
         Left            =   9360
         TabIndex        =   5
         Top             =   4080
         Visible         =   0   'False
         Width           =   2475
         Begin VB.Label Label35 
            Caption         =   "Label35"
            Height          =   255
            Left            =   0
            TabIndex        =   66
            Top             =   1080
            Visible         =   0   'False
            Width           =   975
         End
         Begin VB.Label Label3 
            Caption         =   "Label3"
            Height          =   375
            Left            =   1200
            TabIndex        =   61
            Top             =   1560
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   375
            Left            =   480
            TabIndex        =   40
            Top             =   4200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1320
            TabIndex        =   39
            Top             =   4440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1320
            TabIndex        =   38
            Top             =   4200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1320
            TabIndex        =   37
            Top             =   3960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   360
            TabIndex        =   36
            Top             =   2760
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   35
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   375
            Left            =   1320
            TabIndex        =   34
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   375
            Left            =   1320
            TabIndex        =   33
            Top             =   3240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   375
            Left            =   1320
            TabIndex        =   32
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   1320
            TabIndex        =   31
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   26
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   24
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   22
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   17
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   16
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   15
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   14
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   13
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   12
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   11
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   10
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   9
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   8
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   7
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   6
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid GridFechas4 
         Height          =   975
         Left            =   1200
         TabIndex        =   43
         Top             =   2040
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
         Rows            =   3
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
      Begin MSComCtl2.MonthView MonthView_txt_StartDate_mmddyyyy 
         Height          =   2370
         Left            =   6840
         TabIndex        =   51
         Top             =   960
         Visible         =   0   'False
         Width           =   2595
         _ExtentX        =   4577
         _ExtentY        =   4180
         _Version        =   393216
         ForeColor       =   -2147483630
         BackColor       =   8421504
         Appearance      =   1
         MonthBackColor  =   12632256
         StartOfWeek     =   169148417
         TitleBackColor  =   14737632
         TitleForeColor  =   8421504
         TrailingForeColor=   16777215
         CurrentDate     =   39083
         MinDate         =   36526
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1200
         TabIndex        =   52
         Top             =   1080
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
         Rows            =   3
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
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6000
         Left            =   0
         TabIndex        =   53
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   10583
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
         MouseIcon       =   "AVANCESPROD.frx":F272
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6000
         Left            =   0
         Picture         =   "AVANCESPROD.frx":F3D4
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   10080
      Picture         =   "AVANCESPROD.frx":2BFA0
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   29
      Top             =   720
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   8880
      Picture         =   "AVANCESPROD.frx":2C2AA
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   28
      Top             =   720
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "AVANCESPROD.frx":2C7ED
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   41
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
            TextSave        =   "27/07/2011"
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
            TextSave        =   "05:42 p.m."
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
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Left            =   5400
      OleObjectBlob   =   "AVANCESPROD.frx":2CA21
      TabIndex        =   68
      Top             =   240
      Width           =   3375
   End
   Begin ACTIVESKINLibCtl.SkinLabel LSalida 
      Height          =   255
      Left            =   5430
      OleObjectBlob   =   "AVANCESPROD.frx":2CABB
      TabIndex        =   71
      Top             =   960
      Width           =   1455
   End
   Begin ACTIVESKINLibCtl.SkinLabel LAyuda 
      Height          =   495
      Left            =   6720
      OleObjectBlob   =   "AVANCESPROD.frx":2CB35
      TabIndex        =   72
      Top             =   1200
      Width           =   2055
   End
   Begin MSComCtl2.DTPicker DT2 
      Height          =   255
      Left            =   3720
      TabIndex        =   73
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
      Format          =   169148417
      CurrentDate     =   39083
      MinDate         =   39083
   End
   Begin ACTIVESKINLibCtl.SkinLabel LEntrada 
      Height          =   255
      Left            =   5280
      OleObjectBlob   =   "AVANCESPROD.frx":2CBE9
      TabIndex        =   74
      Top             =   960
      Width           =   1695
   End
   Begin VB.Label LPedido 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   3450
      TabIndex        =   80
      Top             =   1110
      Width           =   1455
   End
   Begin VB.Label LMaquilero 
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
      Left            =   3450
      TabIndex        =   78
      Top             =   1110
      Width           =   975
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   8880
      TabIndex        =   63
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   2520
      TabIndex        =   62
      Top             =   0
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Image Image7 
      Height          =   975
      Left            =   120
      Picture         =   "AVANCESPROD.frx":2CC71
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2235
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
      TabIndex        =   30
      Top             =   360
      Width           =   855
   End
End
Attribute VB_Name = "AvancesProduc"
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
Private Declare Function GetSystemDirectory Lib "kernel32" Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, ByVal nSize As Long) As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const CB_FINDSTRING = &H14C
Private Const CB_ERR = (-1)
Private m_bEditFromCode As Boolean
Dim objAccess As Access.Application
Dim mi_comando As Command
'ist141009 Dim mi_conexion As Connection
'ist141009 Dim mi_recordset As Recordset
'ist141009 Dim rst As Recordset
Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim rst As ADODB.Recordset

Dim Query As String
Dim registro As Integer, Alterar As Integer, Salir As Integer
Dim objeto
Private sFicDatos As String         ' Fichero con los datos del grid
Const cNuevaFila As String = ">>*"  ' Para indicar que es una nueva fila
Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)
Private LastRow As Long             ' La última fila en que se editó en el grid2
Private LastCol As Long             ' La última columna en que se editó en el grid2
Dim NoPedido As String
Dim nohay As Integer, nohay1 As Integer, nohay2 As Integer
Dim RegTot As Double
Private FechaEscogida As String
Dim stringfecha1 As String

Private Sub cboSProceso_Change()
   
 If Len(cboSProceso.Text) > 1 Then
        cboSProceso.Text = Left$(cboSProceso.Text, 1)
        cboSProceso.SelStart = Len(cboSProceso.Text)
    End If
End Sub

Private Sub cboSProceso_KeyDown(KeyCode As Integer, Shift As Integer)
  
 If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        cboSProceso_Validate (False)
        If nohay1 = 0 Then
            EditKeyCode Grid2, cboSProceso, KeyCode, Shift
        End If
        
    Else
        EditKeyCode Grid2, cboSProceso, KeyCode, Shift
    End If
End Sub

Private Sub cboSProceso_KeyPress(KeyAscii As Integer)
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii = 8 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
           'CONVERTIR A MAYUSCULAS
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        Else
            KeyAscii = 0
        End If
    End If
End Sub

Private Sub cboSProceso_Validate(Cancel As Boolean)
  nohay1 = 0
'    If Trim(cboSProceso) = "" Then
'        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & _
'        "          P = Proceso" & vbCrLf & _
'        "          T = Terminado", vbCritical, "Uniformes Altima"
'        cboSProceso.SetFocus
'            nohay1 = 1
'            If cboSProceso.Visible = True Then
'              '  KeepFocus = True
'            End If

   If Trim(cboSProceso) = "" Or Trim(cboSProceso) = "P" Or Trim(cboSProceso) = "T" Then
        nohay1 = 0
   Else
        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & _
        "          P = Proceso" & vbCrLf & _
        "          T = Terminado", vbCritical, "Uniformes Altima"
        cboSProceso.SetFocus
        nohay1 = 1
        If cboSProceso.Visible = True Then
           ' KeepFocus = True
        End If
   End If
End Sub

Private Sub Check1_Click()
    If Check1.value = 1 Then
        Check2.value = 0
        Check2.Enabled = False
        LEntrada.Visible = False
        LSalida.Visible = True
    Else
        Check2.value = 0
        Check2.Enabled = True
        LEntrada.Visible = False
        LSalida.Visible = True
    End If
    
End Sub

Private Sub Check2_Click()
    If Check2.value = 1 Then
        Check1.value = 0
        Check1.Enabled = False
        LEntrada.Visible = True
        LSalida.Visible = False
        
    Else
        Check1.value = 0
        Check1.Enabled = True
        LEntrada.Visible = False
        LSalida.Visible = True
        
    End If
    
End Sub

Private Sub chkFecha_Click()
    
    If chkFecha.value = 1 Then
       chkTodo.Enabled = False
       Text7.Locked = True
       Text7 = ""
       
    Else
       chkTodo.Enabled = True
       Text7.Locked = False
       Text7 = ""
    End If
    
    
End Sub
Private Sub chkTodo_Click()

    If chkTodo.value = 1 Then
       chkFecha.Enabled = False
       Text7.Locked = True
       Text7 = ""
    Else
       chkFecha.Enabled = True
       Text7.Locked = False
       Text7 = ""
    End If
    
End Sub

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
    se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub

'Private Sub Command1_Click()
'
'
'    Dim cadena As String
'    Dim i As Integer
'    Dim cadenacompuesta As String
'    Dim cadenanumeros As String
'
'    cadena = InputBox("dame la cadena")
'    cadenanumeros = ""
'    For i = 1 To Len(cadena)
'
'        cadenacompuesta = Mid(cadena, i, 1)
'
'        If IsNumeric(cadenacompuesta) Then
'            cadenanumeros = cadenanumeros + cadenacompuesta
'
'        End If
'    Next
'
'    MsgBox cadena & vbCrLf & vbCrLf & _
'    cadenanumeros
'
'
'End Sub

Private Sub ComboProcesos_Click()
    If ComboProcesos = "Prod. Term." Then
        LEntrada.Visible = True
        LSalida.Visible = False
        CboMaquilero.Visible = False
        LMaquilero.Visible = False
        LPedido.Visible = True
        txtPedido.Visible = True
        Check1.Visible = False
        Check2.Visible = False
        optFiltro(0).Visible = False
        optFiltro(1).Visible = False
    
    ElseIf ComboProcesos = "Confección" Then
        LEntrada.Visible = False
        LSalida.Visible = True
        LlenaComboMaquilero
        CboMaquilero.Visible = False
        LMaquilero.Visible = False
        LPedido.Visible = False
        txtPedido.Visible = False
        Check1.Visible = True
        Check2.Visible = True
        optFiltro(0).Visible = True
        optFiltro(1).Visible = True
        
    Else
        LSalida.Visible = True
        LEntrada.Visible = False
        CboMaquilero.Visible = False
        LMaquilero.Visible = False
        LPedido.Visible = False
        txtPedido.Visible = False
        Check1.Visible = False
        Check2.Visible = False
        optFiltro(0).Visible = False
        optFiltro(1).Visible = False
    End If
End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    
    'mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\Documents and Settings\cemm\Mis documentos\Altima\sistema altima\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"

    'ist141009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist141009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)

    'mi_conexion.Close
    'Set mi_conexion = Nothing
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Avances de Producción"
    Alterar = 0
    LlenaComboProcesos
    'llenaflitros
    Grid2.Enabled = False
    Grid2.Visible = False
    'Frame2.Visible = False
    ' Frame3.Visible = False
    Text1.Text = ""
    TextOrigen.Text = ""
    Grid4.Enabled = False
    LAyuda.Visible = False
    
    If oUsuario.DepartamentoId = 4 Then  'Almacen P.T
        LEntrada.Visible = True
        LSalida.Visible = False
    Else
        LSalida.Visible = True
        LEntrada.Visible = False
    End If
    
    CboMaquilero.Visible = False
    LMaquilero.Visible = False
    LPedido.Visible = False
    txtPedido.Visible = False
    Check1.Visible = False
    Check2.Visible = False
    optFiltro(0).Visible = False
    optFiltro(1).Visible = False
    
    Grid4.Visible = False
    Text1.MaxLength = 4
    cmdModificar.Enabled = False

    With CboStatus
        .AddItem "F"
        .AddItem "P"
        .AddItem "C"
    End With
     
    With cboSProceso
        .AddItem " "
        .AddItem "P"
        .AddItem "T"
    End With
    
    OcultarControles   'Instrucción de Procedimiento
    CabeceraGrid       'Instrucción de Procedimiento
   

   
End Sub

Private Sub Form_Resize()
'Vuelve a reajustar cada control de acuerdo & _
    a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set AvancesProduc = Nothing
End Sub
Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 21                  ' Número de columnas, contando la cabecera
        .Rows = 30                   ' Número de filas, contando la cabecera
  
        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "DATOS GENERALES"
        .TextMatrix(0, 4) = "DATOS GENERALES"
        .TextMatrix(0, 5) = "DATOS GENERALES"
        .TextMatrix(0, 6) = "DATOS GENERALES"
        .TextMatrix(0, 7) = "TELA"
        .TextMatrix(0, 8) = "TELA"
        .TextMatrix(0, 9) = "TELA"
        .TextMatrix(0, 10) = " "
        
        If ComboProcesos = "Confección" Then
            .TextMatrix(0, 11) = "SALIDAS"
            .TextMatrix(0, 12) = "SALIDAS"
            .TextMatrix(0, 13) = "SALIDAS"
            .TextMatrix(0, 14) = "ENTRADAS"
            .TextMatrix(0, 15) = "ENTRADAS"
        
        Else
            .TextMatrix(0, 11) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 12) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 13) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 14) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 15) = UCase(ComboProcesos.Text)
        End If
        
        .TextMatrix(0, 16) = " "
        .TextMatrix(0, 17) = "ST."
        .TextMatrix(0, 18) = " "
        .TextMatrix(0, 19) = "ENTREGA"
        .TextMatrix(0, 20) = "TIEMPO"
        .ColWidth(0) = 700          ' El ancho de la columna 0
        .ColWidth(1) = 2000
        .ColWidth(2) = 0
        .ColWidth(3) = 2800
        .ColWidth(4) = 700
        .ColWidth(5) = 900
        .ColWidth(6) = 800
        .ColWidth(7) = 800
        .ColWidth(8) = 2200
        .ColWidth(9) = 600
        .ColWidth(10) = 900
        
        If ComboProcesos.Text = "Prod. Term." Then
        
            .ColWidth(11) = 0
            .ColWidth(12) = 0
            
        Else
            .ColWidth(11) = 1250
            .ColWidth(12) = 1250
        End If
        
        .ColWidth(13) = 1900
        
        If TextOrigen.Text = "Externo" Then
            .ColWidth(14) = 1350
            .ColWidth(15) = 1350
        Else
            .ColWidth(14) = 0
            .ColWidth(15) = 0
        End If
        
        .ColWidth(16) = 2800
        .ColWidth(17) = 900
        .ColWidth(18) = 900
        .ColWidth(19) = 1250
        .ColWidth(20) = 900

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Sec."
        .TextMatrix(1, 1) = "NoPedido"
        .TextMatrix(1, 2) = "Consec"
        .TextMatrix(1, 3) = "Cliente"
        .TextMatrix(1, 4) = "Coord"
        .TextMatrix(1, 5) = "Prenda"
        .TextMatrix(1, 6) = "Modelo"
        .TextMatrix(1, 7) = "Clave"
        .TextMatrix(1, 9) = "St."
        .TextMatrix(1, 8) = Space(13) & "Color"
        .TextMatrix(1, 10) = "Cantidad"
        .TextMatrix(1, 11) = "Fec Plan"
        .TextMatrix(1, 12) = "Fec Real"
        .TextMatrix(1, 13) = "Realizo"
        .TextMatrix(1, 14) = "Fec Plan Rec"
        .TextMatrix(1, 15) = "Fec Real Rec"
        .TextMatrix(1, 16) = "Comentarios"
        .TextMatrix(1, 17) = "Proceso"
        .TextMatrix(1, 18) = "Program"
        .TextMatrix(1, 19) = "Pedido"
        .TextMatrix(1, 20) = "Corte"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        '.ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignLeftCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignCenterCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .ColAlignment(14) = flexAlignCenterCenter
        .ColAlignment(15) = flexAlignCenterCenter
        .ColAlignment(16) = flexAlignLeftCenter
        .ColAlignment(17) = flexAlignCenterCenter
        .ColAlignment(18) = flexAlignCenterCenter
        .ColAlignment(19) = flexAlignCenterCenter
        .ColAlignment(20) = flexAlignCenterCenter
        .Redraw = True

    End With
End Sub

Private Sub Frame2_DragDrop(Source As Control, x As Single, y As Single)
'If chkTodo.Value = 1 Then
End Sub

Private Sub Grid2_DblClick()

    If Grid2.Col = 0 Then
       MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    'ElseIf Grid2.Col = 9 Then
        'MSFlexGridEdit Grid2, CboStatus, 32 ' Simula un espacio.
    'ElseIf Grid2.Col = 11 Then
        'MSFlexGridEdit Grid2, txt_FechaPlan, 32 ' Simula un espacio.
    ElseIf Grid2.Col = 12 Then
        MSFlexGridEdit Grid2, txt_FechaReal, 32 ' Simula un espacio.
    ElseIf Grid2.Col = 13 Then
        MSFlexGridEdit Grid2, Text5, 32  ' Simula un espacio.
    ElseIf Grid2.Col = 14 Then
        If ComboProcesos = "Prod. Term." Then
        
        Else
            MSFlexGridEdit Grid2, txt_FechaPlan, 32 ' Simula un espacio.
        End If
    ElseIf Grid2.Col = 15 Then
        MSFlexGridEdit Grid2, txt_FechaReal, 32 ' Simula un espacio.
    ElseIf Grid2.Col = 16 Then
        MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
    ElseIf Grid2.Col = 17 Then
        If Alterar = 0 Then
            If ComboProcesos = "Confección" Then
            Else
                MSFlexGridEdit Grid2, cboSProceso, 32 ' Simula un espacio.
            End If
        End If
'    ElseIf Grid2.Col = 15 Then
'        MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
'        If Grid2.TextMatrix(Grid2.Row, Grid2.Col) <> "" Then
'        End If
    End If
End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)

    If Grid2.Col = 0 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
           MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
'    ElseIf Grid2.Col = 9 Then
'        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'        ElseIf KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
'            MSFlexGridEdit Grid2, CboStatus, KeyAscii
'        End If
    
    ElseIf Grid2.Col = 17 Then
    
        If Alterar = 0 Then
            If ComboProcesos = "Confección" Then
            Else
                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                ElseIf KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 84 Or KeyAscii = 80 Or KeyAscii = 112 Or KeyAscii = 116 Then
                    MSFlexGridEdit Grid2, cboSProceso, KeyAscii
                End If
            End If
        End If
        
'    ElseIf Grid2.Col = 11 Then
'        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'        Else
'            MSFlexGridEdit Grid2, txt_FechaPlan, KeyAscii
'        End If
    
    ElseIf Grid2.Col = 12 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
            MSFlexGridEdit Grid2, txt_FechaReal, KeyAscii
        End If
    
'    ElseIf Grid2.Col = 10 Then
'        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'        Else
'        If Grid2.TextMatrix(Grid2.Row, Grid2.Col) <> "" Then
'        End If
'            MSFlexGridEdit Grid2, Text4, KeyAscii
'        End If
'
    ElseIf Grid2.Col = 13 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

        Else
            MSFlexGridEdit Grid2, Text5, KeyAscii
        End If
    
    ElseIf Grid2.Col = 14 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
            If ComboProcesos = "Prod. Term." Then
        
            Else
        
                MSFlexGridEdit Grid2, txt_FechaPlan, KeyAscii
            
            End If
        End If
    
    ElseIf Grid2.Col = 15 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
            MSFlexGridEdit Grid2, txt_FechaReal, KeyAscii
        End If
    
    ElseIf Grid2.Col = 16 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

        Else
            MSFlexGridEdit Grid2, Text6, KeyAscii
        End If
    End If
End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)
    'copiar y pegar en un flexgrid
    Dim s As String
    Dim i As Integer, J As Integer
    'Dim a As Integer, b As Integer

    Select Case KeyCode

      Case vbKeyC And Shift = 2 ' Control + C
        s = ""
        With Grid2
            'almacenamos la region seleecionada a un string
            'para que funcione en el formato del grid las colummas
            'van separadas por tab's y los renglones por CrLf
            For i = .ROW To .RowSel
                For J = .Col To .ColSel
                    If J > .Col Then s = s & vbTab
                    s = s & Grid2.TextMatrix(i, J)
                Next J
                s = s & vbCrLf
            Next i
        End With
        Clipboard.Clear
        Clipboard.SetText s
        KeyCode = 0


      Case vbKeyV And Shift = 2 'Control + V
       s = Clipboard.GetText
       s = Replace(s, vbCrLf, vbCr)
       Grid2.Clip = s
       KeyCode = 0


      Case vbKeyX And Shift = 2 'Control + X
        s = ""
         With Grid2
             'almacenamos la region seleecionada a un string
             'para que funcione en el formato de excel las colummas
             'van separadas por tab's y los renglones por CrLf
             For i = .ROW To .RowSel
                 For J = .Col To .ColSel
                     If J > .Col Then s = s & vbTab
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

Private Sub OcultarControles()
    ' Ocultar los controles de edición
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text2.Visible = False
    Text4.Visible = False
    Text5.Visible = False
    Text6.Visible = False
    txt_FechaReal.Visible = False
    txt_FechaPlan.Visible = False
    CboStatus.Visible = False
    cboSProceso.Visible = False
End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, _
Edt As Control, KeyAscii As Integer)

   ' Usar el carácter escrito.
   Select Case KeyAscii

   ' Un espacio significa modificar el texto actual.
   Case 0 To 32
      'TxtEdit.Visible = True
        Edt = MSFlexGrid
        
        If Grid2.Col = 11 Then
            
           
            Edt.SelStart = 1000
        Else
            Edt.SelStart = 1000
        End If
          
        If Grid2.Col = 12 Then
            
            
            Edt.SelStart = 1000
        Else
            Edt.SelStart = 1000
        End If
        
        If Grid2.Col = 14 Then
            
            
            Edt.SelStart = 1000
        Else
            Edt.SelStart = 1000
        End If
          
        If Grid2.Col = 15 Then
            
            
            Edt.SelStart = 1000
        Else
            Edt.SelStart = 1000
        End If
          
   ' Otro carácter reemplaza el texto actual.
   Case Else

        If Grid2.Col = 0 Then

            If KeyAscii <> 39 Then
                Edt = UCase(Chr(KeyAscii))
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
            End If
        
        ElseIf Grid2.Col = 9 Then
            If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
                'TxtEdit.Visible = True
                Edt = UCase(Chr(KeyAscii))
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 17 Then
                       
            If KeyAscii = 8 Or KeyAscii = 84 Or KeyAscii = 80 Or KeyAscii = 112 Or KeyAscii = 116 Then
                'TxtEdit.Visible = True
                Edt = UCase(Chr(KeyAscii))
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If

        ElseIf Grid2.Col = 11 Then
            If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            'If KeyAscii <> 39 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
                
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 12 Then
            If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            'If KeyAscii <> 39 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
                
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 14 Then
            If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            'If KeyAscii <> 39 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
            
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 15 Then
            If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            'If KeyAscii <> 39 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
                
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 17 Then
            If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 13 Then
            'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            If KeyAscii <> 39 Then
                'TxtEdit.Visible = True
                Edt = UCase(Chr(KeyAscii))
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        
        ElseIf Grid2.Col = 16 Then
            'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            If KeyAscii <> 39 Then
                'TxtEdit.Visible = True
                Edt = Chr(KeyAscii)
                Edt.SelStart = 1
            Else
                KeyAscii = 0
                Exit Sub
                'Edt = Chr(KeyAscii)
                'Edt.SelStart = 1
            End If
        End If

   End Select

   ' Mostrar Edt en la posición correcta.
   If Grid2.Col = 9 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
        Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
   
   ElseIf Grid2.Col = 17 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
        Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2

   ElseIf Grid2.Col = 11 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
        MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
        MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
        MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
   
   ElseIf Grid2.Col = 12 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
        MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
        MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
        MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        
    ElseIf Grid2.Col = 14 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
        MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
        MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
        MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
   
   ElseIf Grid2.Col = 15 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
        MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
        MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
        MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    
   Else
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
        MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
        MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
        MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
   End If
    
   Edt.Visible = True
   ' Y hacer que funcione.
   Edt.SetFocus

End Sub

Private Sub CboStatus_KeyPress(KeyAscii As Integer)
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii = 8 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
           'CONVERTIR A MAYUSCULAS
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        Else
            KeyAscii = 0
        End If
    End If
End Sub

Private Sub optFiltro_Click(Index As Integer)
  If optFiltro(0).value Then
    LPedido.Visible = True
    txtPedido.Visible = True
    LMaquilero.Visible = False
    CboMaquilero.Visible = False
    CboMaquilero.Text = ""
    If Check2.value = vbChecked Then
      
    Else
      
    End If
  Else
    LPedido.Visible = False
    txtPedido.Visible = False
    LMaquilero.Visible = True
    CboMaquilero.Visible = True
    txtPedido.Text = ""
    
  End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii <> 39 Then
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
End Sub

Sub CboStatus_KeyDown(KeyCode As Integer, _
Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        CboStatus_Validate (False)
        If nohay1 = 0 Then
            EditKeyCode Grid2, CboStatus, KeyCode, Shift
        End If
    Else
        EditKeyCode Grid2, CboStatus, KeyCode, Shift
    End If
End Sub

Private Sub CboStatus_Change()
    If Len(CboStatus.Text) > 1 Then
        CboStatus.Text = Left$(CboStatus.Text, 1)
        CboStatus.SelStart = Len(CboStatus.Text)
    End If
End Sub

Private Sub CboStatus_Validate(KeepFocus As Boolean)
    nohay1 = 0
    If Trim(CboStatus) = "" Then
        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & _
        "          F = Faltante" & vbCrLf & _
        "          P = Parcial" & vbCrLf & _
        "          C = Completo", vbCritical, "Uniformes Altima"
        CboStatus.SetFocus
            nohay1 = 1
            If CboStatus.Visible = True Then
                KeepFocus = True
            End If

    ElseIf Trim(CboStatus) = "F" Or Trim(CboStatus) = "P" Or Trim(CboStatus) = "C" Then
        nohay1 = 0
    Else
        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & _
        "          F = Faltante" & vbCrLf & _
        "          P = Parcial" & vbCrLf & _
        "          C = Completo", vbCritical, "Uniformes Altima"
        CboStatus.SetFocus
        nohay1 = 1
        If CboStatus.Visible = True Then
            KeepFocus = True
        End If
    End If
End Sub

Sub Text2_KeyDown(KeyCode As Integer, _
Shift As Integer)
   EditKeyCode Grid2, Text2, KeyCode, Shift
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
  If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)
    ' Elimina los retornos para quitar los pitidos.
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii <> 39 Then 'KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        Else
            KeyAscii = 0
        End If
    End If
End Sub

Sub Text5_KeyDown(KeyCode As Integer, _
Shift As Integer)
   EditKeyCode Grid2, Text5, KeyCode, Shift
End Sub

Sub EditKeyCode(MSFlexGrid As Control, Edt As _
Control, KeyCode As Integer, Shift As Integer)

   ' Procesamiento del control de edición estándar.
   Select Case KeyCode

   Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
      Edt.Visible = False
      MSFlexGrid.SetFocus

   Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
      MSFlexGrid.SetFocus
        
   Case 38      ' Arriba.
      MSFlexGrid.SetFocus
      DoEvents
      If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
         MSFlexGrid.ROW = MSFlexGrid.ROW - 1
      End If

   Case 40      ' Abajo.
      MSFlexGrid.SetFocus
      DoEvents
      If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
         MSFlexGrid.ROW = MSFlexGrid.ROW + 1
      End If

    Case 37     ' Siguiente.
      MSFlexGrid.SetFocus
      DoEvents
      If MSFlexGrid.Col > MSFlexGrid.FixedCols Then
         MSFlexGrid.Col = MSFlexGrid.Col - 1
      End If

   Case 39      ' Anterior.
      MSFlexGrid.SetFocus
      DoEvents
      If MSFlexGrid.Col < MSFlexGrid.Cols - 1 Then
         MSFlexGrid.Col = MSFlexGrid.Col + 1
      End If

   End Select
End Sub
Sub grid2_GotFocus()
    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    
    ElseIf Text4.Visible = True Then
        Grid2 = Text4
        Text4.Visible = False
    
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    
    ElseIf Text6.Visible = True Then
        Grid2 = Text6
        Text6.Visible = False
    
    ElseIf txt_FechaReal.Visible = True Then
        Grid2 = txt_FechaReal
        txt_FechaReal.Visible = False
    
    ElseIf txt_FechaPlan.Visible = True Then
        Grid2 = txt_FechaPlan
        txt_FechaPlan.Visible = False
    
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    
    ElseIf cboSProceso.Visible = True Then
        Grid2 = cboSProceso
        cboSProceso.Visible = False
    Else
        If Text2.Visible = False Then
            Exit Sub
        ElseIf Text4.Visible = False Then
            Exit Sub
       ElseIf Text5.Visible = False Then
            Exit Sub
       ElseIf Text6.Visible = False Then
            Exit Sub
       ElseIf txt_FechaReal.Visible = False Then
            Exit Sub
       ElseIf txt_FechaPlan.Visible = False Then
            Exit Sub
       ElseIf CboStatus.Visible = False Then
            Exit Sub
       ElseIf cboSProceso.Visible = False Then
            Exit Sub
        End If
    End If
End Sub

Sub grid2_LeaveCell()
    If Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    
    ElseIf Text4.Visible = True Then
        Grid2 = Text4
        Text4.Visible = False
    
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    
    ElseIf Text6.Visible = True Then
        Grid2 = Text6
        Text6.Visible = False
    
    ElseIf txt_FechaReal.Visible = True Then
        Grid2 = txt_FechaReal
        txt_FechaReal.Visible = False
    
    ElseIf txt_FechaPlan.Visible = True Then
        Grid2 = txt_FechaPlan
        txt_FechaPlan.Visible = False
    
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    
    ElseIf cboSProceso.Visible = True Then
        Grid2 = cboSProceso
        cboSProceso.Visible = False
    
    Else
        If Text2.Visible = False Then
            Exit Sub
        ElseIf Text4.Visible = False Then
            Exit Sub
       ElseIf Text5.Visible = False Then
            Exit Sub
       ElseIf Text6.Visible = False Then
            Exit Sub
       ElseIf txt_FechaReal.Visible = False Then
            Exit Sub
       ElseIf txt_FechaPlan.Visible = False Then
            Exit Sub
       ElseIf CboStatus.Visible = False Then
            Exit Sub
      ElseIf cboSProceso.Visible = False Then
            Exit Sub
        End If
    End If
End Sub

Private Sub cmdBuscar_Click()
''Dim Filas As Double
    If ComboProcesos.Text = "" Then
        MsgBox "Seleccione un Proceso del combo", vbCritical, "Uniformes Altima"
        ComboProcesos.SetFocus
    
    ElseIf chkTodo.value = False And chkFecha.value = False And Text7 = "" Then
        MsgBox "Seleccione una opción de busqueda", vbCritical, "Uniformes Altima"
        chkTodo.SetFocus
    
    Else
        
        If Check1.Visible = True Or Check2.Visible = True Then
            
            If Check1.value = 0 And Check2.value = 0 Then
                MsgBox "Seleccione la Salida ó Entrada Maquila", vbCritical, "Uniformes Altima"
                Check1.SetFocus
                Exit Sub
            End If
        End If
        
        If Text1.Text = "" Then
            ComboProcesos_Validate (False)
        End If
        
        If cmdBuscar.Caption <> "Cancelar" Then
        
            'NoPedido = Text1.Text
            'Consulta para traer los datos de acuerdo al No de Pedido
            Set mi_recordset = New ADODB.Recordset
    
'ist141009
'            With mi_recordset
'                  .ActiveConnection = mi_conexion
'                  .CursorLocation = adUseClient
'                  .CursorType = adOpenForwardOnly
'                  .LockType = adLockReadOnly
'                  .Source = "SELECT A.CveProceso, A.NoPedido, PRENDA.TipoPrenda" & _
'                  ", A.Consec, PM.Programa" & _
'                  " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM, TPrendas AS PRENDA" & _
'                  " WHERE P.NoPedido=PM.NoPedido" & _
'                  " AND PM.Modelo=PRENDA.NoPrenda" & _
'                  " AND PM.NoPedido=A.NoPedido" & _
'                  " AND PM.Consec=A.Consec" & _
'                  " AND A.CveProceso=" & Text1.Text & "" & _
'                  " AND P.StatusPedido='P'"
'                  .Open Options:=adCmdText
'            End With
            
            Call usersesion.Consulta("Execute Consulta273 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
            'Si no hay datos
            If mi_recordset.BOF Then
                MsgBox "No hay registros con ese proceso", vbCritical, "Uniformes Altima"
                ComboProcesos.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
            
            
                
                If chkTodo.value = 1 Then
                    CabeceraGrid
                    CargaGridProceso
                ElseIf chkFecha.value = 1 Then
                    CabeceraGrid
                    CargaGridProcesoPendientes
                ElseIf IsDate(Text7) Then
                    stringfecha1 = Format$(DT2, "dd/mm/yyyy")
                    CabeceraGrid
                    CargaGridProcesoFecha
                End If
                
                If Salir = 1 Then
                    'LlenaComboProcesos
                    ComboProcesos.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"
                    Exit Sub

                End If
                
                'Si hay datos
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                'El proceso y programa existe
                ComboProcesos.Locked = True
                cmdModificar.Enabled = True
                chkTodo.Enabled = False
                chkFecha.Enabled = False
                Text7.Locked = True
                Grid2.Enabled = True
                Grid2.Visible = True
                Grid2.SetFocus
            
            End If

        'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            'Se cambia de nombre este botón y la imagen
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            'Cambiar las propiedades de los controles
            Text1.Text = ""
            TextOrigen.Text = ""
           
            ComboProcesos.Locked = False
            LlenaComboProcesos
          
            OcultarControles
            cmdCerrar.Enabled = True
            cmdModificar.Enabled = False
            ComboProcesos.SetFocus
            Grid2.Clear
            Grid2.Enabled = False
            Grid2.Visible = False
            chkTodo.Enabled = True
            chkFecha.Enabled = True
            chkTodo.value = 0
            chkFecha.value = 0
            Text7.Locked = False
            Text7 = ""
            CboMaquilero.Visible = False
            CboMaquilero.Clear
            LMaquilero.Visible = False
            LPedido.Visible = False
            txtPedido.Visible = False
            txtPedido = ""
            Check1.value = 0
            Check2.value = 0
            Check1.Visible = False
            Check2.Visible = False
            optFiltro(0).Visible = False
            optFiltro(1).Visible = False
            
            If oUsuario.DepartamentoId = 4 Then 'Almacen P.T
                LEntrada.Visible = True
                LSalida.Visible = False
            Else
                LEntrada.Visible = False
                LSalida.Visible = True
            End If
            
        End If
    End If
End Sub

Public Sub CargaGridProceso()
'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    Dim Fecha As String, fecha1 As String
    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = New ADODB.Recordset
    
'ist141009
'    mi_recordset.ActiveConnection = mi_conexion
'    mi_recordset.CursorLocation = adUseClient
'    mi_recordset.CursorType = adOpenStatic
'    mi_recordset.LockType = adLockOptimistic
    
    Select Case ComboProcesos
    
    
        Case "Trazo"
            
            'Consulta para traer los datos en orden Trazo
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'            " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " AND P.StatusPedido='P'" & _
'            " ORDER BY A.FecPlaneada, PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta274 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        Case "Corte"
            
            'Consulta para traer los datos en orden Corte
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'            " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " AND P.StatusPedido='P'" & _
'            " ORDER BY A.FecPlaneada, PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta275 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Foleado", "Fusionado", "Fusión y Foleo", "Maquila Fusión", "Maquila Entretelado y Fusionado", "Entretelado"
            
            'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'            " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " AND P.StatusPedido='P'" & _
'            " ORDER BY P.FechaEntrega, C.NomCliente, PM.Modelo, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta276 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Prod. Term."
            
            If txtPedido = "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'                " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE P.NoPedido=PM.NoPedido" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " AND P.StatusPedido='P'" & _
'                " ORDER BY A.FecPlanRec, P.Fechaentrega, A.NoPedido, PM.Coord, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta277 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf txtPedido <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'                " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE P.NoPedido=PM.NoPedido" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " AND P.NoPedido='" & txtPedido.Text & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " ORDER BY A.FecPlanRec, P.Fechaentrega, A.NoPedido, PM.Coord, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta278 " & Text1.Text & ",'" & txtPedido.Text & "'", mi_conexion, mi_recordset, False, False)
                
            End If
            
        Case "Confección"
        
            If Check1.value = 1 And CboMaquilero = "" Then 'Si es Entrada y Maquilero vacío
        
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'                " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE P.NoPedido=PM.NoPedido" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " AND P.StatusPedido='P'" & _
'                " ORDER BY PRENDA.TipoPrenda, P.FechaEntrega, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta279 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf Check1.value = 1 And CboMaquilero <> "" Then 'Si es Entrada y Maquilero tiene texto
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'                " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE P.NoPedido=PM.NoPedido" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " AND A.Realizo='" & CboMaquilero & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " ORDER BY PRENDA.TipoPrenda, P.FechaEntrega, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta280 " & Text1.Text & ",'" & CboMaquilero & "'", mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero = "" Then 'Si es Salida y Maquilero vacío
        
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'                " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE P.NoPedido=PM.NoPedido" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " AND P.StatusPedido='P'" & _
'                " ORDER BY A.Realizo, A.FecPlanRec, PRENDA.TipoPrenda"
                
                Call usersesion.Consulta("Execute Consulta281 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero <> "" Then 'Si es Salida y Maquilero tiene texto
        
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'                " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE P.NoPedido=PM.NoPedido" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " AND A.Realizo='" & CboMaquilero & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " ORDER BY A.Realizo, A.FecPlanRec, PRENDA.TipoPrenda"
                
                Call usersesion.Consulta("Execute Consulta282 " & Text1.Text & ",'" & CboMaquilero & "'", mi_conexion, mi_recordset, False, False)
            
            End If
            
        Case Else
    
            'Consulta para traer los datos en orden Administrador
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso " & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp, A.FecPlanRec, A.FecRealRec" & _
'            " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " AND P.StatusPedido='P'" & _
'            " ORDER BY PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta283 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    End Select
            
'ist141009    mi_recordset.Open Options:=adCmdText
    

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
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
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "PrendasTotales"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "StatusProceso"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecPlaneada"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label1.DataSource = mi_recordset
    Label1.DataField = "NoPedidoEsp"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "FecPlanRec"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "FecRealRec"
    Set Label35.DataSource = mi_recordset
    Label35.DataField = "TiempoProceso"
    
    If mi_recordset.RecordCount = 0 Then
        Salir = 1
    Else
        Grid2.Rows = mi_recordset.RecordCount + 2
        Salir = 0
    End If
    
    i = 2
    While Not mi_recordset.EOF
                    
        If IsDate(mi_recordset("FecPlaneada").value) Then
            Fecha = Format$(mi_recordset("FecPlaneada").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 11) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 12) = ""
        End If
        
        If IsDate(mi_recordset("FecPlanRec").value) Then
            fecha2 = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 14) = ""
        End If
        
        If IsDate(mi_recordset("FecRealRec").value) Then
            fecha3 = Format$(mi_recordset("FecRealRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 15) = ""
        End If
        
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4 & "," & Label1 'NoPedido y especiales
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label3  'Coord
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Prenda
        Grid2.TextMatrix(i, 6) = Label31  'Modelo
        Grid2.TextMatrix(i, 7) = Label16  'Clave
        Grid2.TextMatrix(i, 8) = Label17  'Color
        Grid2.TextMatrix(i, 9) = Label18  'Status tela
        Grid2.TextMatrix(i, 10) = Label32  'Prenda totalaes Cantidad
      
   
      If Label21 = "01/01/1900" Then
         Grid2.TextMatrix(i, 11) = ""
        Else
         Grid2.TextMatrix(i, 11) = Label21  'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 12) = Label33  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 13) = Label34 'realizo
        If Grid2.TextMatrix(i, 13) = "." Then
             Grid2.TextMatrix(i, 13) = ""
        End If
        
        If Label8 = "01/01/1900" Then
            Grid2.TextMatrix(i, 14) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 14) = Label8  'Fecha real
        
        End If
        
        If Label30 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 15) = Label30  'Fecha real
        
        End If
        
        
        Grid2.TextMatrix(i, 16) = Label20  'comentarios
        If Grid2.TextMatrix(i, 16) = "." Then
             Grid2.TextMatrix(i, 16) = ""
        End If
          
        Grid2.TextMatrix(i, 17) = Label19   'status proceso
          If Grid2.TextMatrix(i, 17) = "." Then
             Grid2.TextMatrix(i, 17) = ""
          End If
        Grid2.TextMatrix(i, 18) = Label22  'programa
          If Grid2.TextMatrix(i, 18) = "." Then
             Grid2.TextMatrix(i, 18) = ""
          End If
          
        Grid2.TextMatrix(i, 19) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        
        Grid2.TextMatrix(i, 20) = mi_recordset("TiempoProceso").value  'TiempoProceso
        
        If i Mod 2 <> 0 Then
            Dim r As Integer, c As Integer

            'Impar
            r = i
            c = 0
            Grid2.ROW = r: Grid2.Col = c: Grid2.ColSel = Grid2.Cols - 1
            Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
        Else
            'Par
        End If

        mi_recordset.MoveNext
        i = i + 1
    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing

End Sub

Public Sub CargaGridProcesoPendientes()
'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    Dim Fecha As String, fecha1 As String
    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = New ADODB.Recordset
    
'ist141009
'    mi_recordset.ActiveConnection = mi_conexion
'    mi_recordset.CursorLocation = adUseClient
'    mi_recordset.CursorType = adOpenStatic
'    mi_recordset.LockType = adLockOptimistic
    
    Select Case ComboProcesos
    
    
        Case "Trazo"
            
            'Consulta para traer los datos en orden Trazo
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.Realizo ='.' " & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY A.FecPlaneada, PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta284 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        Case "Corte"
            
            'Consulta para traer los datos en orden Corte
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.FecReal =#01/01/1900#" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY A.FecPlaneada, PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta285 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Foleado", "Fusionado", "Fusión y Foleo", "Maquila Fusión", "Maquila Entretelado y Fusionado", "Entretelado"
            
            'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.Realizo ='.' " & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY P.FechaEntrega, C.NomCliente, PM.Modelo, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta286 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Prod. Term."
            
            If txtPedido = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecRealRec=#01/01/1900#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.FecPlanRec, P.Fechaentrega, A.NoPedido, PM.Coord, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta287 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf txtPedido <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecRealRec=#01/01/1900#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.NoPedido='" & txtPedido.Text & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.FecPlanRec, P.Fechaentrega, A.NoPedido, PM.Coord, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta288 '" & txtPedido.Text & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            End If
            
        Case "Confección"
        
            If Check1.value = 1 And CboMaquilero = "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.Realizo ='.' " & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY PRENDA.TipoPrenda, P.FechaEntrega, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta289 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check1.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.Realizo='" & CboMaquilero & "'" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY PRENDA.TipoPrenda, P.FechaEntrega, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta290 '" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecRealRec =#01/01/1900# " & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND A.Realizo<>'.'" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.Realizo, A.FecPlanRec, PRENDA.TipoPrenda, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta291 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'ist141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.Realizo='" & CboMaquilero & "'" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND A.FecRealRec=#01/01/1900#" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.Realizo, A.FecPlanRec, PRENDA.TipoPrenda, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta292 '" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            End If
            
        Case Else
    
            'Consulta para traer los datos en orden Administrador
'ist141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.Realizo ='.' " & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY PM.Programa, A.Secuencia, A.Consec, A.FecReal"
            
            Call usersesion.Consulta("Execute Consulta293 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    End Select
            
'ist141009    mi_recordset.Open Options:=adCmdText
    

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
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
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "PrendasTotales"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "StatusProceso"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecPlaneada"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label1.DataSource = mi_recordset
    Label1.DataField = "NoPedidoEsp"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "FecPlanRec"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "FecRealRec"
    Set Label35.DataSource = mi_recordset
    Label35.DataField = "TiempoProceso"
    
    If mi_recordset.RecordCount = 0 Then
        Salir = 1
    Else
        Grid2.Rows = mi_recordset.RecordCount + 2
        Salir = 0
    End If
    

    i = 2
    While Not mi_recordset.EOF
                
        If IsDate(mi_recordset("FecPlaneada").value) Then
            Fecha = Format$(mi_recordset("FecPlaneada").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 11) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 12) = ""
        End If
                
        If IsDate(mi_recordset("FecPlanRec").value) Then
            fecha2 = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 14) = ""
        End If
        
        If IsDate(mi_recordset("FecRealRec").value) Then
            fecha3 = Format$(mi_recordset("FecRealRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 15) = ""
        End If
                
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4 & "," & Label1 'NoPedido y especiales
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label3  'Coord
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Prenda
        Grid2.TextMatrix(i, 6) = Label31  'Modelo
        Grid2.TextMatrix(i, 7) = Label16  'Clave
        Grid2.TextMatrix(i, 8) = Label17  'Color
        Grid2.TextMatrix(i, 9) = Label18  'Status tela
        Grid2.TextMatrix(i, 10) = Label32  'Prenda totalaes Cantidad
      
   
      If Label21 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""
        Else
            Grid2.TextMatrix(i, 11) = Label21 'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 12) = Label33  'Fecha real
        End If
        
        If Label8 = "01/01/1900" Then
            Grid2.TextMatrix(i, 14) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 14) = Label8  'Fecha real
        
        End If
        
        If Label30 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 15) = Label30  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 13) = Label34  'status proceso
        If Grid2.TextMatrix(i, 13) = "." Then
             Grid2.TextMatrix(i, 13) = ""
        End If
        Grid2.TextMatrix(i, 16) = Label20  'programa
        If Grid2.TextMatrix(i, 16) = "." Then
             Grid2.TextMatrix(i, 16) = ""
        End If
        Grid2.TextMatrix(i, 17) = Label19   'realizo
          If Grid2.TextMatrix(i, 17) = "." Then
             Grid2.TextMatrix(i, 17) = ""
        End If
        Grid2.TextMatrix(i, 18) = Label22  'comentarios
          If Grid2.TextMatrix(i, 18) = "." Then
             Grid2.TextMatrix(i, 18) = ""
          End If
         
        Grid2.TextMatrix(i, 19) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        
        Grid2.TextMatrix(i, 20) = mi_recordset("TiempoProceso").value  'TiempoProceso
 
        If i Mod 2 <> 0 Then
            Dim r As Integer, c As Integer

            'Impar
            r = i
            c = 0
            Grid2.ROW = r: Grid2.Col = c: Grid2.ColSel = Grid2.Cols - 1
            Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
        Else
            'Par
        End If

        mi_recordset.MoveNext
        i = i + 1
    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing

End Sub

Public Sub CargaGridProcesoFecha()
'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    Dim Fecha As String, fecha1 As String
    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = New ADODB.Recordset
    
'IST141009
'    mi_recordset.ActiveConnection = mi_conexion
'    mi_recordset.CursorLocation = adUseClient
'    mi_recordset.CursorType = adOpenStatic
'    mi_recordset.LockType = adLockOptimistic
    
    Select Case ComboProcesos
    
    
        Case "Trazo"
            
            'Consulta para traer los datos en orden Trazo
'IST141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.FecReal =#" & stringfecha1 & "#" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY A.FecPlaneada, PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta294 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        Case "Corte"
            
            'Consulta para traer los datos en orden Corte
'IST141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.FecReal =#" & stringfecha1 & "#" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY A.FecPlaneada, PM.Programa, A.Secuencia, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta295 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Foleado", "Fusionado", "Fusión y Foleo", "Maquila Fusión", "Maquila Entretelado y Fusionado", "Entretelado"
            
            'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.FecReal =#" & stringfecha1 & "#" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY P.FechaEntrega, C.NomCliente, PM.Modelo, A.Consec"
            
            Call usersesion.Consulta("Execute Consulta296 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Prod. Term."
            
            If txtPedido = "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecPlanRec =#" & stringfecha1 & "#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.FecPlanRec, A.Realizo, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta297 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf txtPedido <> "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecPlanRec =#" & stringfecha1 & "#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.NoPedido='" & txtPedido.Text & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.FecPlanRec, A.Realizo, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta298 '" & Format(stringfecha1, "yyyymmdd") & "','" & txtPedido.Text & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            End If
            
        Case "Confección"
        
            If Check1.value = 1 And CboMaquilero = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecReal =#" & stringfecha1 & "#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY PRENDA.TipoPrenda, P.FechaEntrega, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta299 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf Check1.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecReal =#" & stringfecha1 & "#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND A.Realizo='" & CboMaquilero & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY PRENDA.TipoPrenda, P.FechaEntrega, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta300 '" & Format(stringfecha1, "yyyymmdd") & "','" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecPlanRec =#" & stringfecha1 & "#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.Realizo, A.FecPlanRec, PRENDA.TipoPrenda, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta301 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
'IST141009
'                mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'                ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'                ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'                ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'                " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'                " WHERE A.FecPlanRec =#" & stringfecha1 & "#" & _
'                " AND PM.CveTela=T.CveTela" & _
'                " AND PM.NoPedido=A.NoPedido" & _
'                " AND PM.Modelo=PRENDA.NoPrenda" & _
'                " AND P.Numcliente=C.NumCliente" & _
'                " AND PM.Consec=A.Consec" & _
'                " AND P.NoPedido=PM.NoPedido" & _
'                " AND A.Realizo='" & CboMaquilero & "'" & _
'                " AND P.StatusPedido='P'" & _
'                " AND A.CveProceso=" & Text1.Text & "" & _
'                " ORDER BY A.FecPlanRec, PRENDA.TipoPrenda, A.Consec"
                
                Call usersesion.Consulta("Execute Consulta302 '" & Format(stringfecha1, "yyyymmdd") & "','" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            End If
            
        Case Else
    
            'Consulta para traer los datos en orden Administrador
'IST141009
'            mi_recordset.Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido, P.FechaEntrega" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela, A.TiempoProceso" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C, TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE A.FecReal =#" & stringfecha1 & "#" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND P.NoPedido=PM.NoPedido" & _
'            " AND P.StatusPedido='P'" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " ORDER BY PM.Programa, A.Secuencia, A.Consec, A.FecReal"
            
            Call usersesion.Consulta("Execute Consulta303 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    End Select
            
'    mi_recordset.Open Options:=adCmdText
    

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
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
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "PrendasTotales"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "StatusProceso"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecPlaneada"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label1.DataSource = mi_recordset
    Label1.DataField = "NoPedidoEsp"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "FecPlanRec"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "FecRealRec"
    Set Label35.DataSource = mi_recordset
    Label35.DataField = "TiempoProceso"
    
    If mi_recordset.RecordCount = 0 Then
        Salir = 1
    Else
        Grid2.Rows = mi_recordset.RecordCount + 2
        Salir = 0
    End If
    

    i = 2
    While Not mi_recordset.EOF
                
        If IsDate(mi_recordset("FecPlaneada").value) Then
            Fecha = Format$(mi_recordset("FecPlaneada").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 11) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 12) = ""
        End If
                
        If IsDate(mi_recordset("FecPlanRec").value) Then
            fecha2 = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 14) = ""
        End If
        
        If IsDate(mi_recordset("FecRealRec").value) Then
            fecha3 = Format$(mi_recordset("FecRealRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 15) = ""
        End If
                
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4 & "," & Label1 'NoPedido y especiales
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label3  'Coord
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Prenda
        Grid2.TextMatrix(i, 6) = Label31  'Modelo
        Grid2.TextMatrix(i, 7) = Label16  'Clave
        Grid2.TextMatrix(i, 8) = Label17  'Color
        Grid2.TextMatrix(i, 9) = Label18  'Status tela
        Grid2.TextMatrix(i, 10) = Label32  'Prenda totalaes Cantidad
      
   
      If Label21 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""
        Else
            Grid2.TextMatrix(i, 11) = Label21 'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 12) = Label33  'Fecha real
        End If
        
        If Label8 = "01/01/1900" Then
            Grid2.TextMatrix(i, 14) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 14) = Label8  'Fecha real
        
        End If
        
        If Label30 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 15) = Label30  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 13) = Label34  'status proceso
        If Grid2.TextMatrix(i, 13) = "." Then
             Grid2.TextMatrix(i, 13) = ""
        End If
        Grid2.TextMatrix(i, 16) = Label20  'programa
        If Grid2.TextMatrix(i, 16) = "." Then
             Grid2.TextMatrix(i, 16) = ""
        End If
        Grid2.TextMatrix(i, 17) = Label19   'realizo
          If Grid2.TextMatrix(i, 17) = "." Then
             Grid2.TextMatrix(i, 17) = ""
        End If
        Grid2.TextMatrix(i, 18) = Label22  'comentarios
          If Grid2.TextMatrix(i, 18) = "." Then
             Grid2.TextMatrix(i, 18) = ""
          End If
         
        Grid2.TextMatrix(i, 19) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        
        Grid2.TextMatrix(i, 20) = mi_recordset("TiempoProceso").value  'TiempoProceso
 
        If i Mod 2 <> 0 Then
            Dim r As Integer, c As Integer

            'Impar
            r = i
            c = 0
            Grid2.ROW = r: Grid2.Col = c: Grid2.ColSel = Grid2.Cols - 1
            Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
        Else
            'Par
        End If

        mi_recordset.MoveNext
        i = i + 1
    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing

End Sub

Private Sub cmdModificar_Click()
    Dim a As Integer
    
    'If Text3.Text = "" Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

'IST141009
'          With mi_recordset
'            .ActiveConnection = mi_conexion
'            .CursorLocation = adUseClient
'            .CursorType = adOpenStatic
'            .LockType = adLockOptimistic
'            .Source = "SELECT A.Secuencia, C.NomCliente, A.NoPedido" & _
'            ", A.Consec, PM.Coord, PM.Modelo, PRENDA.TipoPrenda, PM.CveTela" & _
'            ", T.ColorVentas, PM.StatusTela, A.FecReal, A.FecPlaneada, A.StatusProceso, A.FecPlanRec, A.FecRealRec" & _
'            ", PM.Programa, PM.PrendasTotales, A.Realizo, A.Comentarios, P.NoPedidoEsp" & _
'            " FROM TPedidos As P, TClientes AS C,TAvances AS A, TPedXMod AS PM, TTelas AS T, TPrendas AS PRENDA" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND PM.CveTela=T.CveTela" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND P.Numcliente=C.NumCliente" & _
'            " AND PM.Modelo=PRENDA.NoPrenda" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " AND P.StatusPedido='P'" & _
'            " ORDER BY PM.Programa, A.Secuencia, A.Consec"
'            .Open Options:=adCmdText
'          End With
          
          Call usersesion.Consulta("Execute Consulta304 " & Text1.Text, mi_conexion, mi_recordset, False, False)
          
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con ese proceso o ese programa que busca", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            
            If CboStatus.Visible = True Then
                If CboStatus.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = "F"
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = CboStatus.Text
                End If
            
            ElseIf cboSProceso.Visible = True Then
                If cboSProceso.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = " "
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = cboSProceso.Text
                End If
            
            ElseIf Text2.Visible = True Then
                If Text2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text2.Text
                End If
            
            ElseIf Text5.Visible = True Then
                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text5.Text
                End If

            ElseIf Text6.Visible = True Then
                If Text6.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = Text6.Text
                End If
            
            ElseIf txt_FechaPlan.Visible = True Then
                If txt_FechaPlan.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.Col) = txt_FechaPlan.Text
                End If
                
            End If

            'Entrar al procedimiento
            OcultarControles

            Dim i As Integer
            Dim FechaValida As Date, FechaValida1 As Date
            Dim FechaValida2 As Date, FechaValida3 As Date
            Dim PEDIDO As String
            
            'Aoarece la pantalla de proceso
            FProceso.Visible = True
            Set_Barra
            LbProceso.Caption = " Espere un momento mientra se modifican los registros."
            LbCaso.Caption = "Modificando..."
            RegTot = Grid2.Rows
            
            Set mi_comando = New ADODB.Command
            
            'Procedimiento que actualiza registros
            For i = 2 To Grid2.Rows - 1
'
'                'Barra de Estado del porcentaje que se & _
'                va recorriendo de acuerdo al guardado
                If i <= Grid2.Rows Then
                    DibujaBarra (i / RegTot)
                End If
'
                 'If Grid2.Rows > i Then

                    If Grid2.TextMatrix(i, 0) = "" Then
                       Grid2.TextMatrix(i, 0) = "."
                    End If

                    If Grid2.TextMatrix(i, 9) = "" Then
                       Grid2.TextMatrix(i, 9) = "F"
                    ElseIf Grid2.TextMatrix(i, 9) = "F" Or Grid2.TextMatrix(i, 9) = "P" Or Grid2.TextMatrix(i, 9) = "C" Then

                    Else
                        Grid2.TextMatrix(i, 9) = "F"
                    End If
                    
                    If Grid2.TextMatrix(i, 17) = "" Or Grid2.TextMatrix(i, 17) = " " Then
                       Grid2.TextMatrix(i, 17) = "."
                    ElseIf Grid2.TextMatrix(i, 17) = "P" Or Grid2.TextMatrix(i, 17) = "T" Then

                    Else
                        Grid2.TextMatrix(i, 17) = "."
                    End If

                    If Grid2.TextMatrix(i, 11) = "" Then
                        FechaValida = "01/01/1900"
                        FechaValida = Format(FechaValida, "dd/mm/yyyy")
                    ElseIf IsDate(Grid2.TextMatrix(i, 11)) Then
                        FechaValida = Format(Grid2.TextMatrix(i, 11), "dd/mm/yyyy")
                    Else
                        FechaValida = "01/01/1900"
                        FechaValida = Format(FechaValida, "dd/mm/yyyy")
                    End If

                    If Grid2.TextMatrix(i, 12) = "" Then
                        FechaValida1 = "01/01/1900"
                        FechaValida1 = Format(FechaValida1, "dd/mm/yyyy")
                    ElseIf IsDate(Grid2.TextMatrix(i, 12)) Then
                        FechaValida1 = Format(Grid2.TextMatrix(i, 12), "dd/mm/yyyy")
                    Else
                        FechaValida1 = "01/01/1900"
                        FechaValida1 = Format(FechaValida1, "dd/mm/yyyy")
                    End If

                    If Grid2.TextMatrix(i, 13) = "" Then
                        Grid2.TextMatrix(i, 13) = "."
                    End If
                    
                    If Grid2.TextMatrix(i, 14) = "" Then
                        FechaValida2 = "01/01/1900"
                        FechaValida2 = Format(FechaValida2, "dd/mm/yyyy")
                    ElseIf IsDate(Grid2.TextMatrix(i, 14)) Then
                        FechaValida2 = Format(Grid2.TextMatrix(i, 14), "dd/mm/yyyy")
                    Else
                        FechaValida2 = "01/01/1900"
                        FechaValida2 = Format(FechaValida2, "dd/mm/yyyy")
                    End If

                    If Grid2.TextMatrix(i, 15) = "" Then
                        FechaValida3 = "01/01/1900"
                        FechaValida3 = Format(FechaValida3, "dd/mm/yyyy")
                    ElseIf IsDate(Grid2.TextMatrix(i, 15)) Then
                        FechaValida3 = Format(Grid2.TextMatrix(i, 15), "dd/mm/yyyy")
                    Else
                        FechaValida3 = "01/01/1900"
                        FechaValida3 = Format(FechaValida3, "dd/mm/yyyy")
                    End If
                    
                    
                    If Grid2.TextMatrix(i, 16) = "" Then
                       Grid2.TextMatrix(i, 16) = "."
                    End If
                    
                    PEDIDO = Mid(Grid2.TextMatrix(i, 1), 1, InStr(1, Grid2.TextMatrix(i, 1), ",") - 1)
                    
                    'Comando que actualiza un registro
                    'On Error Resume Next
                    
                    If Text1 = 4 Then
                    
                        'Query = "UPDATE TAvances" & _
                        " SET Secuencia='" & Grid2.TextMatrix(i, 0) & "'" & _
                        ", FecPlaneada=#" & FechaValida & "#" & _
                        ", StatusProceso='" & Grid2.TextMatrix(i, 17) & "'" & _
                        ", FecReal=#" & FechaValida1 & "#" & _
                        ", FecPlanRec=#" & FechaValida2 & "#" & _
                        ", FecRealRec=#" & FechaValida3 & "#" & _
                        ", Comentarios='" & Grid2.TextMatrix(i, 16) & "'" & _
                        ", Realizo='" & Grid2.TextMatrix(i, 13) & "'" & _
                        "  WHERE NoPedido='" & PEDIDO & "'" & _
                        " AND CveProceso=" & Text1.Text & "" & _
                        " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
                        
'ist141009
'                        Query = "UPDATE TAvances" & _
'                        " SET FecPlaneada=#" & FechaValida & "#" & _
'                        ", StatusProceso='" & Grid2.TextMatrix(i, 17) & "'" & _
'                        ", FecReal=#" & FechaValida1 & "#" & _
'                        ", FecPlanRec=#" & FechaValida2 & "#" & _
'                        ", FecRealRec=#" & FechaValida3 & "#" & _
'                        ", Comentarios='" & Grid2.TextMatrix(i, 16) & "'" & _
'                        ", Realizo='" & Grid2.TextMatrix(i, 13) & "'" & _
'                        "  WHERE NoPedido='" & PEDIDO & "'" & _
'                        " AND CveProceso=" & Text1.Text & "" & _
'                        " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
                        
                        Query = "Execute Actualizar51 "
                        Query = Query & "'" & PEDIDO & "',"
                        Query = Query & "" & Text1.Text & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                        Query = Query & "'" & Format(FechaValida, "yyyymmdd") & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 17) & "',"
                        'Query = Query & "'" & FechaValida1 & "',"
                        'Query = Query & "'" & FechaValida2 & "',"
                        'Query = Query & "'" & FechaValida3 & "',"
                        Query = Query & "'" & Format(FechaValida1, "yyyymmdd") & "',"
                        Query = Query & "'" & Format(FechaValida2, "yyyymmdd") & "',"
                        Query = Query & "'" & Format(FechaValida3, "yyyymmdd") & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 16) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 13) & "'"
                    Else
                        
                        'Query = "UPDATE TAvances" & _
                        " SET Secuencia='" & Grid2.TextMatrix(i, 0) & "'" & _
                        ", StatusProceso='" & Grid2.TextMatrix(i, 17) & "'" & _
                        ", FecReal=#" & FechaValida1 & "#" & _
                        ", FecPlanRec=#" & FechaValida2 & "#" & _
                        ", FecRealRec=#" & FechaValida3 & "#" & _
                        ", Comentarios='" & Grid2.TextMatrix(i, 16) & "'" & _
                        ", Realizo='" & Grid2.TextMatrix(i, 13) & "'" & _
                        "  WHERE NoPedido='" & PEDIDO & "'" & _
                        " AND CveProceso=" & Text1.Text & "" & _
                        " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
                        
'ist141009
'                        Query = "UPDATE TAvances" & _
'                        " SET StatusProceso='" & Grid2.TextMatrix(i, 17) & "'" & _
'                        ", FecReal=#" & FechaValida1 & "#" & _
'                        ", FecPlanRec=#" & FechaValida2 & "#" & _
'                        ", FecRealRec=#" & FechaValida3 & "#" & _
'                        ", Comentarios='" & Grid2.TextMatrix(i, 16) & "'" & _
'                        ", Realizo='" & Grid2.TextMatrix(i, 13) & "'" & _
'                        "  WHERE NoPedido='" & PEDIDO & "'" & _
'                        " AND CveProceso=" & Text1.Text & "" & _
'                        " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
                        
                        Query = "Execute Actualizar52 "
                        Query = Query & "'" & PEDIDO & "',"
                        Query = Query & "" & Text1.Text & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 17) & "',"
                        'Query = Query & "'" & FechaValida1 & "',"
                        'Query = Query & "'" & FechaValida2 & "',"
                        'Query = Query & "'" & FechaValida3 & "',"
                        Query = Query & "'" & Format(FechaValida1, "yyyymmdd") & "',"
                        Query = Query & "'" & Format(FechaValida2, "yyyymmdd") & "',"
                        Query = Query & "'" & Format(FechaValida3, "yyyymmdd") & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 16) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 13) & "'"
                    End If
                    
'                    With mi_comando
'                        .ActiveConnection = mi_conexion
'                        .CommandText = Query
'                        .CommandType = adCmdText
'                    End With
'                    mi_comando.Execute registro
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                  
'                    If Text1.Text = 4 Then
'
'                        Query = "UPDATE TAvances" & _
'                        " SET Secuencia='" & Grid2.TextMatrix(i, 0) & "'" & _
'                        ", FecPlaneada=#" & FechaValida & "#" & _
'                        ", StatusProceso='" & Grid2.TextMatrix(i, 17) & "'" & _
'                        ", FecReal=#" & FechaValida1 & "#" & _
'                        ", FecPlanRec=#" & FechaValida2 & "#" & _
'                        ", FecRealRec=#" & FechaValida3 & "#" & _
'                        ", Comentarios='" & Grid2.TextMatrix(i, 16) & "'" & _
'                        ", Realizo='" & Grid2.TextMatrix(i, 13) & "'" & _
'                        "  WHERE NoPedido='" & PEDIDO & "'" & _
'                        " AND CveProceso=5" & _
'                        " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
'
'                        With mi_comando
'                            .ActiveConnection = mi_conexion
'                            .CommandText = Query
'                            .CommandType = adCmdText
'                        End With
'                        mi_comando.Execute registro
'
'                    End If
                    
                    'Comando que actualiza un registro
                    'On Error Resume Next
          
                    'Dim trae, valida As String
                     
                    'trae = Grid2.TextMatrix(i, 1)
                    'valida = Mid(Grid2.TextMatrix(i, 1), 1, InStr(1, trae, ",") - 1)
                    'Grid2.TextMatrix(i, 1) = valida
                         
'                     Query = "UPDATE TPedXMod" & _
'                    " SET StatusTela='" & Grid2.TextMatrix(i, 9) & "'" & _
'                    " WHERE NoPedido = '" & PEDIDO & "' " & _
'                    " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
''                    " AND CveTela='" & Grid2.TextMatrix(i, 6) & "'" & _
''                    " AND Modelo='" & Grid2.TextMatrix(i, 5) & "'" & _
''                    " AND coord=" & Grid2.TextMatrix(i, 3) & ""
'
'                    With mi_comando
'                        .ActiveConnection = mi_conexion
'                        .CommandText = Query
'                        .CommandType = adCmdText
'                    End With
'                    mi_comando.Execute registro
                    
                    
                'End If
            Next i

            'Oculta la pantalla de proceso
            FProceso.Visible = False
            
            'Procedimiento que actualiza registros
            For i = 2 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) = "." Then
                   Grid2.TextMatrix(i, 0) = ""
                End If

                If Grid2.TextMatrix(i, 9) = "" Then
                   Grid2.TextMatrix(i, 9) = "F"
                ElseIf Grid2.TextMatrix(i, 9) = "F" Or Grid2.TextMatrix(i, 9) = "P" Or Grid2.TextMatrix(i, 9) = "C" Then

                Else
                    Grid2.TextMatrix(i, 9) = "F"
                End If
                
                If Grid2.TextMatrix(i, 17) = "." Or Grid2.TextMatrix(i, 17) = " " Then
                   Grid2.TextMatrix(i, 17) = ""
                End If

                If Grid2.TextMatrix(i, 11) = "01/01/1900" Then
                    Grid2.TextMatrix(i, 11) = ""
                End If

                If Grid2.TextMatrix(i, 12) = "01/01/1900" Then
                    Grid2.TextMatrix(i, 12) = ""
                End If

                If Grid2.TextMatrix(i, 13) = "." Then
                    Grid2.TextMatrix(i, 13) = ""
                End If
                
                If Grid2.TextMatrix(i, 14) = "01/01/1900" Then
                    Grid2.TextMatrix(i, 14) = ""
                End If

                If Grid2.TextMatrix(i, 15) = "01/01/1900" Then
                    Grid2.TextMatrix(i, 15) = ""
                End If
                
                If Grid2.TextMatrix(i, 16) = "." Then
                   Grid2.TextMatrix(i, 16) = ""
                End If
            
            Next
            
            
            If registro > 0 Then
                
            
'                Grid2.Enabled = False
'                Grid2.Visible = False
                MsgBox "Los registros han sido modificado", vbInformation + vbOKOnly
'                cmdBuscar.Caption = "&Buscar"
'                cmdBuscar.Picture = Picture2.Picture
'                cmdBuscar.ToolTipText = "Buscar un Registro"
'                text1.Text = ""
'                ComboProcesos.Locked = False
'                LlenaComboProcesos
'                OcultarControles
'                cmdCerrar.Enabled = True
'                cmdModificar.Enabled = False
'                ComboProcesos.SetFocus
'                Grid2.Clear
''                Grid2.Enabled = False
''                Grid2.Visible = False
'                chkTodo.Value = 0
'                chkFecha.Value = 0
            End If
        End If
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If
End Sub

Private Sub cmdCerrar_Click()
    If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & _
    "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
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

Sub Text6_KeyDown(KeyCode As Integer, _
Shift As Integer)
   EditKeyCode Grid2, Text6, KeyCode, Shift
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
    ' Elimina los retornos para quitar los pitidos.
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii <> 39 Then 'KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If
End Sub

Private Sub Text7_GotFocus()
    LAyuda.Visible = True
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


Sub txt_FechaReal_KeyDown(KeyCode As Integer, _
Shift As Integer)
    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        txt_FechaReal_Validate (False)
        If nohay = 0 Then
            EditKeyCode Grid2, txt_FechaReal, KeyCode, Shift
        End If
    
    ElseIf KeyCode = 115 Or KeyCode = 117 Then
        
        Dim fCal As Calend
        Set fCal = New Calend
        FechaEscogida = ""
        'llama la pantalla del calendario
        Call Calend.Cargar(FechaEscogida)
        Set fCal = Nothing
        txt_FechaReal = ""
        txt_FechaReal = FechaEscogida
        
    Else
        EditKeyCode Grid2, txt_FechaReal, KeyCode, Shift
    End If
End Sub

Private Sub txt_FechaReal_KeyPress(KeyAscii As Integer)
    ' Elimina los retornos para quitar los pitidos.
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        
        Else
            KeyAscii = 0
        End If
    End If
End Sub


Sub txt_FechaPlan_KeyDown(KeyCode As Integer, _
Shift As Integer)
    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        txt_FechaPlan_Validate (False)
        If nohay = 0 Then
            EditKeyCode Grid2, txt_FechaPlan, KeyCode, Shift
        End If
    
    ElseIf KeyCode = 115 Or KeyCode = 117 Then
        
        Dim fCal As Calend
        Set fCal = New Calend
        FechaEscogida = ""
        'llama la pantalla del calendario
        Call Calend.Cargar(FechaEscogida)
        Set fCal = Nothing
        txt_FechaPlan = ""
        txt_FechaPlan = FechaEscogida
        
    Else
        EditKeyCode Grid2, txt_FechaPlan, KeyCode, Shift
    End If
End Sub

Private Sub txt_FechaPlan_Validate(KeepFocus As Boolean)
    Dim minutosplan As Double, minutosprogramados As Double, minutoshabiles As Double
    Dim CEntero As Double, CDecimal As Double, sumamin As Double, MinTot As Double, HrsDiferencia As Double
    Dim cantidadentera As String, cantidaddecimal As String
    Dim registroFecha As Integer, columnafecha As Integer
    
    nohay = 0
    If txt_FechaPlan <> "" Then
        If Not IsDate(txt_FechaPlan) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            txt_FechaPlan.SetFocus
            nohay = 1
            If txt_FechaPlan.Visible = True Then
                KeepFocus = True
            End If
            
        Else
            txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
        End If
    Else
        Grid2.TextMatrix(Grid2.ROW, 10) = ""
    End If
End Sub

Private Sub txt_FechaPlan_KeyPress(KeyAscii As Integer)
    ' Elimina los retornos para quitar los pitidos.
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        
        Else
            KeyAscii = 0
        End If
    End If
End Sub

Private Sub txt_FechaReal_Validate(KeepFocus As Boolean)
    Dim i As Integer, a As Integer
    
    nohay = 0
    If txt_FechaReal <> "" Then
        If Not IsDate(txt_FechaReal) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            txt_FechaReal.SetFocus
            nohay = 1
            If txt_FechaReal.Visible = True Then
                KeepFocus = True
            End If
            
        Else
            txt_FechaReal = Format(txt_FechaReal, "DD/MM/YYYY")
            nohay = 0
        End If
    End If
End Sub

Sub LlenaComboProcesos()
    
    Select Case oUsuario.DepartamentoId
    
    
        Case 1 'Trazo
            
            'Consulta para traer los datos de acuerdo a los & _
            procesos que haya en la BD
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta305", mi_conexion, mi_recordset, False, False)
            
            ComboProcesos.Clear
            While Not mi_recordset.EOF
                ComboProcesos.AddItem mi_recordset("DesProceso").value
                mi_recordset.MoveNext
            Wend
            
            Alterar = 0
            
            mi_recordset.Close  'Cerrar el Recordset
            Set mi_recordset = Nothing
        
        Case 2 'Corte
            
            'Consulta para traer los datos de acuerdo a los & _
            procesos que haya en la BD
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta306", mi_conexion, mi_recordset, False, False)
            
            ComboProcesos.Clear
            While Not mi_recordset.EOF
                ComboProcesos.AddItem mi_recordset("DesProceso").value
                mi_recordset.MoveNext
            Wend
            
            Alterar = 0
            
            mi_recordset.Close  'Cerrar el Recordset
            Set mi_recordset = Nothing
            
        Case 3 'Fusion y Foleo
            
            'Consulta para traer los datos de acuerdo a los & _
            procesos que haya en la BD
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta307", mi_conexion, mi_recordset, False, False)
            
            ComboProcesos.Clear
            While Not mi_recordset.EOF
                ComboProcesos.AddItem mi_recordset("DesProceso").value
                mi_recordset.MoveNext
            Wend
            
            Alterar = 1
            
            mi_recordset.Close  'Cerrar el Recordset
            Set mi_recordset = Nothing
            
        Case 4 'Almacen P.T
            
            'Consulta para traer los datos de acuerdo a los & _
            procesos que haya en la BD
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta308", mi_conexion, mi_recordset, False, False)
            
            ComboProcesos.Clear
            While Not mi_recordset.EOF
                ComboProcesos.AddItem mi_recordset("DesProceso").value
                mi_recordset.MoveNext
            Wend
            
            Alterar = 0
            
            mi_recordset.Close  'Cerrar el Recordset
            Set mi_recordset = Nothing
            
        Case Else
    
            'Consulta para traer los datos de acuerdo a los & _
            procesos que haya en la BD
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta309", mi_conexion, mi_recordset, False, False)
            
            ComboProcesos.Clear
            While Not mi_recordset.EOF
                ComboProcesos.AddItem mi_recordset("DesProceso").value
                mi_recordset.MoveNext
            Wend
            
            Alterar = 0
            
            mi_recordset.Close  'Cerrar el Recordset
            Set mi_recordset = Nothing
    
    End Select
End Sub

Private Sub ComboProcesos_Validate(Cancel As Boolean)
    'Consulta para traer los datos de acuerdo a los & _
    procesos que haya en la BD
    
   Set mi_recordset = New ADODB.Recordset
    
'ist141009
'    With mi_recordset   'Abrir un Recordset
'        .ActiveConnection = mi_conexion
'        .CursorLocation = adUseClient
'        .CursorType = adOpenStatic
'        .LockType = adLockReadOnly
'        .Source = "SELECT CveProceso, Origen" & _
'        " FROM TProcesos" & _
'        " WHERE DesProceso='" & ComboProcesos.Text & "';"
'        .Open Options:=adCmdText
'    End With
    
    Call usersesion.Consulta("Execute Consulta310 '" & ComboProcesos.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Text1.Text = mi_recordset("CveProceso").value
        TextOrigen.Text = mi_recordset("Origen").value
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    If ComboProcesos = "Prod. Term." Then
        LEntrada.Visible = True
        LSalida.Visible = False
    Else
        LSalida.Visible = True
        LEntrada.Visible = False
    End If
    
    
End Sub

Sub LlenaComboMaquilero()
    
    'Consulta para traer los datos de acuerdo a los & _
    procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    
'ist141009
'    With mi_recordset   'Abrir un Recordset
'        .ActiveConnection = mi_conexion
'        .CursorLocation = adUseClient
'        .CursorType = adOpenStatic
'        .LockType = adLockReadOnly
'        .Source = "SELECT DISTINCT(Realizo) AS Maquilero" & _
'        " FROM TAvances" & _
'        " WHERE CveProceso=4" & _
'        " AND Realizo<>'.'" & _
'        " ORDER BY Realizo"
'        .Open Options:=adCmdText
'    End With
    
    Call usersesion.Consulta("Execute Consulta311", mi_conexion, mi_recordset, False, False)
    
    CboMaquilero.Clear
    
    If mi_recordset.RecordCount > 0 Then
        
        While Not mi_recordset.EOF
            CboMaquilero.AddItem mi_recordset("Maquilero").value
            mi_recordset.MoveNext
        Wend
    End If

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing
    

End Sub


