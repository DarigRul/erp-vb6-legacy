VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form AvancesProduc3 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Avance de Diseño"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12015
   Icon            =   "AVANCESPROD3.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   12015
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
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
      Left            =   3480
      TabIndex        =   79
      Top             =   1080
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
      Left            =   3480
      TabIndex        =   77
      Top             =   1080
      Width           =   1815
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Entradas"
      Height          =   255
      Left            =   2400
      TabIndex        =   76
      Top             =   1320
      Width           =   975
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Salidas"
      Height          =   255
      Left            =   2400
      TabIndex        =   75
      Top             =   840
      Width           =   975
   End
   Begin VB.CheckBox chkTodo 
      BackColor       =   &H00808080&
      Caption         =   "Pendientes de Programar"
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
      Left            =   6030
      TabIndex        =   70
      Top             =   450
      Width           =   2205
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
      Left            =   6240
      TabIndex        =   69
      Top             =   720
      Width           =   1935
   End
   Begin VB.TextBox Text7 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   6960
      TabIndex        =   67
      Top             =   1050
      Width           =   1815
   End
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   120
      OleObjectBlob   =   "AVANCESPROD3.frx":9F8A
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
      ItemData        =   "AVANCESPROD3.frx":9FE8
      Left            =   3240
      List            =   "AVANCESPROD3.frx":A016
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
      MouseIcon       =   "AVANCESPROD3.frx":A0A0
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD3.frx":A3AA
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
      Left            =   10020
      MouseIcon       =   "AVANCESPROD3.frx":A6B4
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD3.frx":A9BE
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
      Left            =   8940
      MouseIcon       =   "AVANCESPROD3.frx":AE13
      MousePointer    =   99  'Custom
      Picture         =   "AVANCESPROD3.frx":B11D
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
      TabPicture(0)   =   "AVANCESPROD3.frx":B660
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
      Tab(0).Control(15)=   "Text8"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).ControlCount=   16
      Begin VB.TextBox Text8 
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
         TabIndex        =   82
         Top             =   3960
         Width           =   855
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
            Picture         =   "AVANCESPROD3.frx":B67C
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
            Picture         =   "AVANCESPROD3.frx":D40E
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
            OleObjectBlob   =   "AVANCESPROD3.frx":F1A0
            TabIndex        =   59
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "AVANCESPROD3.frx":F20C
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
         Begin VB.Label Label36 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Label36"
            Height          =   195
            Left            =   120
            TabIndex        =   81
            Top             =   240
            Visible         =   0   'False
            Width           =   570
         End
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
         StartOfWeek     =   174391297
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
         MouseIcon       =   "AVANCESPROD3.frx":F272
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6000
         Left            =   0
         Picture         =   "AVANCESPROD3.frx":F3D4
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   10080
      Picture         =   "AVANCESPROD3.frx":2BFA0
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
      Left            =   9180
      Picture         =   "AVANCESPROD3.frx":2C2AA
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   28
      Top             =   720
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "AVANCESPROD3.frx":2C7ED
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   41
      Top             =   8280
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "17/06/2016"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15531
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "05:34 p.m."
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
      OleObjectBlob   =   "AVANCESPROD3.frx":2CA21
      TabIndex        =   68
      Top             =   240
      Width           =   3375
   End
   Begin ACTIVESKINLibCtl.SkinLabel LSalida 
      Height          =   255
      Left            =   5520
      OleObjectBlob   =   "AVANCESPROD3.frx":2CABB
      TabIndex        =   71
      Top             =   960
      Width           =   1455
   End
   Begin ACTIVESKINLibCtl.SkinLabel LAyuda 
      Height          =   495
      Left            =   6720
      OleObjectBlob   =   "AVANCESPROD3.frx":2CB35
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
      Format          =   174391297
      CurrentDate     =   39083
      MinDate         =   39083
   End
   Begin ACTIVESKINLibCtl.SkinLabel LEntrada 
      Height          =   255
      Left            =   5280
      OleObjectBlob   =   "AVANCESPROD3.frx":2CBE9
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
      Left            =   3480
      TabIndex        =   80
      Top             =   840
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
      Left            =   3480
      TabIndex        =   78
      Top             =   840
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
      Picture         =   "AVANCESPROD3.frx":2CC71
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
Attribute VB_Name = "AvancesProduc3"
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

Dim Query        As String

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

Dim stringfecha1       As String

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

    If Trim(cboSProceso) = "" Or Trim(cboSProceso) = "P" Or Trim(cboSProceso) = "T" Then
        nohay1 = 0
    Else
        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & "          P = Proceso" & vbCrLf & "          T = Terminado", vbCritical, "Uniformes Altima"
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
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub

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
    
    ElseIf ComboProcesos = "Confección" Then
        LEntrada.Visible = False
        LSalida.Visible = True
        LlenaComboMaquilero
        CboMaquilero.Visible = True
        LMaquilero.Visible = True
        LPedido.Visible = False
        txtPedido.Visible = False
        Check1.Visible = True
        Check2.Visible = True
        
    Else
        LSalida.Visible = True
        LEntrada.Visible = False
        CboMaquilero.Visible = False
        LMaquilero.Visible = False
        LPedido.Visible = False
        txtPedido.Visible = False
        Check1.Visible = False
        Check2.Visible = False
    End If

End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    Me.Caption = "Avances de Producción"
    Alterar = 0
    LlenaComboProcesos
    Grid2.Enabled = False
    Grid2.Visible = False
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
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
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
        .Cols = 22                  ' Número de columnas, contando la cabecera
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
            .TextMatrix(0, 14) = "SALIDAS"
            .TextMatrix(0, 15) = "ENTRADAS"
            .TextMatrix(0, 16) = "ENTRADAS"
        
        Else
            .TextMatrix(0, 11) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 12) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 13) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 14) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 15) = UCase(ComboProcesos.Text)
            .TextMatrix(0, 16) = UCase(ComboProcesos.Text)
        End If
        
        .TextMatrix(0, 17) = " "
        .TextMatrix(0, 18) = "ST."
        .TextMatrix(0, 19) = " "
        .TextMatrix(0, 20) = "ENTREGA"
        .TextMatrix(0, 21) = "TIEMPO"
        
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
        
        'If ComboProcesos = "Confección" Then 'Esta columna es para el consumo de tela
        '    .ColWidth(11) = 0
        'Else
        .ColWidth(11) = 1000
        'End If
        
        If ComboProcesos.Text = "Prod. Term." Then
        
            .ColWidth(12) = 0
            .ColWidth(13) = 0
            
        Else
            .ColWidth(12) = 1250
            .ColWidth(13) = 1250
        End If
        
        .ColWidth(14) = 1900
        
        If TextOrigen.Text = "Externo" Then
            .ColWidth(15) = 1350
            .ColWidth(16) = 1350
        Else
            .ColWidth(15) = 0
            .ColWidth(16) = 0
        End If
        
        .ColWidth(17) = 2800
        .ColWidth(18) = 900
        .ColWidth(19) = 900
        .ColWidth(20) = 1250
        .ColWidth(21) = 900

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
        .TextMatrix(1, 11) = "Cons Real"
        .TextMatrix(1, 12) = "Fec Plan"
        .TextMatrix(1, 13) = "Fec Real"
        .TextMatrix(1, 14) = "Realizo"
        .TextMatrix(1, 15) = "Fec Plan Rec"
        .TextMatrix(1, 16) = "Fec Real Rec"
        .TextMatrix(1, 17) = "Comentarios"
        .TextMatrix(1, 18) = "Proceso"
        .TextMatrix(1, 19) = "Program"
        .TextMatrix(1, 20) = "Pedido"
        .TextMatrix(1, 21) = "Corte"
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
        .ColAlignment(16) = flexAlignCenterCenter
        .ColAlignment(17) = flexAlignLeftCenter
        .ColAlignment(18) = flexAlignCenterCenter
        .ColAlignment(19) = flexAlignCenterCenter
        .ColAlignment(20) = flexAlignCenterCenter
        .ColAlignment(21) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub Frame2_DragDrop(Source As Control, x As Single, y As Single)
    'If chkTodo.Value = 1 Then
End Sub

Private Sub Grid2_DblClick()

    If Grid2.col = 0 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 11 Then
        MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
    ElseIf Grid2.col = 13 Then
        MSFlexGridEdit Grid2, txt_FechaReal, 32 ' Simula un espacio.
    ElseIf Grid2.col = 14 Then
        MSFlexGridEdit Grid2, Text5, 32  ' Simula un espacio.
    ElseIf Grid2.col = 15 Then

        If ComboProcesos = "Prod. Term." Then
        
        Else
            MSFlexGridEdit Grid2, txt_FechaPlan, 32 ' Simula un espacio.
        End If

    ElseIf Grid2.col = 16 Then
        MSFlexGridEdit Grid2, txt_FechaReal, 32 ' Simula un espacio.
    ElseIf Grid2.col = 17 Then
        MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
    ElseIf Grid2.col = 18 Then

        If ComboProcesos.Text <> "Fusión y Foleo" Then
            If ComboProcesos = "Confección" Then
            Else
                MSFlexGridEdit Grid2, cboSProceso, 32 ' Simula un espacio.
            End If
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)

    If Grid2.col = 0 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If
    
    ElseIf Grid2.col = 11 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

        Else
            MSFlexGridEdit Grid2, Text8, KeyAscii
        End If
    
    ElseIf Grid2.col = 18 Then
    
        If ComboProcesos.Text <> "Fusión y Foleo" Then
            If ComboProcesos = "Confección" Then
            Else

                If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
                ElseIf KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 84 Or KeyAscii = 80 Or KeyAscii = 112 Or KeyAscii = 116 Then
                    MSFlexGridEdit Grid2, cboSProceso, KeyAscii
                End If
            End If
        End If
        
    ElseIf Grid2.col = 13 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
            MSFlexGridEdit Grid2, txt_FechaReal, KeyAscii
        End If
    
    ElseIf Grid2.col = 14 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then

        Else
            MSFlexGridEdit Grid2, Text5, KeyAscii
        End If
    
    ElseIf Grid2.col = 15 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else

            If ComboProcesos = "Prod. Term." Then
        
            Else
        
                MSFlexGridEdit Grid2, txt_FechaPlan, KeyAscii
            
            End If
        End If
    
    ElseIf Grid2.col = 16 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        Else
            MSFlexGridEdit Grid2, txt_FechaReal, KeyAscii
        End If
    
    ElseIf Grid2.col = 17 Then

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

Private Sub OcultarControles()
    Text2.Visible = False
    Text4.Visible = False
    Text5.Visible = False
    Text6.Visible = False
    Text8.Visible = False
    txt_FechaReal.Visible = False
    txt_FechaPlan.Visible = False
    CboStatus.Visible = False
    cboSProceso.Visible = False
End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)
    ' Usar el carácter escrito.
    
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid
        
            If Grid2.col = 11 Then
           
                Edt.SelStart = 1000
            Else
                Edt.SelStart = 1000
            End If
        
            If Grid2.col = 12 Then
           
                Edt.SelStart = 1000
            Else
                Edt.SelStart = 1000
            End If
          
            If Grid2.col = 13 Then
            
                Edt.SelStart = 1000
            Else
                Edt.SelStart = 1000
            End If
        
            If Grid2.col = 15 Then
            
                Edt.SelStart = 1000
            Else
                Edt.SelStart = 1000
            End If
          
            If Grid2.col = 16 Then
            
                Edt.SelStart = 1000
            Else
                Edt.SelStart = 1000
            End If
          
            ' Otro carácter reemplaza el texto actual.
        Case Else

            If Grid2.col = 0 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
        
            ElseIf Grid2.col = 9 Then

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
        
            ElseIf Grid2.col = 11 Then
        
                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 127 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid2.col = 18 Then
                       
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

            ElseIf Grid2.col = 12 Then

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
        
            ElseIf Grid2.col = 13 Then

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
        
            ElseIf Grid2.col = 15 Then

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
        
            ElseIf Grid2.col = 16 Then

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
        
            ElseIf Grid2.col = 18 Then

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
        
            ElseIf Grid2.col = 14 Then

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
        
            ElseIf Grid2.col = 17 Then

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
    If Grid2.col = 9 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
   
    ElseIf Grid2.col = 11 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
   
    ElseIf Grid2.col = 18 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2

    ElseIf Grid2.col = 12 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
   
    ElseIf Grid2.col = 13 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        
    ElseIf Grid2.col = 15 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
   
    ElseIf Grid2.col = 16 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    
    Else
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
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

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub CboStatus_KeyDown(KeyCode As Integer, Shift As Integer)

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
        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & "          F = Faltante" & vbCrLf & "          P = Parcial" & vbCrLf & "          C = Completo", vbCritical, "Uniformes Altima"
        CboStatus.SetFocus
        nohay1 = 1

        If CboStatus.Visible = True Then
            KeepFocus = True
        End If

    ElseIf Trim(CboStatus) = "F" Or Trim(CboStatus) = "P" Or Trim(CboStatus) = "C" Then
        nohay1 = 0
    Else
        MsgBox "Debes ingresar al menos una letra valida:" & vbCrLf & vbCrLf & "          F = Faltante" & vbCrLf & "          P = Parcial" & vbCrLf & "          C = Completo", vbCritical, "Uniformes Altima"
        CboStatus.SetFocus
        nohay1 = 1

        If CboStatus.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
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

Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text5, KeyCode, Shift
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

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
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
    
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    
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

        ElseIf Text8.Visible = False Then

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
    
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    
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

        ElseIf Text8.Visible = False Then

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
            Set mi_recordset = New ADODB.Recordset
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
                    ComboProcesos.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"

                    Exit Sub

                End If
                
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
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
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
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

    Dim i      As Integer

    Dim Fecha  As String, fecha1 As String

    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = New ADODB.Recordset
    
    Select Case ComboProcesos
    
        Case "Trazo"
            
            'Consulta para traer los datos en orden Trazo
            'Call usersesion.Consulta("Execute Consulta274 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProceso1 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        Case "Corte"
            
            'Consulta para traer los datos en orden Corte
            'Call usersesion.Consulta("Execute Consulta275 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProceso1 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Foleado", "Fusionado", "Fusión y Foleo", "Maquila Fusión", "Maquila Entretelado y Fusionado", "Entretelado"
            
            'Consulta para traer los datos en orden Fusion y Foleo
            'Call usersesion.Consulta("Execute Consulta276 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProceso2 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Prod. Term."
            
            If txtPedido = "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta277 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProceso3 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf txtPedido <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta278 " & Text1.Text & ",'" & txtPedido.Text & "'", mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProceso4 " & Text1.Text & ",'" & txtPedido.Text & "'", mi_conexion, mi_recordset, False, False)
                
            End If
            
        Case "Confección"
        
            If Check1.value = 1 And CboMaquilero = "" Then
        
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta279 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProceso5 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf Check1.value = 1 And CboMaquilero <> "" Then
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta280 " & Text1.Text & ",'" & CboMaquilero & "'", mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProceso6 " & Text1.Text & ",'" & CboMaquilero & "'", mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero = "" Then
        
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta281 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProceso7 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero <> "" Then
        
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta282 " & Text1.Text & ",'" & CboMaquilero & "'", mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProceso8 " & Text1.Text & ",'" & CboMaquilero & "'", mi_conexion, mi_recordset, False, False)
            
            End If
            
        Case Else
    
            'Consulta para traer los datos en orden Administrador
            'Call usersesion.Consulta("Execute Consulta283 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProceso9 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    End Select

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
    Set Label36.DataSource = mi_recordset
    Label36.DataField = "ConsumoTela"
    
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
            Grid2.TextMatrix(i, 12) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 13) = ""
        End If
        
        If IsDate(mi_recordset("FecPlanRec").value) Then
            fecha2 = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 15) = ""
        End If
        
        If IsDate(mi_recordset("FecRealRec").value) Then
            fecha3 = Format$(mi_recordset("FecRealRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 16) = ""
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
        Grid2.TextMatrix(i, 10) = Label32  'Prenda totales Cantidad

        'Grid2.TextMatrix(i, 11) = Label36  'Consumo Tela
        If Label36 = "0" Then
            Grid2.TextMatrix(i, 11) = ""  'Consumo Tela
        Else
            Grid2.TextMatrix(i, 11) = Label36  'Consumo Tela
        End If
        
        If Label21 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""
        Else
            Grid2.TextMatrix(i, 12) = Label21  'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 13) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 13) = Label33  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 14) = Label34 'realizo

        If Grid2.TextMatrix(i, 14) = "." Then
            Grid2.TextMatrix(i, 14) = ""
        End If
        
        If Label8 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 15) = Label8  'Fecha real
        
        End If
        
        If Label30 = "01/01/1900" Then
            Grid2.TextMatrix(i, 16) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 16) = Label30  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 17) = Label20  'comentarios

        If Grid2.TextMatrix(i, 17) = "." Then
            Grid2.TextMatrix(i, 17) = ""
        End If
          
        Grid2.TextMatrix(i, 18) = Label19   'status proceso

        If Grid2.TextMatrix(i, 18) = "." Then
            Grid2.TextMatrix(i, 18) = ""
        End If
          
        Grid2.TextMatrix(i, 19) = Label22  'programa

        If Grid2.TextMatrix(i, 19) = "." Then
            Grid2.TextMatrix(i, 19) = ""
        End If
          
        Grid2.TextMatrix(i, 20) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        Grid2.TextMatrix(i, 21) = mi_recordset("TiempoProceso").value  'TiempoProceso
        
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

End Sub

Public Sub CargaGridProcesoPendientes()

    Dim i      As Integer

    Dim Fecha  As String, fecha1 As String

    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = New ADODB.Recordset
    
    Select Case ComboProcesos

        Case "Trazo"
            
            'Consulta para traer los datos en orden Trazo
            'Call usersesion.Consulta("Execute Consulta284 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProcesoPend1 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        Case "Corte"
            
            'Consulta para traer los datos en orden Corte
            'Call usersesion.Consulta("Execute Consulta285 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProcesoPend2 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Foleado", "Fusionado", "Fusión y Foleo", "Maquila Fusión", "Maquila Entretelado y Fusionado", "Entretelado"
            
            'Consulta para traer los datos en orden Fusion y Foleo
            'Call usersesion.Consulta("Execute Consulta286 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProcesoPend3 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Prod. Term."
            
            If txtPedido = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta287 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProcesoPend4 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf txtPedido <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta288 '" & txtPedido.Text & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProcesoPend5 '" & txtPedido.Text & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            End If
            
        Case "Confección"
        
            If Check1.value = 1 And CboMaquilero = "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta289 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProcesoPend6 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check1.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta290 '" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProcesoPend7 '" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta291 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProcesoPend8 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta292 '" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute AvProdProcesoPend9 '" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            End If
            
        Case Else
    
            'Consulta para traer los datos en orden Administrador
            'Call usersesion.Consulta("Execute Consulta293 " & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute AvProdProcesoPend10 " & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    End Select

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
    Set Label36.DataSource = mi_recordset
    Label36.DataField = "ConsumoTela"
    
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
            Grid2.TextMatrix(i, 12) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 13) = ""
        End If
                
        If IsDate(mi_recordset("FecPlanRec").value) Then
            fecha2 = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 15) = ""
        End If
        
        If IsDate(mi_recordset("FecRealRec").value) Then
            fecha3 = Format$(mi_recordset("FecRealRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 16) = ""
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
        Grid2.TextMatrix(i, 10) = Label32  'Prenda totales Cantidad
        
        If Label36 = "0" Then
            Grid2.TextMatrix(i, 11) = ""  'Consumo Tela
        Else
            Grid2.TextMatrix(i, 11) = Label36  'Consumo Tela
        End If
   
        If Label21 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""
        Else
            Grid2.TextMatrix(i, 12) = Label21 'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 13) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 13) = Label33  'Fecha real
        End If
        
        If Label8 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 15) = Label8  'Fecha real
        
        End If
        
        If Label30 = "01/01/1900" Then
            Grid2.TextMatrix(i, 16) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 16) = Label30  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 14) = Label34  'status proceso

        If Grid2.TextMatrix(i, 14) = "." Then
            Grid2.TextMatrix(i, 14) = ""
        End If

        Grid2.TextMatrix(i, 17) = Label20  'programa

        If Grid2.TextMatrix(i, 17) = "." Then
            Grid2.TextMatrix(i, 17) = ""
        End If

        Grid2.TextMatrix(i, 18) = Label19   'realizo

        If Grid2.TextMatrix(i, 18) = "." Then
            Grid2.TextMatrix(i, 18) = ""
        End If

        Grid2.TextMatrix(i, 19) = Label22  'comentarios

        If Grid2.TextMatrix(i, 19) = "." Then
            Grid2.TextMatrix(i, 19) = ""
        End If
         
        Grid2.TextMatrix(i, 20) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        Grid2.TextMatrix(i, 21) = mi_recordset("TiempoProceso").value  'TiempoProceso
 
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

End Sub

Public Sub CargaGridProcesoFecha()

    Dim i      As Integer

    Dim Fecha  As String, fecha1 As String

    Dim fecha2 As String, fecha3 As String
    
    Set mi_recordset = New ADODB.Recordset
    
    Select Case ComboProcesos
    
        Case "Trazo"
            
            'Consulta para traer los datos en orden Trazo
            'Call usersesion.Consulta("Execute Consulta294 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute VAvanceProdProcesoFe1 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
        
        Case "Corte"
            
            'Consulta para traer los datos en orden Corte
            'Call usersesion.Consulta("Execute Consulta295 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute VAvanceProdProcesoFe1 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Foleado", "Fusionado", "Fusión y Foleo", "Maquila Fusión", "Maquila Entretelado y Fusionado", "Entretelado"
            
            'Consulta para traer los datos en orden Fusion y Foleo
            'Call usersesion.Consulta("Execute Consulta296 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute VAvanceProdProcesoFe2 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
        Case "Prod. Term."
            
            If txtPedido = "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta297 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute VAvanceProdProcesoFe3 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf txtPedido <> "" Then
            
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta298 '" & Format(stringfecha1, "yyyymmdd") & "','" & txtPedido.Text & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute VAvanceProdProcesoFe4 '" & Format(stringfecha1, "yyyymmdd") & "','" & txtPedido.Text & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            End If
            
        Case "Confección"
        
            If Check1.value = 1 And CboMaquilero = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta299 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute VAvanceProdProcesoFe5 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            
            ElseIf Check1.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta300 '" & Format(stringfecha1, "yyyymmdd") & "','" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute VAvanceProdProcesoFe6 '" & Format(stringfecha1, "yyyymmdd") & "','" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero = "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta301 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute VAvanceProdProcesoFe7 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf Check2.value = 1 And CboMaquilero <> "" Then
                
                'Consulta para traer los datos en orden Fusion y Foleo
                'Call usersesion.Consulta("Execute Consulta302 '" & Format(stringfecha1, "yyyymmdd") & "','" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                Call usersesion.Consulta("Execute VAvanceProdProcesoFe8 '" & Format(stringfecha1, "yyyymmdd") & "','" & CboMaquilero & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            End If
            
        Case Else
    
            'Consulta para traer los datos en orden Administrador
            'Call usersesion.Consulta("Execute Consulta303 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
            Call usersesion.Consulta("Execute VAvanceProdProcesoFe9 '" & Format(stringfecha1, "yyyymmdd") & "'," & Text1.Text, mi_conexion, mi_recordset, False, False)
    
    End Select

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
    Set Label36.DataSource = mi_recordset
    Label36.DataField = "ConsumoTela"
    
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
            Grid2.TextMatrix(i, 12) = ""
        End If
        
        If IsDate(mi_recordset("FecReal").value) Then
            fecha1 = Format$(mi_recordset("FecReal").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 13) = ""
        End If
                
        If IsDate(mi_recordset("FecPlanRec").value) Then
            fecha2 = Format$(mi_recordset("FecPlanRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 15) = ""
        End If
        
        If IsDate(mi_recordset("FecRealRec").value) Then
            fecha3 = Format$(mi_recordset("FecRealRec").value, "DD/MM/YYYY")
        Else
            Grid2.TextMatrix(i, 16) = ""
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
        Grid2.TextMatrix(i, 10) = Label32  'Prenda totales Cantidad
        
        If Label36 = "0" Then
            Grid2.TextMatrix(i, 11) = ""  'Consumo Tela
        Else
            Grid2.TextMatrix(i, 11) = Label36  'Consumo Tela
        End If
   
        If Label21 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""
        Else
            Grid2.TextMatrix(i, 12) = Label21 'Fecha planeada
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 13) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 13) = Label33  'Fecha real
        End If
        
        If Label8 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 15) = Label8  'Fecha real
        
        End If
        
        If Label30 = "01/01/1900" Then
            Grid2.TextMatrix(i, 16) = ""  'Fecha real
        Else
            Grid2.TextMatrix(i, 16) = Label30  'Fecha real
        
        End If
        
        Grid2.TextMatrix(i, 14) = Label34  'status proceso

        If Grid2.TextMatrix(i, 14) = "." Then
            Grid2.TextMatrix(i, 14) = ""
        End If

        Grid2.TextMatrix(i, 17) = Label20  'programa

        If Grid2.TextMatrix(i, 17) = "." Then
            Grid2.TextMatrix(i, 17) = ""
        End If

        Grid2.TextMatrix(i, 18) = Label19   'realizo

        If Grid2.TextMatrix(i, 18) = "." Then
            Grid2.TextMatrix(i, 18) = ""
        End If

        Grid2.TextMatrix(i, 19) = Label22  'comentarios

        If Grid2.TextMatrix(i, 19) = "." Then
            Grid2.TextMatrix(i, 19) = ""
        End If
         
        Grid2.TextMatrix(i, 20) = mi_recordset("FechaEntrega").value  'FechaEntrega Pedido
        Grid2.TextMatrix(i, 21) = mi_recordset("TiempoProceso").value  'TiempoProceso
 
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

End Sub

Private Sub cmdModificar_Click()

    Dim a As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta304 " & Text1.Text, mi_conexion, mi_recordset, False, False)
          
    'Si no hay datos
    If mi_recordset.BOF Then
        MsgBox "No hay registros con ese proceso o ese programa que busca", vbCritical, "Uniformes Altima"
        mi_recordset.Close
        Set mi_recordset = Nothing
    Else
            
        If CboStatus.Visible = True Then
            If CboStatus.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "F"
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = CboStatus.Text
            End If
            
        ElseIf cboSProceso.Visible = True Then

            If cboSProceso.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = " "
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = cboSProceso.Text
            End If
            
        ElseIf Text2.Visible = True Then

            If Text2.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
            End If
            
        ElseIf Text5.Visible = True Then

            If Text5.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
            End If

        ElseIf Text6.Visible = True Then

            If Text6.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text6.Text
            End If
            
        ElseIf Text8.Visible = True Then

            If Text8.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "0"
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
            End If
            
        ElseIf txt_FechaPlan.Visible = True Then

            If txt_FechaPlan.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = txt_FechaPlan.Text
            End If
                
        End If

        'Entrar al procedimiento
        OcultarControles

        Dim i            As Integer

        Dim FechaValida  As Date, FechaValida1 As Date

        Dim FechaValida2 As Date, FechaValida3 As Date

        Dim PEDIDO       As String
            
        'Aoarece la pantalla de proceso
        FProceso.Visible = True
        Set_Barra
        LbProceso.Caption = " Espere un momento mientra se modifican los registros."
        LbCaso.Caption = "Modificando..."
        RegTot = Grid2.Rows
            
        Set mi_comando = New ADODB.Command
            
        'Procedimiento que actualiza registros
        For i = 2 To Grid2.Rows - 1

            '                'Barra de Estado del porcentaje que se & _
            '                va recorriendo de acuerdo al guardado
            If i <= Grid2.Rows Then
                DibujaBarra (i / RegTot)
            End If

            If Grid2.TextMatrix(i, 0) = "" Then
                Grid2.TextMatrix(i, 0) = "."
            End If

            If Grid2.TextMatrix(i, 9) = "" Then
                Grid2.TextMatrix(i, 9) = "F"
            ElseIf Grid2.TextMatrix(i, 9) = "F" Or Grid2.TextMatrix(i, 9) = "P" Or Grid2.TextMatrix(i, 9) = "C" Then

            Else
                Grid2.TextMatrix(i, 9) = "F"
            End If
                    
            If Grid2.TextMatrix(i, 18) = "" Or Grid2.TextMatrix(i, 18) = " " Then
                Grid2.TextMatrix(i, 18) = "."
            ElseIf Grid2.TextMatrix(i, 18) = "P" Or Grid2.TextMatrix(i, 18) = "T" Then

            Else
                Grid2.TextMatrix(i, 18) = "."
            End If

            If Grid2.TextMatrix(i, 12) = "" Then
                FechaValida = "01/01/1900"
                FechaValida = Format(FechaValida, "dd/mm/yyyy")
            ElseIf IsDate(Grid2.TextMatrix(i, 12)) Then
                FechaValida = Format(Grid2.TextMatrix(i, 12), "dd/mm/yyyy")
            Else
                FechaValida = "01/01/1900"
                FechaValida = Format(FechaValida, "dd/mm/yyyy")
            End If

            If Grid2.TextMatrix(i, 13) = "" Then
                FechaValida1 = "01/01/1900"
                FechaValida1 = Format(FechaValida1, "dd/mm/yyyy")
            ElseIf IsDate(Grid2.TextMatrix(i, 13)) Then
                FechaValida1 = Format(Grid2.TextMatrix(i, 13), "dd/mm/yyyy")
            Else
                FechaValida1 = "01/01/1900"
                FechaValida1 = Format(FechaValida1, "dd/mm/yyyy")
            End If

            If Grid2.TextMatrix(i, 14) = "" Then
                Grid2.TextMatrix(i, 14) = "."
            End If
                    
            If Grid2.TextMatrix(i, 15) = "" Then
                FechaValida2 = "01/01/1900"
                FechaValida2 = Format(FechaValida2, "dd/mm/yyyy")
            ElseIf IsDate(Grid2.TextMatrix(i, 15)) Then
                FechaValida2 = Format(Grid2.TextMatrix(i, 15), "dd/mm/yyyy")
            Else
                FechaValida2 = "01/01/1900"
                FechaValida2 = Format(FechaValida2, "dd/mm/yyyy")
            End If

            If Grid2.TextMatrix(i, 16) = "" Then
                FechaValida3 = "01/01/1900"
                FechaValida3 = Format(FechaValida3, "dd/mm/yyyy")
            ElseIf IsDate(Grid2.TextMatrix(i, 16)) Then
                FechaValida3 = Format(Grid2.TextMatrix(i, 16), "dd/mm/yyyy")
            Else
                FechaValida3 = "01/01/1900"
                FechaValida3 = Format(FechaValida3, "dd/mm/yyyy")
            End If
                    
            If Grid2.TextMatrix(i, 17) = "" Then
                Grid2.TextMatrix(i, 17) = "."
            End If
            
            If Grid2.TextMatrix(i, 11) = "" Then
                Grid2.TextMatrix(i, 11) = "0"
            End If
                    
            PEDIDO = Mid(Grid2.TextMatrix(i, 1), 1, InStr(1, Grid2.TextMatrix(i, 1), ",") - 1)
                    
            'Comando que actualiza un registro
            'On Error Resume Next
                    
            If Text1 = 4 Then 'Proceso Confección
                Query = "Execute Actualizar51 "
                Query = Query & "'" & PEDIDO & "',"
                Query = Query & "" & Text1.Text & ","
                Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                Query = Query & "'" & Format(FechaValida, "yyyymmdd") & "',"
                Query = Query & "'" & Grid2.TextMatrix(i, 18) & "',"
                Query = Query & "'" & Format(FechaValida1, "yyyymmdd") & "',"
                Query = Query & "'" & Format(FechaValida2, "yyyymmdd") & "',"
                Query = Query & "'" & Format(FechaValida3, "yyyymmdd") & "',"
                Query = Query & "'" & Grid2.TextMatrix(i, 17) & "',"
                Query = Query & "'" & Grid2.TextMatrix(i, 14) & "',"
                Query = Query & "" & Grid2.TextMatrix(i, 11) & ""
            Else
                Query = "Execute Actualizar52 "
                Query = Query & "'" & PEDIDO & "',"
                Query = Query & "" & Text1.Text & ","
                Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                Query = Query & "'" & Grid2.TextMatrix(i, 18) & "',"
                Query = Query & "'" & Format(FechaValida1, "yyyymmdd") & "',"
                Query = Query & "'" & Format(FechaValida2, "yyyymmdd") & "',"
                Query = Query & "'" & Format(FechaValida3, "yyyymmdd") & "',"
                Query = Query & "'" & Grid2.TextMatrix(i, 17) & "',"
                Query = Query & "'" & Grid2.TextMatrix(i, 14) & "',"
                Query = Query & "" & Grid2.TextMatrix(i, 11) & ""
            End If

            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            If Text1 = 5 Then

                Dim statustela   As String

                Dim FechaRecTela As String

                FechaRecTela = Format(FechaValida3, "dd/mm/yyyy")
            
                Call usersesion.Consulta("Execute BuscarPrendasRuta4 " & "'" & Grid2.TextMatrix(i, 6) & "'", mi_conexion, mi_recordset, False, False)

                If mi_recordset.EOF = False Then
                   
                    Query = "Execute Actualizar135 "
                    Query = Query & "'" & PEDIDO & "',"
                    Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                    
                    If FechaRecTela = "01/01/1900" Then
                        FechaRecTela = "."
                    End If
                    
                    Query = Query & "'" & FechaRecTela & "',"
                    
                    If FechaValida3 = "01/01/1900" Then
                        statustela = "F"
                    Else
                        statustela = "C"
                    End If
                    
                    Query = Query & statustela
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                   
                End If
                    
            End If
            
            
            
            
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
                
            If Grid2.TextMatrix(i, 11) = "0" Then
                Grid2.TextMatrix(i, 11) = ""
            End If
                
            If Grid2.TextMatrix(i, 18) = "." Or Grid2.TextMatrix(i, 18) = " " Then
                Grid2.TextMatrix(i, 18) = ""
            End If

            If Grid2.TextMatrix(i, 12) = "01/01/1900" Then
                Grid2.TextMatrix(i, 12) = ""
            End If

            If Grid2.TextMatrix(i, 13) = "01/01/1900" Then
                Grid2.TextMatrix(i, 13) = ""
            End If

            If Grid2.TextMatrix(i, 14) = "." Then
                Grid2.TextMatrix(i, 14) = ""
            End If
                
            If Grid2.TextMatrix(i, 15) = "01/01/1900" Then
                Grid2.TextMatrix(i, 15) = ""
            End If

            If Grid2.TextMatrix(i, 16) = "01/01/1900" Then
                Grid2.TextMatrix(i, 16) = ""
            End If
                
            If Grid2.TextMatrix(i, 17) = "." Then
                Grid2.TextMatrix(i, 17) = ""
            End If
            
        Next
            
        If registro > 0 Then
            MsgBox "Los registros han sido modificado", vbInformation + vbOKOnly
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

Sub Text6_KeyDown(KeyCode As Integer, Shift As Integer)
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

Private Sub Text8_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text8, KeyCode, Shift
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    ' Elimina los retornos para quitar los pitidos.
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        'If KeyAscii <> 39 Then 'KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 127 Or (KeyAscii >= 48 And KeyAscii <= 57) Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text8_Change()

    If Text8 <> "" Then
        If Not IsNumeric(Text8) Then
            MsgBox "Debes ingresar un valor númerico", vbCritical, "Uniformes Altima"
            Text8 = ""
        End If
    End If

End Sub

Sub txt_FechaReal_KeyDown(KeyCode As Integer, Shift As Integer)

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

Sub txt_FechaPlan_KeyDown(KeyCode As Integer, Shift As Integer)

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

    Dim minutosplan    As Double, minutosprogramados As Double, minutoshabiles As Double

    Dim CEntero        As Double, CDecimal As Double, sumamin As Double, MinTot As Double, HrsDiferencia As Double

    Dim cantidadentera As String, cantidaddecimal As String

    Dim registroFecha  As Integer, columnafecha As Integer
    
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
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ComboProcesosAutorizados2 " & oUsuario.UsuarioId & ",'" & IIf(oUsuario.EsAdministrador, "S", "N") & "'", mi_conexion, mi_recordset, False, False)
    
    ComboProcesos.Clear

    While Not mi_recordset.EOF

        ComboProcesos.AddItem mi_recordset("DesProceso").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing
End Sub

Private Sub ComboProcesos_Validate(Cancel As Boolean)
    Set mi_recordset = New ADODB.Recordset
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
    Set mi_recordset = New ADODB.Recordset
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



