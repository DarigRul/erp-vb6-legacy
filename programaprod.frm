VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form PROGRAMAPROD 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Programa de Producción"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12000
   Icon            =   "programaprod.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   12000
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CheckBox Check1 
      BackColor       =   &H80000004&
      Caption         =   "Partidas Faltantes de Programar"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6720
      TabIndex        =   67
      Top             =   960
      Width           =   1695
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
      Left            =   4440
      TabIndex        =   62
      Top             =   1080
      Width           =   1935
   End
   Begin MSFlexGridLib.MSFlexGrid GridFechas 
      Height          =   1365
      Left            =   0
      TabIndex        =   39
      Top             =   1560
      Width           =   11940
      _ExtentX        =   21061
      _ExtentY        =   2408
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
      MouseIcon       =   "programaprod.frx":9F8A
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
      ItemData        =   "programaprod.frx":A0EC
      Left            =   3960
      List            =   "programaprod.frx":A11A
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   2415
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10920
      MouseIcon       =   "programaprod.frx":A1A4
      MousePointer    =   99  'Custom
      Picture         =   "programaprod.frx":A4AE
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Salir de la Ventana"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   9720
      MouseIcon       =   "programaprod.frx":A7B8
      MousePointer    =   99  'Custom
      Picture         =   "programaprod.frx":AAC2
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Modificar el Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8520
      MouseIcon       =   "programaprod.frx":AF17
      MousePointer    =   99  'Custom
      Picture         =   "programaprod.frx":B221
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   1440
      TabIndex        =   29
      Top             =   480
      Visible         =   0   'False
      Width           =   255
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
      Height          =   285
      Left            =   3960
      TabIndex        =   1
      Top             =   720
      Width           =   1095
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4920
      Left            =   0
      TabIndex        =   3
      Top             =   2880
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   8678
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "programaprod.frx":B764
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "GridFechas4"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Text6"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text4"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "txt_FechaPlan"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "Text5"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "txt_FechaRecibo"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "CboStatus"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "FProceso"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).ControlCount=   13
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
         Top             =   480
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
            Picture         =   "programaprod.frx":B780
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
            Picture         =   "programaprod.frx":D512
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
            OleObjectBlob   =   "programaprod.frx":F2A4
            TabIndex        =   59
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "programaprod.frx":F310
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
         Left            =   0
         TabIndex        =   51
         Top             =   2040
         Width           =   855
      End
      Begin VB.TextBox txt_FechaRecibo 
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
         Left            =   0
         TabIndex        =   50
         Top             =   960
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
         Left            =   0
         TabIndex        =   49
         Top             =   1680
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
         Left            =   0
         TabIndex        =   48
         Top             =   1320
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
         Left            =   0
         TabIndex        =   47
         Top             =   2880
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
         Left            =   0
         TabIndex        =   46
         Top             =   3240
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
         Left            =   0
         TabIndex        =   45
         Top             =   2520
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   4080
         Left            =   8880
         TabIndex        =   7
         Top             =   600
         Visible         =   0   'False
         Width           =   2955
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   360
            TabIndex        =   69
            Top             =   3600
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   360
            TabIndex        =   68
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   360
            TabIndex        =   65
            Top             =   3000
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   360
            TabIndex        =   41
            Top             =   2760
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   40
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   375
            Left            =   1320
            TabIndex        =   38
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   375
            Left            =   1320
            TabIndex        =   37
            Top             =   3240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   375
            Left            =   1320
            TabIndex        =   36
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   1320
            TabIndex        =   35
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   28
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   27
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   26
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   24
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   22
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   18
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   17
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   16
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   15
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   14
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   13
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   12
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   11
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   10
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   9
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   8
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid GridFechas4 
         Height          =   975
         Left            =   1080
         TabIndex        =   44
         Top             =   2160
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
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1080
         TabIndex        =   52
         Top             =   1200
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
         Height          =   4920
         Left            =   0
         TabIndex        =   53
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   8678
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
         MouseIcon       =   "programaprod.frx":F376
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4920
         Left            =   0
         Picture         =   "programaprod.frx":F4D8
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   6720
      TabIndex        =   2
      Top             =   600
      Width           =   1575
      _ExtentX        =   2778
      _ExtentY        =   450
      _Version        =   393216
      CalendarBackColor=   12632256
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   180748289
      CurrentDate     =   39083
      MinDate         =   39083
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   9840
      Picture         =   "programaprod.frx":29604
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   31
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   8640
      Picture         =   "programaprod.frx":2990E
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   30
      Top             =   360
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "programaprod.frx":29E51
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   43
      Top             =   8220
      Width           =   12000
      _ExtentX        =   21167
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "28/04/2016"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15505
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "01:24 p.m."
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
   Begin MSComCtl2.DTPicker DT2 
      Height          =   255
      Left            =   8400
      TabIndex        =   64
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
      Format          =   180748289
      CurrentDate     =   39083
      MinDate         =   39083
   End
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   9000
      OleObjectBlob   =   "programaprod.frx":2A085
      TabIndex        =   66
      Top             =   1080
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
      Left            =   2880
      TabIndex        =   63
      Top             =   1320
      Width           =   3495
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Planeada:"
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
      Left            =   2880
      TabIndex        =   61
      Top             =   1080
      Width           =   1455
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   7680
      TabIndex        =   42
      Top             =   8160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Image Image2 
      BorderStyle     =   1  'Fixed Single
      Height          =   1365
      Left            =   0
      Picture         =   "programaprod.frx":2A0E3
      Stretch         =   -1  'True
      Top             =   1560
      Width           =   11955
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
      Left            =   2880
      TabIndex        =   34
      Top             =   240
      Width           =   855
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Programa"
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
      Left            =   2880
      TabIndex        =   33
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Inicial a Programar:"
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
      Height          =   495
      Left            =   6720
      TabIndex        =   32
      Top             =   120
      Width           =   1575
   End
   Begin VB.Image Image7 
      Height          =   1095
      Left            =   240
      Picture         =   "programaprod.frx":2ABE7
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2265
   End
End
Attribute VB_Name = "PROGRAMAPROD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA CARGA PRODUCCION ********************************'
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

Dim registro     As Integer, Alterar As Integer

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

Dim minutosplan        As Double, minutosprogramados As Double, minutoshabiles As Double

Dim CEntero            As Double, CDecimal As Double, sumamin As Double, MinTot As Double, HrsDiferencia As Double

Dim cantidadentera     As String, cantidaddecimal As String, FechaAsignada As String

Dim registroFecha      As Integer, columnafecha As Integer

Private Sub Check1_Click()
    
    If Check1.value = 1 Then
        Text7 = ""
        Text7.Locked = True
    Else
        Text7 = ""
        Text7.Locked = False
    End If
    
End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)

    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Programa de Producción X Día"
    
    LlenaComboProcesos
    Grid2.Enabled = False
    Grid2.Visible = False
    GridFechas.Enabled = False
    GridFechas.Visible = False
    Text1.Text = ""
    Text3.Text = ""
    Text7.Text = ""
    Text3.Locked = False
    Text7.Locked = False
    dt1.value = Date
    LAyuda.Visible = False
    Grid4.Enabled = False
    Grid4.Visible = False
    Text1.MaxLength = 4
    Text3.MaxLength = 5
    cmdModificar.Enabled = False

    With CboStatus
        .AddItem "C"
        .AddItem "P"
        .AddItem "F"
    End With

    OcultarControles   'Instrucción de Procedimiento
    CabeceraGrid       'Instrucción de Procedimiento
    CabeceraGridFechas       'Instrucción de Procedimiento
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set PROGRAMAPROD = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long

    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 18                  ' Número de columnas, contando la cabecera
        .Rows = 30                   ' Número de filas, contando la cabecera

        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "DATOS GENERALES"
        .TextMatrix(0, 4) = "DATOS GENERALES"
        .TextMatrix(0, 5) = "DATOS GENERALES"
        .TextMatrix(0, 6) = "TELA"
        .TextMatrix(0, 7) = "TELA"
        .TextMatrix(0, 8) = "TELA"
        .TextMatrix(0, 9) = "TELA"
        .TextMatrix(0, 10) = "TELA"
        .TextMatrix(0, 11) = "PROGRAMACION"
        .TextMatrix(0, 12) = "PROGRAMACION"
        .TextMatrix(0, 13) = " "
        .TextMatrix(0, 14) = " "
        .TextMatrix(0, 15) = " "
        .TextMatrix(0, 16) = " "
        .TextMatrix(0, 17) = "FECHA"

        .ColWidth(0) = 700          ' El ancho de la columna 0
        .ColWidth(1) = 2000
        .ColWidth(2) = 0
        .ColWidth(3) = 2350
        .ColWidth(4) = 700
        .ColWidth(5) = 800
        .ColWidth(6) = 800
        .ColWidth(7) = 800
        .ColWidth(8) = 550
        .ColWidth(9) = 2000
        .ColWidth(10) = 1250
        .ColWidth(11) = 1250
        .ColWidth(12) = 850
        .ColWidth(13) = 900
        .ColWidth(14) = 2500
        .ColWidth(15) = 1250
        .ColWidth(16) = 1500
        .ColWidth(17) = 1250

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Sec."
        .TextMatrix(1, 1) = "NoPedido"
        .TextMatrix(1, 2) = "Consec"
        .TextMatrix(1, 3) = "Cliente"
        .TextMatrix(1, 4) = "Coord"
        .TextMatrix(1, 5) = "Modelo"
        .TextMatrix(1, 6) = "Clave"
        .TextMatrix(1, 7) = "Confec"
        .TextMatrix(1, 8) = "St."
        .TextMatrix(1, 9) = Space(13) & "Color"
        .TextMatrix(1, 10) = "Fec Rec"
        .TextMatrix(1, 11) = "Fec Plan"
        .TextMatrix(1, 12) = "Tiempo"
        .TextMatrix(1, 13) = "Program"
        .TextMatrix(1, 14) = "Comentarios"
        .TextMatrix(1, 15) = "Fec Real"
        .TextMatrix(1, 16) = "Realizo"
        .TextMatrix(1, 17) = "Entrega"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignLeftCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignCenterCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .ColAlignment(14) = flexAlignLeftCenter
        .ColAlignment(15) = flexAlignCenterCenter
        .ColAlignment(16) = flexAlignLeftCenter
        .ColAlignment(17) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub CabeceraGrid4()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    With Grid4
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 9                   ' Número de columnas, contando la cabecera
        .Rows = 3                   ' Número de filas, contando la cabecera

        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "TELA"
        .TextMatrix(0, 4) = "TELA"
        .TextMatrix(0, 5) = "PROGRAMACION"
        .TextMatrix(0, 6) = "PROGRAMACION"
        .TextMatrix(0, 7) = " "
        .TextMatrix(0, 8) = " "

        .ColWidth(0) = 900          ' El ancho de la columna 0
        .ColWidth(1) = 800
        .ColWidth(2) = 0
        .ColWidth(3) = 600
        .ColWidth(4) = 1050
        .ColWidth(5) = 1050
        .ColWidth(6) = 800
        .ColWidth(7) = 800
        .ColWidth(8) = 1250

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Secuencia"
        .TextMatrix(1, 1) = "NoPedido"
        .TextMatrix(1, 2) = "Consec"
        .TextMatrix(1, 3) = "Status"
        .TextMatrix(1, 4) = "Fec Rec"
        .TextMatrix(1, 5) = "Fec Plan"
        .TextMatrix(1, 6) = "Tiempo"
        .TextMatrix(1, 7) = "Programa"
        .TextMatrix(1, 8) = "Comentarios"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        '.ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignLeftCenter
        .Redraw = True

    End With

End Sub

Private Sub CabeceraGridFechas()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    With GridFechas
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 8                  ' Número de columnas, contando la cabecera
        .Rows = 6                   ' Número de filas, contando la cabecera

        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "HORAS"
        .TextMatrix(0, 2) = "HORAS"
        .TextMatrix(0, 3) = "HORAS"
        .TextMatrix(0, 4) = " "
        .TextMatrix(0, 5) = "HORAS"
        .TextMatrix(0, 6) = "HORAS"
        .TextMatrix(0, 7) = "HORAS"

        .ColWidth(0) = 1417          ' El ancho de la columna 0
        .ColWidth(1) = 1500
        .ColWidth(2) = 1500
        .ColWidth(3) = 1500
        .ColWidth(4) = 1417
        .ColWidth(5) = 1500
        .ColWidth(7) = 1500
        .ColWidth(6) = 1500

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Fechas"
        .TextMatrix(1, 1) = "Hábiles"
        .TextMatrix(1, 2) = "Programadas"
        .TextMatrix(1, 3) = "Diferencia"
        .TextMatrix(1, 4) = "Fechas"
        .TextMatrix(1, 5) = "Hábiles"
        .TextMatrix(1, 6) = "Programadas"
        .TextMatrix(1, 7) = "Diferencia"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

Private Sub CabeceraGridFechas4()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long

    With GridFechas4
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 8                  ' Número de columnas, contando la cabecera
        .Rows = 6                   ' Número de filas, contando la cabecera

        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "HORAS"
        .TextMatrix(0, 2) = "HORAS"
        .TextMatrix(0, 3) = "HORAS"
        .TextMatrix(0, 4) = " "
        .TextMatrix(0, 5) = "HORAS"
        .TextMatrix(0, 6) = "HORAS"
        .TextMatrix(0, 7) = "HORAS"

        .ColWidth(0) = 1417          ' El ancho de la columna 0
        .ColWidth(1) = 1500
        .ColWidth(2) = 1500
        .ColWidth(3) = 1500
        .ColWidth(4) = 1417
        .ColWidth(5) = 1500
        .ColWidth(7) = 1500
        .ColWidth(6) = 1500

        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Fechas"
        .TextMatrix(1, 1) = "Hábiles"
        .TextMatrix(1, 2) = "Programadas"
        .TextMatrix(1, 3) = "Diferencia"
        .TextMatrix(1, 4) = "Fechas"
        .TextMatrix(1, 5) = "Hábiles"
        .TextMatrix(1, 6) = "Programadas"
        .TextMatrix(1, 7) = "Diferencia"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True

        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .Redraw = True

    End With

End Sub

' Ordena según el valor de la propiedad seleccionada

Private Sub Grid2_DblClick()

    If Alterar = 0 Then
        If Grid2.col = 0 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 11 Then
            
            If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Then
                MSFlexGridEdit Grid2, txt_FechaPlan, 32 ' Simula un espacio.
            Else
                
                validarFecha
                
                If nohay = 1 Then
                    nohay = 0

                    Exit Sub

                End If
                
                MSFlexGridEdit Grid2, txt_FechaPlan, 32 ' Simula un espacio.
            End If

        ElseIf Grid2.col = 12 Then
            
            If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Or Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "0" Then
                MSFlexGridEdit Grid2, Text4, 32 ' Simula un espacio.
            Else
                
                validarHoras
                
                If nohay2 = 1 Then
                    nohay2 = 0

                    Exit Sub

                End If
                
                MSFlexGridEdit Grid2, Text4, 32 ' Simula un espacio.
            End If
            
        ElseIf Grid2.col = 13 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        ElseIf Grid2.col = 14 Then
            MSFlexGridEdit Grid2, Text6, 32 ' Simula un espacio.
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)

    If Alterar = 0 Then
        If Grid2.col = 0 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
    
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If

        ElseIf Grid2.col = 11 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
    
            Else
                           
                If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Then
                    MSFlexGridEdit Grid2, txt_FechaPlan, KeyAscii ' Simula un espacio.
                Else
                    
                    validarFecha
                    
                    If nohay = 1 Then
                        nohay = 0

                        Exit Sub

                    End If
                    
                    MSFlexGridEdit Grid2, txt_FechaPlan, KeyAscii ' Simula un espacio.
                End If
                
            End If
        
        ElseIf Grid2.col = 12 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
    
            Else
                
                If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Or Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "0" Then
                    MSFlexGridEdit Grid2, Text4, KeyAscii ' Simula un espacio.
                Else
                    
                    validarHoras
                    
                    If nohay2 = 1 Then
                        nohay2 = 0

                        Exit Sub

                    End If
                    
                    MSFlexGridEdit Grid2, Text4, KeyAscii ' Simula un espacio.
                End If
                
            End If
            
        ElseIf Grid2.col = 13 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
    
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If

        ElseIf Grid2.col = 14 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
    
            Else
                MSFlexGridEdit Grid2, Text6, KeyAscii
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
       
            If Grid2.col = 11 Or Grid2.col = 12 Then
       
            Else
                s = Clipboard.GetText
                s = Replace(s, vbCrLf, vbCr)
                Grid2.Clip = s
                KeyCode = 0
            End If
        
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

Public Sub validarFecha()
    
    nohay = 0
    
    If Grid2.TextMatrix(Grid2.ROW, Grid2.col) <> "" Then
        If Not IsDate(Grid2.TextMatrix(Grid2.ROW, Grid2.col)) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            nohay = 1

            Exit Sub
            
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
            
            If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(2, 0) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 2
                columnafecha = 0
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(3, 0) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 3
                columnafecha = 0
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(4, 0) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 4
                columnafecha = 0
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(5, 0) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 5
                columnafecha = 0
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(2, 4) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 2
                columnafecha = 4
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(3, 4) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 3
                columnafecha = 4
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(4, 4) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 4
                columnafecha = 4
                nohay = 0
            ElseIf Grid2.TextMatrix(Grid2.ROW, Grid2.col) = GridFechas.TextMatrix(5, 4) Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Format(Grid2.TextMatrix(Grid2.ROW, Grid2.col), "DD/MM/YYYY")
                registroFecha = 5
                columnafecha = 4
                nohay = 0
            Else
                MsgBox "¡Fecha Fuera del rango a programar!", vbCritical, "Uniformes Altima"
                nohay = 1

                Exit Sub

            End If
            
            If nohay = 0 Then
                
                '--------------Minutos Planeados--------------------------------
                If Grid2.TextMatrix(Grid2.ROW, 12) = "0" Or Grid2.TextMatrix(Grid2.ROW, 12) = "" Or Not IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                    Grid2.TextMatrix(Grid2.ROW, 12) = 0
                    
                    minutosplan = 0

                    Exit Sub

                Else
                    
                    cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 12), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 12), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 12), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutosplan = CEntero + CDecimal
                    
                End If
                    
                '----------Minutos Programados----------------------------------
                If GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "" Then
                    
                    minutosprogramados = 0
                
                Else
                    
                    cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 2), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutosprogramados = CEntero + CDecimal
                    
                End If
                    
                '----------Minutos Habiles----------------------------------
                If GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "" Then
                
                    minutoshabiles = 0
                    
                Else
                    
                    cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 1), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutoshabiles = CEntero + CDecimal
                    
                End If
                    
                '-------------------------------------
                
                'Empieza a restar las hrs planeadas - Hrs programadas
                sumamin = minutosprogramados - minutosplan
                
                '--------------------------------------
                
                'Convierte los minutos programados ya sumados
                HrsDiferencia = sumamin / 60
                
                HrsDiferencia = Abs(HrsDiferencia)
                
                CEntero = Fix(HrsDiferencia)
                CDecimal = Abs(sumamin) - (CEntero * 60)
                
                cantidaddecimal = CDecimal
                
                If Len(cantidaddecimal) > 1 Then
                    cantidaddecimal = CDecimal
                Else
                    cantidaddecimal = "0" & cantidaddecimal
                End If
                
                If sumamin < 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "-" & CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                    End If
                    
                Else
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                    End If
                    
                End If
                
                '---------------------------------------------------
                
                'Empieza a sacar las horas diferencias
                MinTot = sumamin - minutoshabiles
                
                HrsDiferencia = MinTot / 60
                
                HrsDiferencia = Abs(HrsDiferencia)
                
                CEntero = Fix(HrsDiferencia)
                CDecimal = Abs(MinTot) - (CEntero * 60)
                
                cantidaddecimal = CDecimal
                
                If Len(cantidaddecimal) > 1 Then
                    cantidaddecimal = CDecimal
                Else
                    cantidaddecimal = "0" & cantidaddecimal
                End If
                
                If MinTot < 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = "-" & CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                    End If
                    
                Else
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                    End If
                    
                End If
            End If
        End If

    Else
        'Grid2.TextMatrix(Grid2.Row, 10) = 0
    End If

End Sub

Public Sub validarHoras()
    
    If Grid2.TextMatrix(Grid2.ROW, 11) = "" Then

        If Grid2.TextMatrix(Grid2.ROW, 12) = "" Then
        
        ElseIf Grid2.TextMatrix(Grid2.ROW, 12) = "0" Then
        
        ElseIf IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
            Grid2.TextMatrix(Grid2.ROW, 12) = Format(Grid2.TextMatrix(Grid2.ROW, 12), "####.00")
        End If
        
        nohay2 = 0
        
    ElseIf Not IsDate(Grid2.TextMatrix(Grid2.ROW, 11)) Then
        Grid2.TextMatrix(Grid2.ROW, 11) = ""
        
        If Grid2.TextMatrix(Grid2.ROW, 12) = "" Then
        
        ElseIf Grid2.TextMatrix(Grid2.ROW, 12) = "0" Then
        
        ElseIf IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
            Grid2.TextMatrix(Grid2.ROW, 12) = Format(Grid2.TextMatrix(Grid2.ROW, 12), "####.00")
        End If
        
        nohay2 = 0
        
    Else
        FechaAsignada = Format(Grid2.TextMatrix(Grid2.ROW, 11), "DD/MM/YYYY")
            
        If FechaAsignada = GridFechas.TextMatrix(2, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 2
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(3, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 3
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(4, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 4
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(5, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 5
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(2, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 2
            columnafecha = 4
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(3, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 3
            columnafecha = 4
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(4, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 4
            columnafecha = 4
            nohay = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(5, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 5
            columnafecha = 4
            nohay2 = 0
        Else
            MsgBox "¡Fecha Fuera del rango a programar!", vbCritical, "Uniformes Altima"
            nohay2 = 1

            Exit Sub

        End If
    
        If Grid2.TextMatrix(Grid2.ROW, 12) = "" Or Grid2.TextMatrix(Grid2.ROW, 12) = "0" Or Not IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
            Grid2.TextMatrix(Grid2.ROW, 12) = ""
            nohay2 = 0

            Exit Sub

        Else
            
            nohay2 = 0
            
            If Grid2.TextMatrix(Grid2.ROW, 12) = "" Or Grid2.TextMatrix(Grid2.ROW, 12) = "0" Or Not IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                
                minutosplan = 0

                Exit Sub

            Else
            
                'Formato con decimal
                Grid2.TextMatrix(Grid2.ROW, 12) = Format(Grid2.TextMatrix(Grid2.ROW, 12), "####.00")
    
                'Selecciona los enteros
                cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 12), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 12), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
    
                cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 12), 2)
    
                If cantidaddecimal < 60 Then
                    Grid2.TextMatrix(Grid2.ROW, 12) = cantidadentera & "." & cantidaddecimal
                    
                    cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 12), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 12), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 12), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutosplan = CEntero + CDecimal
                End If
            End If
            
            '----------Minutos Programados----------------------------------
            If GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "" Then
                    
                minutosprogramados = 0
            
            Else
                
                cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 2), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
                
                cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 2)
                                            
                cantidadentera = cantidadentera * 60
                
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
                
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
                 
                minutosprogramados = CEntero + CDecimal
            
            End If
                            
            '----------Minutos Habiles----------------------------------
            If GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "" Then
                                    
                minutoshabiles = 0
                
            Else
                                
                cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 1), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
                
                cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 2)
                                            
                cantidadentera = cantidadentera * 60
                
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
                
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
                
                minutoshabiles = CEntero + CDecimal
                            
            End If
                                
            '-------------------------------------
            'Empieza a restar las hrs planeadas - Hrs programadas
            sumamin = minutosprogramados - minutosplan
            
            'Convierte los mintos programados
            HrsDiferencia = sumamin / 60
            
            HrsDiferencia = Abs(HrsDiferencia)
            
            CEntero = Fix(HrsDiferencia)
            CDecimal = Abs(sumamin) - (CEntero * 60)
            
            cantidaddecimal = CDecimal
            
            If Len(cantidaddecimal) > 1 Then
                cantidaddecimal = CDecimal
            Else
                cantidaddecimal = "0" & cantidaddecimal
            End If
            
            If sumamin < 0 Then
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "-" & CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                
                If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                End If
                                
            Else
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                
                If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                End If
                                
            End If
                            
            'Empieza a sacar las horas diferencias
            MinTot = sumamin - minutoshabiles
            
            HrsDiferencia = MinTot / 60
            
            HrsDiferencia = Abs(HrsDiferencia)
            
            CEntero = Fix(HrsDiferencia)
            CDecimal = Abs(MinTot) - (CEntero * 60)
            
            cantidaddecimal = CDecimal
            
            If Len(cantidaddecimal) > 1 Then
                cantidaddecimal = CDecimal
            Else
                cantidaddecimal = "0" & cantidaddecimal
            End If
            
            If MinTot < 0 Then
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = "-" & CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                
                If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                End If
                
            Else
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                
                If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                End If
                
            End If
          
        End If
    End If

End Sub

Private Sub OcultarControles()
    Text2.Visible = False
    Text4.Visible = False
    Text5.Visible = False
    Text6.Visible = False
    txt_FechaRecibo.Visible = False
    txt_FechaPlan.Visible = False
    CboStatus.Visible = False
End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            Edt = MSFlexGrid
        
            If Grid2.col = 10 Then
            
            ElseIf Grid2.col = 11 Then
            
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

            ElseIf Grid2.col = 8 Then

                If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 10 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = Chr(KeyAscii)
                
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 11 Then

                If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = Chr(KeyAscii)
                
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 12 Then

                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 13 Then

                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If

            ElseIf Grid2.col = 14 Then

                If KeyAscii <> 39 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            End If

    End Select

    ' Mostrar Edt en la posición correcta.
    
    If Grid2.col = 8 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    ElseIf Grid2.col = 10 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        
    ElseIf Grid2.col = 11 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        
    Else
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    Edt.SetFocus
End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text4_Validate(KeepFocus As Boolean)
    
    nohay2 = 0
    
    If Grid2.TextMatrix(Grid2.ROW, 11) = "" Then

        If Text4.Text = "" Then
        
        ElseIf Text4.Text = "0" Then
        
        ElseIf IsNumeric(Text4.Text) Then
            Text4.Text = Format(Text4.Text, "####.00")
        End If
        
        nohay2 = 0
        
    ElseIf Not IsDate(Grid2.TextMatrix(Grid2.ROW, 11)) Then
        Grid2.TextMatrix(Grid2.ROW, 11) = ""
        
        If Text4.Text = "" Then
        
        ElseIf Text4.Text = "0" Then
        
        ElseIf IsNumeric(Text4.Text) Then
            Text4.Text = Format(Text4.Text, "####.00")
        End If
        
        nohay2 = 0
        
    Else
        FechaAsignada = Format(Grid2.TextMatrix(Grid2.ROW, 11), "DD/MM/YYYY")
            
        If FechaAsignada = GridFechas.TextMatrix(2, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 2
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(3, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 3
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(4, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 4
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(5, 0) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 5
            columnafecha = 0
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(2, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 2
            columnafecha = 4
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(3, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 3
            columnafecha = 4
            nohay2 = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(4, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 4
            columnafecha = 4
            nohay = 0
        ElseIf FechaAsignada = GridFechas.TextMatrix(5, 4) Then
            FechaAsignada = Format(FechaAsignada, "DD/MM/YYYY")
            registroFecha = 5
            columnafecha = 4
            nohay2 = 0
        Else
        
        End If
            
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
            nohay2 = 0
                
            If Text4.Text = "" Or Text4.Text = "0" Or Not IsNumeric(Text4.Text) Then
                
                minutosplan = 0

                Exit Sub

            Else
                    
                'Formato con decimal
                Text4 = Format(Text4, "####.00")
        
                'Selecciona los enteros
                cantidadentera = Mid(Text4, 1, InStr(1, Text4, ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
    
                cantidaddecimal = Right(Text4, 2)
        
                If cantidaddecimal < 60 Then
                    Text4.Text = cantidadentera & "." & cantidaddecimal
                        
                    cantidadentera = Mid(Text4, 1, InStr(1, Text4, ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                        
                    cantidaddecimal = Right(Text4, 2)
                                                    
                    cantidadentera = cantidadentera * 60
                        
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                        
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                        
                    minutosplan = CEntero + CDecimal
                        
                Else
                    'Si la cantidad decimal es mayor a 59 entonces _
                     el usuario debe introducir un numero menor
    
                    nohay2 = 1
                    MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                    If Text4.Visible = True Then
                        KeepFocus = True

                        Exit Sub

                    End If
                End If
                    
            End If
                
            '----------Minutos Programados----------------------------------
            If GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "" Then
                        
                minutosprogramados = 0
                
            Else
                    
                cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 2), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
                    
                cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 2)
                                                
                cantidadentera = cantidadentera * 60
                    
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
                    
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
                     
                minutosprogramados = CEntero + CDecimal
                
            End If
                                
            '----------Minutos Habiles----------------------------------
            If GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "" Then
                                        
                minutoshabiles = 0
                    
            Else
                                    
                cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 1), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
                    
                cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 2)
                                                
                cantidadentera = cantidadentera * 60
                    
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
                    
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
                    
                minutoshabiles = CEntero + CDecimal
                                
            End If
                                    
            '-------------------------------------
                
            'Empieza a sumar las hrs planeadas y Hrs programadas
            sumamin = minutosplan + minutosprogramados
                
            'Convierte los mintos programados
            HrsDiferencia = sumamin / 60
                
            HrsDiferencia = Abs(HrsDiferencia)
                
            CEntero = Fix(HrsDiferencia)
            CDecimal = Abs(sumamin) - (CEntero * 60)
                
            cantidaddecimal = CDecimal
                
            If Len(cantidaddecimal) > 1 Then
                cantidaddecimal = CDecimal
            Else
                cantidaddecimal = "0" & cantidaddecimal
            End If
                
            If sumamin < 0 Then
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "-" & CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                    
                If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                End If
                                    
            Else
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                    
                If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                End If
                                    
            End If
                                
            'Empieza a sacar las horas diferencias
            MinTot = sumamin - minutoshabiles
                
            HrsDiferencia = MinTot / 60
                
            HrsDiferencia = Abs(HrsDiferencia)
                
            CEntero = Fix(HrsDiferencia)
            CDecimal = Abs(MinTot) - (CEntero * 60)
                
            cantidaddecimal = CDecimal
                
            If Len(cantidaddecimal) > 1 Then
                cantidaddecimal = CDecimal
            Else
                cantidaddecimal = "0" & cantidaddecimal
            End If
                
            If MinTot < 0 Then
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = "-" & CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                    
                If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                End If
                    
            Else
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = CEntero & "." & cantidaddecimal
                HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                    
                If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                End If
                    
            End If
                                            
        Else
            
            nohay2 = 1
            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

            If Text4.Visible = True Then
                KeepFocus = True
            End If
                
        End If
       
    End If

End Sub

Private Sub CboStatus_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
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

Sub Text4_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text4_Validate (False)

        If nohay2 = 0 Then
            EditKeyCode Grid2, Text4, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text4, KeyCode, Shift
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

    Select Case KeyCode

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
    ElseIf txt_FechaRecibo.Visible = True Then
        Grid2 = txt_FechaRecibo
        txt_FechaRecibo.Visible = False
    ElseIf txt_FechaPlan.Visible = True Then
        Grid2 = txt_FechaPlan
        txt_FechaPlan.Visible = False
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    Else

        If Text2.Visible = False Then

            Exit Sub

        ElseIf Text4.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text6.Visible = False Then

            Exit Sub

        ElseIf txt_FechaRecibo.Visible = False Then

            Exit Sub

        ElseIf txt_FechaPlan.Visible = False Then

            Exit Sub

        ElseIf CboStatus.Visible = False Then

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
    ElseIf txt_FechaRecibo.Visible = True Then
        Grid2 = txt_FechaRecibo
        txt_FechaRecibo.Visible = False
    ElseIf txt_FechaPlan.Visible = True Then
        Grid2 = txt_FechaPlan
        txt_FechaPlan.Visible = False
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    Else

        If Text2.Visible = False Then

            Exit Sub

        ElseIf Text4.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text6.Visible = False Then

            Exit Sub

        ElseIf txt_FechaRecibo.Visible = False Then

            Exit Sub

        ElseIf txt_FechaPlan.Visible = False Then

            Exit Sub

        ElseIf CboStatus.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub cmdBuscar_Click()

    If ComboProcesos.Text = "" Then
        MsgBox "Seleccione un Proceso para realizar la busqueda.", vbCritical, "Uniformes Altima"
        ComboProcesos.SetFocus
    Else

        If Text1.Text = "" Then
            ComboProcesos_Validate (False)
        End If
        
        If cmdBuscar.Caption <> "Cancelar" Then
            'Consulta para traer los datos de acuerdo al No de Pedido
            
            If Text3.Text = "" And Text7.Text = "" And Check1.value = 0 Then
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta513 " & Text1.Text, mi_conexion, mi_recordset, False, False)
                
            ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Text7.Text = "" And Check1.value = 0 Then
    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta514 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)
                
            ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Text7.Text <> "" And Check1.value = 0 Then
    
                stringfecha1 = Format$(DT2, "dd/mm/yyyy")
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta515 " & Text1.Text & ",'" & Text3.Text & "','" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
    
            ElseIf ComboProcesos.Text <> "" And Text3.Text = "" And Text7.Text <> "" And Check1.value = 0 Then
    
                stringfecha1 = Format$(DT2, "dd/mm/yyyy")
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta516 " & Text1.Text & ",'" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
            
            ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Check1.value = 1 Then
                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta517 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

            ElseIf ComboProcesos.Text <> "" And Text3.Text = "" And Check1.value = 1 Then

                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute Consulta518 " & Text1.Text, mi_conexion, mi_recordset, False, False)

            End If
    
            If mi_recordset.BOF Then
                MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"
                ComboProcesos.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else
            
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                ComboProcesos.Locked = True
                Text3.Locked = True
                Text7.Locked = True
                dt1.Enabled = False
                Check1.Enabled = True

                cmdModificar.Enabled = IIf(oUsuario.EsGerente Or oUsuario.EsAdministrador Or (oUsuario.UsuarioId = 48 Or oUsuario.UsuarioId = 52), True, False)  '48=Lorena Perez 52=Elena Camargo
                
                CabeceraGrid
                CabeceraGridFechas

                mi_recordset.Close
                Set mi_recordset = Nothing

                CargaGridProceso
                CargaGridFechas
                
                Grid2.Enabled = True
                Grid2.Visible = True
                GridFechas.Enabled = True
                GridFechas.Visible = True
                Grid2.SetFocus
            End If
            
            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            Text1.Text = ""
            Text3.Text = ""
            Text7.Text = ""
            Text3.Locked = False
            Text7.Locked = False
            Check1.Enabled = True
            Check1.value = 0
            ComboProcesos.Locked = False
            LlenaComboProcesos
            Text3.Locked = False
            OcultarControles
            cmdModificar.Enabled = False
            ComboProcesos.SetFocus
            dt1.Enabled = True
            dt1.value = Date
            Grid2.Clear
            Grid2.Enabled = False
            Grid2.Visible = False
            GridFechas.Clear
            GridFechas.Enabled = False
            GridFechas.Visible = False
        End If
    End If

End Sub

Public Sub CargaGridProceso()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer

    'Consulta para traer los datos de acuerdo al No de Pedido
    
    If Text3.Text = "" And Text7.Text = "" And Check1.value = 0 Then
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta519 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
    ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Text7.Text = "" And Check1.value = 0 Then

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta520 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)
        
    ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Text7.Text <> "" And Check1.value = 0 Then

        stringfecha1 = Format$(DT2, "dd/mm/yyyy")
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta521 " & Text1.Text & ",'" & Text3.Text & "','" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    ElseIf ComboProcesos.Text <> "" And Text3.Text = "" And Text7.Text <> "" And Check1.value = 0 Then

        stringfecha1 = Format$(DT2, "dd/mm/yyyy")
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta522 " & Text1.Text & ",'" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
    
    ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Check1.value = 1 Then
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta523 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

    ElseIf ComboProcesos.Text <> "" And Text3.Text = "" And Check1.value = 1 Then

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta524 " & Text1.Text, mi_conexion, mi_recordset, False, False)

    End If

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NoPedido"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Consec"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Coord"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "TiempoProceso"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecRecTela"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecPlaneada"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "NomCliente"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "PrendasTotales"
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "FechaEntrega"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF
                
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4  'NoPedido
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label42  'Cliente
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'Clave
        Grid2.TextMatrix(i, 7) = Label30  'PrendasTotales
        Grid2.TextMatrix(i, 8) = Label18  'Status
        Grid2.TextMatrix(i, 9) = Label17  'Color
        
        If Label21 = "." Then
            Grid2.TextMatrix(i, 10) = ""
        Else
            Grid2.TextMatrix(i, 10) = Label21 'Fecha Rec. Tela
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""  'Fecha Planeada
        Else
            Grid2.TextMatrix(i, 11) = Label33 'Fecha Planeada
        End If
        
        If Label19 = 0 Then
            Grid2.TextMatrix(i, 12) = Label19 'Consec
        Else
            Grid2.TextMatrix(i, 12) = Label19 'Consec
            Grid2.TextMatrix(i, 12) = Format(Grid2.TextMatrix(i, 12), "####.00")
        End If
        
        If Label22 = "." Then
            Grid2.TextMatrix(i, 13) = ""  'Programa
        Else
            Grid2.TextMatrix(i, 13) = Label22  'Programa
        End If
        
        If Label20 = "." Then
            Grid2.TextMatrix(i, 14) = ""  'Comentarios
        Else
            Grid2.TextMatrix(i, 14) = Label20  'Comentarios
        End If
        
        If Label32 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha Real
        Else
            Grid2.TextMatrix(i, 15) = Label32 'Fecha Real
        End If
        
        If Label34 = "." Then
            Grid2.TextMatrix(i, 16) = ""  'Realizo
        Else
            Grid2.TextMatrix(i, 16) = Label34  'Realizo
        End If
        
        Grid2.TextMatrix(i, 17) = Label31  'FechaEntrega
        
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

Public Sub CargaGridProcesoPrograma()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta525 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NoPedido"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Consec"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Coord"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "TiempoProceso"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecRecTela"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecPlaneada"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "NomCliente"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "PrendasTotales"
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "FechaEntrega"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF
                
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4  'NoPedido
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label42  'Cliente
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'Clave
        Grid2.TextMatrix(i, 7) = Label30  'PrendasTotales
        Grid2.TextMatrix(i, 8) = Label18  'Status
        Grid2.TextMatrix(i, 9) = Label17  'Color
        
        If Label21 = "." Then
            Grid2.TextMatrix(i, 10) = ""
        Else
            Grid2.TextMatrix(i, 10) = Label21 'Fecha Rec. Tela
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""  'Fecha Planeada
        Else
            Grid2.TextMatrix(i, 11) = Label33 'Fecha Planeada
        End If
        
        'Grid2.TextMatrix(i, 10) = Label19 'Tiempo Proceso
        If Label19 = 0 Then
            Grid2.TextMatrix(i, 12) = Label19 'Consec
        Else
            Grid2.TextMatrix(i, 12) = Label19 'Consec
            Grid2.TextMatrix(i, 12) = Format(Grid2.TextMatrix(i, 12), "####.00")
        End If
        
        If Label22 = "." Then
            Grid2.TextMatrix(i, 13) = ""  'Programa
        Else
            Grid2.TextMatrix(i, 13) = Label22  'Programa
        End If
        
        If Label20 = "." Then
            Grid2.TextMatrix(i, 14) = ""  'Comentarios
        Else
            Grid2.TextMatrix(i, 14) = Label20  'Comentarios
        End If

        If Label32 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha Real
        Else
            Grid2.TextMatrix(i, 15) = Label32 'Fecha Real
        End If
        
        If Label34 = "." Then
            Grid2.TextMatrix(i, 16) = ""  'Realizo
        Else
            Grid2.TextMatrix(i, 16) = Label34  'Realizo
        End If
        
        Grid2.TextMatrix(i, 17) = Label31  'FechaEntrega
        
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

Public Sub CargaGridProcesoProgramaFecha()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta526 " & Text1.Text & ",'" & Text3.Text & "','" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NoPedido"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Consec"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Coord"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "TiempoProceso"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecRecTela"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecPlaneada"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "NomCliente"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "PrendasTotales"
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "FechaEntrega"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF
                
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4  'NoPedido
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label42  'Cliente
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'Clave
        Grid2.TextMatrix(i, 7) = Label30  'PrendasTotales
        Grid2.TextMatrix(i, 8) = Label18  'Status
        Grid2.TextMatrix(i, 9) = Label17  'Color
        
        If Label21 = "." Then
            Grid2.TextMatrix(i, 10) = ""
        Else
            Grid2.TextMatrix(i, 10) = Label21 'Fecha Rec. Tela
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""  'Fecha Planeada
        Else
            Grid2.TextMatrix(i, 11) = Label33 'Fecha Planeada
        End If
        
        'Grid2.TextMatrix(i, 10) = Label19 'Tiempo Proceso
        If Label19 = 0 Then
            Grid2.TextMatrix(i, 12) = Label19 'Consec
        Else
            Grid2.TextMatrix(i, 12) = Label19 'Consec
            Grid2.TextMatrix(i, 12) = Format(Grid2.TextMatrix(i, 12), "####.00")
        End If
        
        If Label22 = "." Then
            Grid2.TextMatrix(i, 13) = ""  'Programa
        Else
            Grid2.TextMatrix(i, 13) = Label22  'Programa
        End If
        
        If Label20 = "." Then
            Grid2.TextMatrix(i, 14) = ""  'Comentarios
        Else
            Grid2.TextMatrix(i, 14) = Label20  'Comentarios
        End If

        If Label32 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha Real
        Else
            Grid2.TextMatrix(i, 15) = Label32 'Fecha Real
        End If
        
        If Label34 = "." Then
            Grid2.TextMatrix(i, 16) = ""  'Realizo
        Else
            Grid2.TextMatrix(i, 16) = Label34  'Realizo
        End If
        
        Grid2.TextMatrix(i, 17) = Label31  'FechaEntrega
        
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

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta527 " & Text1.Text & ",'" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Secuencia"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "NoPedido"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Consec"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Coord"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "StatusTela"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "TiempoProceso"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Comentarios"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "FecRecTela"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "FecPlaneada"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "NomCliente"
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "PrendasTotales"
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "FechaEntrega"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "FecReal"
    Set Label34.DataSource = mi_recordset
    Label34.DataField = "Realizo"
    
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF
                
        If Label2 = "." Then
            Grid2.TextMatrix(i, 0) = ""  'Secuencia
        Else
            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        End If
        
        Grid2.TextMatrix(i, 1) = Label4  'NoPedido
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label42  'Cliente
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'Clave
        Grid2.TextMatrix(i, 7) = Label30  'PrendasTotales
        Grid2.TextMatrix(i, 8) = Label18  'Status
        Grid2.TextMatrix(i, 9) = Label17  'Color
        
        If Label21 = "." Then
            Grid2.TextMatrix(i, 10) = ""
        Else
            Grid2.TextMatrix(i, 10) = Label21 'Fecha Rec. Tela
        End If
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 11) = ""  'Fecha Planeada
        Else
            Grid2.TextMatrix(i, 11) = Label33 'Fecha Planeada
        End If
        
        If Label19 = 0 Then
            Grid2.TextMatrix(i, 12) = Label19 'Consec
        Else
            Grid2.TextMatrix(i, 12) = Label19 'Consec
            Grid2.TextMatrix(i, 12) = Format(Grid2.TextMatrix(i, 12), "####.00")
        End If
        
        If Label22 = "." Then
            Grid2.TextMatrix(i, 13) = ""  'Programa
        Else
            Grid2.TextMatrix(i, 13) = Label22  'Programa
        End If
        
        If Label20 = "." Then
            Grid2.TextMatrix(i, 14) = ""  'Comentarios
        Else
            Grid2.TextMatrix(i, 14) = Label20  'Comentarios
        End If

        If Label32 = "01/01/1900" Then
            Grid2.TextMatrix(i, 15) = ""  'Fecha Real
        Else
            Grid2.TextMatrix(i, 15) = Label32 'Fecha Real
        End If
        
        If Label34 = "." Then
            Grid2.TextMatrix(i, 16) = ""  'Realizo
        Else
            Grid2.TextMatrix(i, 16) = Label34  'Realizo
        End If
        
        Grid2.TextMatrix(i, 17) = Label31  'FechaEntrega
        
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

Public Sub CargaGridFechas()

    'Procedimiento para llenar el grid2 o tabla
    Dim i            As Integer, a As Integer

    Dim stringfecha1 As String, stringfecha2 As String
    
    stringfecha1 = dt1.value
    stringfecha2 = DateAdd("D", 7, dt1)
    
    stringfecha1 = Format$(stringfecha1, "dd/mm/yyyy")
    stringfecha2 = Format$(stringfecha2, "dd/mm/yyyy")
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta528 '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    Set Label23.DataSource = mi_recordset
    Label23.DataField = "Fecha"
    Set Label25.DataSource = mi_recordset
    Label25.DataField = "HorasHabiles"
    Set Label26.DataSource = mi_recordset
    Label26.DataField = "HorasProgramadas"
    Set Label27.DataSource = mi_recordset
    Label27.DataField = "ExcedenteFaltante"

    GridFechas.Rows = mi_recordset.RecordCount - 2

    i = 2
    a = 2

    While Not mi_recordset.EOF

        If i < 6 Then
            GridFechas.TextMatrix(i, 0) = Label23  'NoPedido

            If Label25 = 0 Then
                GridFechas.TextMatrix(i, 1) = Label25 'Consec
            Else
                GridFechas.TextMatrix(i, 1) = Label25 'Consec
                GridFechas.TextMatrix(i, 1) = Format(GridFechas.TextMatrix(i, 1), "####.00")
            End If
            
            If Label26 = 0 Then
                GridFechas.TextMatrix(i, 2) = Label26 'Consec
            Else
                GridFechas.TextMatrix(i, 2) = Label26 'Consec
                GridFechas.TextMatrix(i, 2) = Format(GridFechas.TextMatrix(i, 2), "####.00")
            End If
            
            If Label27 = 0 Then
                GridFechas.TextMatrix(i, 3) = Label27 'Consec
            Else
                GridFechas.TextMatrix(i, 3) = Label27 'Consec
                GridFechas.TextMatrix(i, 3) = Format(GridFechas.TextMatrix(i, 3), "####.00")
            End If
            
        Else
            GridFechas.TextMatrix(a, 4) = Label23  'NoPedido
            
            If Label25 = 0 Then
                GridFechas.TextMatrix(a, 5) = Label25 'Consec
            Else
                GridFechas.TextMatrix(a, 5) = Label25 'Consec
                GridFechas.TextMatrix(a, 5) = Format(GridFechas.TextMatrix(a, 5), "####.00")
            End If
            
            If Label26 = 0 Then
                GridFechas.TextMatrix(a, 6) = Label26 'Consec
            Else
                GridFechas.TextMatrix(a, 6) = Label26 'Consec
                GridFechas.TextMatrix(a, 6) = Format(GridFechas.TextMatrix(a, 6), "####.00")
            End If
            
            If Label27 = 0 Then
                GridFechas.TextMatrix(a, 7) = Label27 'Consec
            Else
                GridFechas.TextMatrix(a, 7) = Label27 'Consec
                GridFechas.TextMatrix(a, 7) = Format(GridFechas.TextMatrix(a, 7), "####.00")
            End If
            
        End If
        
        Dim r As Integer, c As Integer

        mi_recordset.MoveNext
        
        If i = 5 Then
            i = i + 1
            a = 2
        Else
            i = i + 1
            a = a + 1
        End If

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Se colorea la comuna de Fechas
    For r = 2 To GridFechas.Rows - 1
        c = 0
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &HA68CF0: GridFechas.FillStyle = flexFillSingle
    Next
    
    For r = 2 To GridFechas.Rows - 1
        c = 4
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &HA68CF0: GridFechas.FillStyle = flexFillSingle
    Next
    
    'Se colorea la columna de Horas Habiles
    For r = 2 To GridFechas.Rows - 1
        c = 1
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &HB8D8C2: GridFechas.FillStyle = flexFillSingle
    Next
    
    For r = 2 To GridFechas.Rows - 1
        c = 5
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &HB8D8C2: GridFechas.FillStyle = flexFillSingle
    Next
    
    'Se colorea la columna de Horas Programadas
    For r = 2 To GridFechas.Rows - 1
        c = 2
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &H96C8D8: GridFechas.FillStyle = flexFillSingle
    Next
    
    For r = 2 To GridFechas.Rows - 1
        c = 6
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &H96C8D8: GridFechas.FillStyle = flexFillSingle
    Next
    
    'Se colorea la columna de diferencia
    For r = 2 To GridFechas.Rows - 1
        c = 3
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &HC4CECA: GridFechas.FillStyle = flexFillSingle
    Next
    
    For r = 2 To GridFechas.Rows - 1
        c = 7
        r = r
        GridFechas.ROW = r: GridFechas.col = c:
        GridFechas.FillStyle = flexFillRepeat: GridFechas.CellBackColor = &HC4CECA: GridFechas.FillStyle = flexFillSingle
    Next
    
End Sub

Private Sub cmdModificar_Click()

    Dim a      As Integer

    Dim fecmes As String, FecMesEnc As String
    cmdBuscar.Visible = False
    
    If Text3.Text = "" And Text7.Text = "" And Check1.value = 0 Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta529 " & Text1.Text, mi_conexion, mi_recordset, False, False)
        
    ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Text7.Text = "" And Check1.value = 0 Then

        'Consulta para traer los datos de acuerdo al No de Pedido

        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta530 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)
        
    ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Text7.Text <> "" And Check1.value = 0 Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        stringfecha1 = Format$(DT2, "dd/mm/yyyy")
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta531 " & Text1.Text & ",'" & Text3.Text & "','" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    ElseIf ComboProcesos.Text <> "" And Text3.Text = "" And Text7.Text <> "" And Check1.value = 0 Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        stringfecha1 = Format$(DT2, "dd/mm/yyyy")
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta532 " & Text1.Text & ",'" & Format(stringfecha1, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
    
    ElseIf ComboProcesos.Text <> "" And Text3.Text <> "" And Check1.value = 1 Then
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta533 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

    ElseIf ComboProcesos.Text <> "" And Text3.Text = "" And Check1.value = 1 Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta534 " & Text1.Text, mi_conexion, mi_recordset, False, False)

    End If

    If mi_recordset.BOF Then
        MsgBox "No hay registros con ese proceso o ese programa que busca", vbCritical, "Uniformes Altima"
        mi_recordset.Close
        Set mi_recordset = Nothing
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing

        If CboStatus.Visible = True Then
            If CboStatus.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "F"
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = CboStatus.Text
            End If

        ElseIf Text2.Visible = True Then

            If Text2.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
            End If
        
        ElseIf Text4.Visible = True Then

            If Text4.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text4.Text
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
        
        ElseIf txt_FechaRecibo.Visible = True Then

            If txt_FechaRecibo.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = txt_FechaRecibo.Text
            End If
            
        ElseIf txt_FechaPlan.Visible = True Then

            If txt_FechaPlan.Text = "" Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = txt_FechaPlan.Text
            End If
            
        End If

        OcultarControles

        Dim i As Integer

        FProceso.Visible = True
        Set_Barra
        LbProceso.Caption = " Espere un momento mientra se modifican los registros."
        LbCaso.Caption = "Modificando..."
        RegTot = Grid2.Rows
        
        'Procedimiento que actualiza registros
        
        For i = 2 To Grid2.Rows - 1

            'Barra de Estado del porcentaje que se & _
             va recorriendo de acuerdo al guardado

            If i <= Grid2.Rows Then
                DibujaBarra (i / RegTot)
            End If

            If Grid2.TextMatrix(i, 0) = "" Then
                Grid2.TextMatrix(i, 0) = "."
            End If

            If Grid2.TextMatrix(i, 8) = "" Then
                Grid2.TextMatrix(i, 8) = "F"
            ElseIf Grid2.TextMatrix(i, 8) = "F" Or Grid2.TextMatrix(i, 8) = "P" Or Grid2.TextMatrix(i, 8) = "C" Then

            Else
                Grid2.TextMatrix(i, 8) = "F"
            End If
                
            If Grid2.TextMatrix(i, 10) = "" Then
                Grid2.TextMatrix(i, 10) = "."
            ElseIf IsDate(Grid2.TextMatrix(i, 10)) Then
                    
            Else
                Grid2.TextMatrix(i, 10) = "."
            End If
                
            If Grid2.TextMatrix(i, 11) = "" Then
                Grid2.TextMatrix(i, 11) = "01/01/1900"
                Grid2.TextMatrix(i, 11) = Format(Grid2.TextMatrix(i, 11), "dd/mm/yyyy")
            ElseIf IsDate(Grid2.TextMatrix(i, 11)) Then
                fecmes = Grid2.TextMatrix(i, 11)
                Grid2.TextMatrix(i, 11) = Format(Grid2.TextMatrix(i, 11), "dd/mm/yyyy")
            Else
                Grid2.TextMatrix(i, 11) = "01/01/1900"
                Grid2.TextMatrix(i, 11) = Format(Grid2.TextMatrix(i, 11), "dd/mm/yyyy")
            End If
                
            If Grid2.TextMatrix(i, 12) = "" Then
                Grid2.TextMatrix(i, 12) = 0
            ElseIf Not IsNumeric(Grid2.TextMatrix(i, 12)) Then
                Grid2.TextMatrix(i, 12) = 0
            End If

            If Grid2.TextMatrix(i, 13) = "" Then
                Grid2.TextMatrix(i, 13) = "."
            End If
                
            If Grid2.TextMatrix(i, 14) = "" Then
                Grid2.TextMatrix(i, 14) = "."
            End If
                
            'Comando que actualiza un registro
                
            Query = "Execute Actualizar105 "
            Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
            Query = Query & "'" & Grid2.TextMatrix(i, 0) & "'"
                
            Set mi_comando = New ADODB.Command
            Set mi_comando = Nothing
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            'Comando que actualiza un registro
                
            Query = "Execute Actualizar106 "
            Query = Query & "" & Text1.Text & ","
            Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
            Query = Query & "'" & Format(Grid2.TextMatrix(i, 11), "yyyymmdd") & "',"
            Query = Query & "" & Grid2.TextMatrix(i, 12) & ","
            Query = Query & "'" & Grid2.TextMatrix(i, 14) & "'"
                
            Set mi_comando = New ADODB.Command
            Set mi_comando = Nothing
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                    
            Query = "Execute Actualizar107 "
            Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
            Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
            Query = Query & "'" & Grid2.TextMatrix(i, 13) & "'"
                
            Set mi_comando = New ADODB.Command
            Set mi_comando = Nothing
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
            '-*-*-*-*-*-*-*-Vuelve a cambiar o limpiar los campos del grid -*-*-*-*-*-*-*-*-*-*
                
            If Grid2.TextMatrix(i, 0) = "." Then
                Grid2.TextMatrix(i, 0) = ""
            End If

            If Grid2.TextMatrix(i, 8) = "" Then
                Grid2.TextMatrix(i, 8) = "F"
            ElseIf Grid2.TextMatrix(i, 8) = "F" Or Grid2.TextMatrix(i, 8) = "P" Or Grid2.TextMatrix(i, 8) = "C" Then

            Else
                Grid2.TextMatrix(i, 8) = "F"
            End If
                
            If Grid2.TextMatrix(i, 10) = "." Then
                Grid2.TextMatrix(i, 10) = ""
            ElseIf IsDate(Grid2.TextMatrix(i, 10)) Then
                    
            Else
                Grid2.TextMatrix(i, 10) = ""
            End If
                
            If Grid2.TextMatrix(i, 11) = "01/01/1900" Then
                Grid2.TextMatrix(i, 11) = ""
                    
            ElseIf IsDate(Grid2.TextMatrix(i, 11)) Then
                Grid2.TextMatrix(i, 11) = fecmes
            Else
                Grid2.TextMatrix(i, 11) = ""
            
            End If
                
            If Grid2.TextMatrix(i, 12) = "" Then
                Grid2.TextMatrix(i, 12) = 0
            ElseIf Not IsNumeric(Grid2.TextMatrix(i, 12)) Then
                Grid2.TextMatrix(i, 12) = 0
            End If

            If Grid2.TextMatrix(i, 13) = "." Then
                Grid2.TextMatrix(i, 13) = ""
            End If
                
            If Grid2.TextMatrix(i, 14) = "." Then
                Grid2.TextMatrix(i, 14) = ""
            End If
                
            '-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*-*
                    
        Next i
        
        Set mi_comando = New ADODB.Command
        
        a = 2

        For i = 2 To 9

            If i < 6 Then
                
                FecMesEnc = Format(GridFechas.TextMatrix(i, 0), "dd/mm/yyyy")
                
                'Comando que actualiza un registro
                
                Query = "Execute Actualizar108 "
                Query = Query & "'" & Format(FecMesEnc, "yyyymmdd") & "',"
                Query = Query & "" & GridFechas.TextMatrix(i, 1) & ","
                Query = Query & "" & GridFechas.TextMatrix(i, 2) & ","
                Query = Query & "" & GridFechas.TextMatrix(i, 3) & ""
                
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            Else
                
                FecMesEnc = Format(GridFechas.TextMatrix(a, 4), "dd/mm/yyyy")
                
                'Comando que actualiza un registro
                
                Query = "Execute Actualizar109 "
                Query = Query & "'" & Format(FecMesEnc, "yyyymmdd") & "',"
                Query = Query & "" & GridFechas.TextMatrix(a, 5) & ","
                Query = Query & "" & GridFechas.TextMatrix(a, 6) & ","
                Query = Query & "" & GridFechas.TextMatrix(a, 7) & ""
                
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            End If
            
            If i = 5 Then
                a = 2
            Else
                a = a + 1
            End If
            
        Next
        
        Set mi_comando = Nothing
        
        FProceso.Visible = False

        If registro > 0 Then
            MsgBox "Los registros han sido modificados", vbInformation + vbOKOnly
        End If
    End If
 cmdBuscar.Visible = True
    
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

Private Sub Text3_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Sub Text6_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text6, KeyCode, Shift
End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)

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

Sub txt_FechaRecibo_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        txt_FechaRecibo_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, txt_FechaRecibo, KeyCode, Shift
        End If
    
    ElseIf KeyCode = 115 Or KeyCode = 117 Then
        
        Dim fCal As Calend

        Set fCal = New Calend
        FechaEscogida = ""
        
        'llama la pantalla del calendario
        Call Calend.Cargar(FechaEscogida)
        
        Set fCal = Nothing
        txt_FechaRecibo = ""
        txt_FechaRecibo = FechaEscogida
        
    Else
        EditKeyCode Grid2, txt_FechaRecibo, KeyCode, Shift
    End If

End Sub

Private Sub txt_FechaRecibo_KeyPress(KeyAscii As Integer)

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

    If KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        txt_FechaPlan_Validate (False)

        If nohay = 0 Then
            EditKeyCode Grid2, txt_FechaPlan, KeyCode, Shift
        End If
    
    ElseIf KeyCode = 115 Or KeyCode = 117 Then
        
        Dim fCal As Calend

        Set fCal = New Calend
        FechaEscogida = ""
        
        Call Calend.Cargar(FechaEscogida)
        
        Set fCal = Nothing
        txt_FechaPlan = ""
        txt_FechaPlan = FechaEscogida
    
    Else
        EditKeyCode Grid2, txt_FechaPlan, KeyCode, Shift
    End If

End Sub

Private Sub txt_FechaPlan_Validate(KeepFocus As Boolean)
    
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
            
            If txt_FechaPlan = GridFechas.TextMatrix(2, 0) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 2
                columnafecha = 0
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(3, 0) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 3
                columnafecha = 0
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(4, 0) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 4
                columnafecha = 0
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(5, 0) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 5
                columnafecha = 0
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(2, 4) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 2
                columnafecha = 4
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(3, 4) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 3
                columnafecha = 4
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(4, 4) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 4
                columnafecha = 4
                nohay = 0
            ElseIf txt_FechaPlan = GridFechas.TextMatrix(5, 4) Then
                txt_FechaPlan = Format(txt_FechaPlan, "DD/MM/YYYY")
                registroFecha = 5
                columnafecha = 4
                nohay = 0
            Else
                MsgBox "Debes ingresar una fecha existente en el Encabezado", vbCritical, "Uniformes Altima"
                txt_FechaPlan.SetFocus
                nohay = 1

                If txt_FechaPlan.Visible = True Then
                    KeepFocus = True
                End If
            End If
            
            If nohay = 0 Then
                
                '--------------Minutos Planeados--------------------------------
                If Grid2.TextMatrix(Grid2.ROW, 12) = "0" Or Grid2.TextMatrix(Grid2.ROW, 12) = "" Or Not IsNumeric(Grid2.TextMatrix(Grid2.ROW, 12)) Then
                    Grid2.TextMatrix(Grid2.ROW, 12) = 0
                    
                    minutosplan = 0

                    Exit Sub

                Else
                    
                    cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 12), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 12), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 12), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutosplan = CEntero + CDecimal
                    
                End If
                    
                '----------Minutos Programados----------------------------------
                If GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "" Then
                    
                    minutosprogramados = 0
                
                Else
                    
                    cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 2), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 2), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutosprogramados = CEntero + CDecimal
                    
                End If
                    
                '----------Minutos Habiles----------------------------------
                If GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "0" Or GridFechas.TextMatrix(registroFecha, columnafecha + 1) = "" Then
                
                    minutoshabiles = 0
                    
                Else
                    
                    cantidadentera = Mid(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 1, InStr(1, GridFechas.TextMatrix(registroFecha, columnafecha + 1), ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(GridFechas.TextMatrix(registroFecha, columnafecha + 1), 2)
                                                
                    cantidadentera = cantidadentera * 60
                    
                    If cantidaddecimal <> 0 Then
                        cantidaddecimal = Format$(cantidaddecimal, "##")
                    End If
                    
                    CEntero = cantidadentera
                    CDecimal = cantidaddecimal
                    
                    minutoshabiles = CEntero + CDecimal
                    
                End If
                    
                '-------------------------------------
                
                'Empieza a sumar las hrs planeadas y Hrs programadas
                sumamin = minutosplan + minutosprogramados
                
                '--------------------------------------
                
                'Convierte los minutos programados ya sumados
                HrsDiferencia = sumamin / 60
                
                HrsDiferencia = Abs(HrsDiferencia)
                
                CEntero = Fix(HrsDiferencia)
                CDecimal = Abs(sumamin) - (CEntero * 60)
                
                cantidaddecimal = CDecimal
                
                If Len(cantidaddecimal) > 1 Then
                    cantidaddecimal = CDecimal
                Else
                    cantidaddecimal = "0" & cantidaddecimal
                End If
                
                If sumamin < 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = "-" & CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                    End If
                    
                Else
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 2)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 2) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 2) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 2) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 2), "####.00")
                    End If
                    
                End If
                
                '---------------------------------------------------
                
                'Empieza a sacar las horas diferencias
                MinTot = sumamin - minutoshabiles
                
                HrsDiferencia = MinTot / 60
                
                HrsDiferencia = Abs(HrsDiferencia)
                
                CEntero = Fix(HrsDiferencia)
                CDecimal = Abs(MinTot) - (CEntero * 60)
                
                cantidaddecimal = CDecimal
                
                If Len(cantidaddecimal) > 1 Then
                    cantidaddecimal = CDecimal
                Else
                    cantidaddecimal = "0" & cantidaddecimal
                End If
                
                If MinTot < 0 Then
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = "-" & CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                    End If
                    
                Else
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = CEntero & "." & cantidaddecimal
                    HrsDiferencia = GridFechas.TextMatrix(registroFecha, columnafecha + 3)
                    GridFechas.TextMatrix(registroFecha, columnafecha + 3) = HrsDiferencia
                    
                    If GridFechas.TextMatrix(registroFecha, columnafecha + 3) <> 0 Then
                        GridFechas.TextMatrix(registroFecha, columnafecha + 3) = Format(GridFechas.TextMatrix(registroFecha, columnafecha + 3), "####.00")
                    End If
                    
                End If
            End If
        End If

    Else
    
    End If

End Sub

Private Sub txt_FechaPlan_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub txt_FechaRecibo_Validate(KeepFocus As Boolean)

    Dim i As Integer, a As Integer
    
    nohay = 0

    If txt_FechaRecibo <> "" Then
        If Not IsDate(txt_FechaRecibo) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            txt_FechaRecibo.SetFocus
            nohay = 1

            If txt_FechaRecibo.Visible = True Then
                KeepFocus = True
            End If
            
        Else
            txt_FechaRecibo = Format(txt_FechaRecibo, "DD/MM/YYYY")
            nohay = 0
        End If
    End If

End Sub

Private Sub ComboProcesos_Validate(Cancel As Boolean)
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta540 '" & ComboProcesos.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Text1.Text = mi_recordset("CveProceso").value
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
     
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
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


