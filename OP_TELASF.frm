VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form OP_TELASF 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Consulta de OP de telas faltantes"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11610
   Icon            =   "OP_TELASF.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   11610
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text10 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   7740
      TabIndex        =   64
      Top             =   780
      Width           =   1815
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   5160
      TabIndex        =   63
      Top             =   780
      Width           =   1815
   End
   Begin VB.TextBox Text8 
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
      Left            =   2760
      TabIndex        =   61
      Top             =   780
      Width           =   1455
   End
   Begin VB.TextBox Text7 
      BackColor       =   &H00C0C0C0&
      Height          =   255
      Left            =   8520
      TabIndex        =   60
      Top             =   0
      Visible         =   0   'False
      Width           =   375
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
      Left            =   2760
      TabIndex        =   57
      Top             =   240
      Width           =   1455
   End
   Begin VB.ComboBox CboCliente 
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
      Left            =   4440
      TabIndex        =   56
      Top             =   240
      Width           =   5235
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10980
      MouseIcon       =   "OP_TELASF.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "OP_TELASF.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Salir de la Ventana"
      Top             =   120
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   9900
      MouseIcon       =   "OP_TELASF.frx":A59E
      MousePointer    =   99  'Custom
      Picture         =   "OP_TELASF.frx":A8A8
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Buscar un Registro"
      Top             =   120
      Width           =   855
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   1440
      TabIndex        =   25
      Top             =   480
      Visible         =   0   'False
      Width           =   255
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6720
      Left            =   0
      TabIndex        =   0
      Top             =   1080
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11853
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "OP_TELASF.frx":ADEB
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
         TabIndex        =   46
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
            Picture         =   "OP_TELASF.frx":AE07
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   49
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
               TabIndex        =   50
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
            Picture         =   "OP_TELASF.frx":CB99
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   47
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
               TabIndex        =   48
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "OP_TELASF.frx":E92B
            TabIndex        =   51
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "OP_TELASF.frx":E997
            TabIndex        =   52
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
         TabIndex        =   43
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
         TabIndex        =   42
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
         TabIndex        =   41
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
         TabIndex        =   40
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
         TabIndex        =   39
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
         TabIndex        =   38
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
         TabIndex        =   37
         Top             =   2520
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   4080
         Left            =   8880
         TabIndex        =   3
         Top             =   2520
         Visible         =   0   'False
         Width           =   2955
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   255
            Left            =   360
            TabIndex        =   55
            Top             =   3360
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   360
            TabIndex        =   53
            Top             =   3000
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   360
            TabIndex        =   33
            Top             =   2760
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   32
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   375
            Left            =   1320
            TabIndex        =   31
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   375
            Left            =   1320
            TabIndex        =   30
            Top             =   3240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   375
            Left            =   1320
            TabIndex        =   29
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   1320
            TabIndex        =   28
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   24
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   22
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   20
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   17
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   16
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   15
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   14
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   13
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   12
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   11
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   10
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   9
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   8
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   7
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   6
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   5
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   4
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid GridFechas4 
         Height          =   975
         Left            =   1080
         TabIndex        =   36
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
         TabIndex        =   44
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
         Height          =   6720
         Left            =   0
         TabIndex        =   45
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   11853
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
         MouseIcon       =   "OP_TELASF.frx":E9FD
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6720
         Left            =   0
         Picture         =   "OP_TELASF.frx":EB5F
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   11220
      Picture         =   "OP_TELASF.frx":28C8B
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   27
      Top             =   240
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   10020
      Picture         =   "OP_TELASF.frx":28F95
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   26
      Top             =   240
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "OP_TELASF.frx":294D8
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   35
      Top             =   8220
      Width           =   11610
      _ExtentX        =   20479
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
            Object.Width           =   14817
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
   Begin ACTIVESKINLibCtl.SkinLabel LabelUsu 
      Height          =   375
      Left            =   360
      OleObjectBlob   =   "OP_TELASF.frx":2970C
      TabIndex        =   54
      Top             =   360
      Visible         =   0   'False
      Width           =   2295
   End
   Begin VB.Label Label35 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Final:"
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
      Height          =   240
      Left            =   7080
      TabIndex        =   67
      Top             =   780
      Width           =   540
   End
   Begin VB.Label Label34 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Inicial:"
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
      Height          =   240
      Left            =   4440
      TabIndex        =   66
      Top             =   780
      Width           =   645
   End
   Begin VB.Label Label32 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Entrega (Para ver el calendario oprima la tecla F6):"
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
      Height          =   240
      Left            =   4455
      TabIndex        =   65
      Top             =   540
      Width           =   5550
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Tela:"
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
      Height          =   240
      Left            =   2760
      TabIndex        =   62
      Top             =   540
      Width           =   1080
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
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
      Left            =   4440
      TabIndex        =   59
      Top             =   0
      Width           =   1335
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   2760
      TabIndex        =   58
      Top             =   0
      Width           =   1470
   End
   Begin VB.Label Label30 
      Caption         =   "Label30"
      Height          =   255
      Left            =   7680
      TabIndex        =   34
      Top             =   8160
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   240
      Picture         =   "OP_TELASF.frx":2976A
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
End
Attribute VB_Name = "OP_TELASF"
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

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    mi_conexion.ConnectionString = Cad_Conexion_DB
    Call usersesion.conecta(mi_conexion, False)

    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Consultas de OP de Telas Faltantes"
    LlenaCboCliente
    
    CboCliente = ""
    Text3.Text = ""
    Text3.MaxLength = 15
    Text8.Text = ""
    Text8.MaxLength = 10
    
    Grid2.Enabled = False
    Grid2.Visible = False

    With CboStatus
        .AddItem "C"
        .AddItem "P"
        .AddItem "F"
    End With

    OcultarControles   'Instrucción de Procedimiento
    CabeceraGrid       'Instrucción de Procedimiento
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set OP_TELASF = Nothing
End Sub

Private Sub CabeceraGrid()
    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    
    Dim i As Long

    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 17                  ' Número de columnas, contando la cabecera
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
        .TextMatrix(0, 11) = "TELA"
        .TextMatrix(0, 12) = "PROGRAMACION"
        .TextMatrix(0, 13) = "PROGRAMACION"
        .TextMatrix(0, 14) = " "
        .TextMatrix(0, 15) = " "
        .TextMatrix(0, 16) = "FECHA"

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
        .ColWidth(11) = 1000
        .ColWidth(12) = 1250
        .ColWidth(13) = 850
        .ColWidth(14) = 900
        .ColWidth(15) = 2500
        .ColWidth(16) = 1250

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
        .TextMatrix(1, 11) = "Consumo"
        .TextMatrix(1, 12) = "Fec Plan"
        .TextMatrix(1, 13) = "Tiempo"
        .TextMatrix(1, 14) = "Program"
        .TextMatrix(1, 15) = "Comentarios"
        .TextMatrix(1, 16) = "Entrega"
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
        .ColAlignment(14) = flexAlignCenterCenter
        .ColAlignment(15) = flexAlignLeftCenter
        .ColAlignment(16) = flexAlignCenterCenter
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

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    
    Text2.Visible = False
    Text4.Visible = False
    Text5.Visible = False
    Text6.Visible = False
    txt_FechaRecibo.Visible = False
    txt_FechaPlan.Visible = False
    CboStatus.Visible = False
End Sub

Private Sub cmdBuscar_Click()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If cmdBuscar.Caption <> "Cancelar" Then
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta592 '" & IIf(Len(Trim$(Text3.Text)) > 0, Text3.Text, "") & "'," & IIf(Len(Trim$(Text7.Text)) > 0, Text7.Text, 0) & ",'" & IIf(Len(Trim$(Text8.Text)) > 0, Text8.Text, "") & "','" & IIf(Len(Trim$(Text9.Text)) > 0, IIf(IsDate(Text9.Text), Format(Text9.Text, "yyyymmdd"), ""), "") & "','" & IIf(Len(Trim$(Text10.Text)) > 0, IIf(IsDate(Text10.Text), Format(Text10.Text, "yyyymmdd"), ""), "") & "'", mi_conexion, mi_recordset, False, False)
    
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing
            CboCliente = ""
            Text7.Text = ""
            Text3.Text = ""
            Text8.Text = ""
            Text9.Text = ""
            Text10.Text = ""
                
            CboCliente.Enabled = True
            Text3.Enabled = True
            Text8.Enabled = True
            Text9.Enabled = True
            Text10.Enabled = True
        Else
            'Se cambia de nombre este botón y la imagen
            cmdBuscar.Caption = "Cancelar"
            cmdBuscar.Picture = Picture3.Picture
            cmdBuscar.ToolTipText = "Cancelar"
                
            CboCliente.Enabled = False
            Text3.Enabled = False
            Text8.Enabled = False
            Text9.Enabled = False
            Text10.Enabled = False
                
            CabeceraGrid

            mi_recordset.Close
            Set mi_recordset = Nothing

            CargaGridProceso
                
            Grid2.Enabled = True
            Grid2.Visible = True
            Grid2.SetFocus
        End If
            
        'Si se desea Cancelar se cambian las propiedades de los controles
    Else 'If MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdBuscar.Caption = "&Buscar"
        cmdBuscar.Picture = Picture2.Picture
        cmdBuscar.ToolTipText = "Buscar un Registro"
        'Cambiar las propiedades de los controles
            
        Grid2.Clear
        Grid2.Enabled = False
        Grid2.Visible = False
            
        CboCliente = ""
        Text7.Text = ""
        Text3.Text = ""
        Text8.Text = ""
        Text9.Text = ""
        Text10.Text = ""
            
        CboCliente.Enabled = True
        Text3.Enabled = True
        Text8.Enabled = True
        Text9.Enabled = True
        Text10.Enabled = True
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda registros"
    Err.Clear
End Sub

Public Sub CargaGridProceso()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim i As Integer

    'Consulta para traer los datos de acuerdo al No de Pedido
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta593 '" & IIf(Len(Trim$(Text3.Text)) > 0, Text3.Text, "") & "'," & IIf(Len(Trim$(Text7.Text)) > 0, Text7.Text, 0) & ",'" & IIf(Len(Trim$(Text8.Text)) > 0, Text8.Text, "") & "','" & IIf(Len(Trim$(Text9.Text)) > 0, IIf(IsDate(Text9.Text), Format(Text9.Text, "yyyymmdd"), ""), "") & "','" & IIf(Len(Trim$(Text10.Text)) > 0, IIf(IsDate(Text10.Text), Format(Text10.Text, "yyyymmdd"), ""), "") & "'", mi_conexion, mi_recordset, False, False)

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
    Set Label1.DataSource = mi_recordset
    Label1.DataField = "ConsumoTotalTela"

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
        
        Grid2.TextMatrix(i, 11) = Label1  'ConsumoTela
        
        If Label33 = "01/01/1900" Then
            Grid2.TextMatrix(i, 12) = ""  'Fecha Planeada
        Else
            Grid2.TextMatrix(i, 12) = Label33 'Fecha Planeada
        End If
        
        If Label19 = 0 Then
            Grid2.TextMatrix(i, 13) = Label19 'Consec
        Else
            Grid2.TextMatrix(i, 13) = Label19 'Consec
            Grid2.TextMatrix(i, 13) = Format(Grid2.TextMatrix(i, 13), "####.00")
        End If
        
        If Label22 = "." Then
            Grid2.TextMatrix(i, 14) = ""  'Programa
        Else
            Grid2.TextMatrix(i, 14) = Label22  'Programa
        End If
        
        If Label20 = "." Then
            Grid2.TextMatrix(i, 15) = ""  'Comentarios
        Else
            Grid2.TextMatrix(i, 15) = Label20  'Comentarios
        End If
        
        Grid2.TextMatrix(i, 16) = Label31  'FechaEntrega
        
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

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga de información"
    Err.Clear
End Sub

Private Sub cmdCerrar_Click()
    
    'If MsgBox("¿Esta seguro que desea Salir de la ventana?" & "Aviso", vbQuestion + vbYesNo) = vbYes Then
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Set mi_conexion = Nothing
    Unload Me
    'End If
    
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

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub

Private Sub CboCliente_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta625 '" & CboCliente.Text & "'", mi_conexion, mi_recordset, False, False)
        
    If mi_recordset.BOF = True Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Text7.Text = ""
        CboCliente.SetFocus
    Else
        Text7 = mi_recordset("NumCliente").value
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub CboCliente_Validate(KeepFocus As Boolean)

    If CboCliente <> "" Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta626 '" & CboCliente.Text & "'", mi_conexion, mi_recordset, False, False)
        
        If mi_recordset.BOF = True Then
            MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
            mi_recordset.Close
            Set mi_recordset = Nothing
            KeepFocus = True
        Else
            Text7 = mi_recordset("NumCliente").value
            mi_recordset.Close
            Set mi_recordset = Nothing
        End If
    End If

End Sub

Private Sub CboCliente_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select

End Sub

Private Sub CboCliente_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If
    
    With CboCliente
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

Public Sub LlenaCboCliente()

    With CboCliente
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta627", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            CboCliente.AddItem mi_recordset("NomCliente").value
            mi_recordset.MoveNext

        Wend
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    End With

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    
    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    
    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text9_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 115 Or KeyCode = 117 Then

        Dim fCal As Calend

        Set fCal = New Calend
        FechaEscogida = ""
        'llama la pantalla del calendario
        Call Calend.Cargar(FechaEscogida)
        Set fCal = Nothing
        Text9 = ""
        Text9 = FechaEscogida
    End If

End Sub

Private Sub Text9_Validate(Cancel As Boolean)

    If Text9 <> "" Then
        If Not IsDate(Text9) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            Cancel = True
        Else
            Text9 = Format(Text9, "DD/MM/YYYY")
        End If
    End If

End Sub

Private Sub Text10_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 115 Or KeyCode = 117 Then

        Dim fCal As Calend

        Set fCal = New Calend
        FechaEscogida = ""
        'llama la pantalla del calendario
        Call Calend.Cargar(FechaEscogida)
        Set fCal = Nothing
        Text10 = ""
        Text10 = FechaEscogida
    End If

End Sub

Private Sub Text10_Validate(Cancel As Boolean)

    If Text10 <> "" Then
        If Not IsDate(Text10) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            Cancel = True
        Else
            Text10 = Format(Text10, "DD/MM/YYYY")
        End If
    End If

End Sub

