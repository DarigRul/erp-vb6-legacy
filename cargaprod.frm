VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CARGAPROD 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Carga de producción"
   ClientHeight    =   8190
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   12300
   Icon            =   "cargaprod.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8190
   ScaleWidth      =   12300
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.TextBox Text11 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   7200
      TabIndex        =   64
      Top             =   1320
      Width           =   1335
   End
   Begin VB.CommandButton CmdFiltrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Filtrar"
      Height          =   735
      Left            =   8940
      Picture         =   "cargaprod.frx":9F8A
      Style           =   1  'Graphical
      TabIndex        =   62
      Top             =   1080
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
      ItemData        =   "cargaprod.frx":AFCC
      Left            =   3600
      List            =   "cargaprod.frx":AFFA
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   1935
   End
   Begin VB.CommandButton CmdCalcular 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Calcular"
      Height          =   735
      Left            =   4320
      MouseIcon       =   "cargaprod.frx":B084
      MousePointer    =   99  'Custom
      Picture         =   "cargaprod.frx":B38E
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Buscar un Registro"
      Top             =   7080
      Width           =   855
   End
   Begin VB.TextBox Text10 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   5400
      TabIndex        =   47
      Top             =   7560
      Width           =   1335
   End
   Begin VB.TextBox Text9 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   3240
      TabIndex        =   45
      Top             =   7560
      Width           =   855
   End
   Begin VB.TextBox Text7 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   2040
      TabIndex        =   9
      Top             =   7560
      Width           =   975
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   2040
      TabIndex        =   8
      Top             =   7080
      Width           =   975
   End
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H006A6A6A&
      Height          =   285
      Left            =   5400
      TabIndex        =   41
      Top             =   7080
      Width           =   1335
   End
   Begin VB.ComboBox Combo1 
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
      Left            =   7200
      TabIndex        =   2
      Top             =   240
      Width           =   1335
   End
   Begin VB.ComboBox Combo2 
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
      Left            =   7200
      TabIndex        =   3
      Top             =   720
      Width           =   1335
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
      Left            =   3600
      TabIndex        =   1
      Top             =   720
      Width           =   1935
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   2040
      TabIndex        =   7
      Top             =   240
      Width           =   375
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8940
      MouseIcon       =   "cargaprod.frx":B698
      MousePointer    =   99  'Custom
      Picture         =   "cargaprod.frx":B9A2
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   9840
      MouseIcon       =   "cargaprod.frx":BEE5
      MousePointer    =   99  'Custom
      Picture         =   "cargaprod.frx":C1EF
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Modificar el Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   10920
      MouseIcon       =   "cargaprod.frx":C644
      MousePointer    =   99  'Custom
      Picture         =   "cargaprod.frx":C94E
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Salir de la Ventana"
      Top             =   240
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   5085
      Left            =   0
      TabIndex        =   11
      Top             =   1860
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   8969
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "cargaprod.frx":CC58
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "CboStatus"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Text2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text5"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text8"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "FProceso"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).ControlCount=   9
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
         Left            =   3360
         TabIndex        =   55
         Top             =   960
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
            Picture         =   "cargaprod.frx":CC74
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   58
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
               TabIndex        =   59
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
            Picture         =   "cargaprod.frx":EA06
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   56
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
               TabIndex        =   57
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "cargaprod.frx":10798
            TabIndex        =   60
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "cargaprod.frx":10804
            TabIndex        =   61
            Top             =   1080
            Width           =   2775
         End
      End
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
         TabIndex        =   52
         Top             =   3000
         Width           =   855
      End
      Begin VB.TextBox Text5 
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
         TabIndex        =   51
         Top             =   3360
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
         TabIndex        =   50
         Top             =   3720
         Width           =   855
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
         ItemData        =   "cargaprod.frx":1086A
         Left            =   120
         List            =   "cargaprod.frx":1086C
         TabIndex        =   49
         Top             =   4080
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3045
         Left            =   8220
         TabIndex        =   12
         Top             =   1320
         Visible         =   0   'False
         Width           =   3075
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   33
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   32
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   31
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   30
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   29
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   28
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   27
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   26
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   25
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   24
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   23
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   22
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   17
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   16
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   15
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   14
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   13
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1440
         TabIndex        =   53
         Top             =   3480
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
         Height          =   5085
         Left            =   0
         TabIndex        =   54
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   8969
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
            Name            =   "MS Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "cargaprod.frx":1086E
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   5085
         Left            =   0
         Picture         =   "cargaprod.frx":109D0
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   9000
      Picture         =   "cargaprod.frx":2B7FF
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   36
      Top             =   360
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   9960
      Picture         =   "cargaprod.frx":2BD42
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   37
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   -240
      OleObjectBlob   =   "cargaprod.frx":2C04C
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   48
      Top             =   7920
      Width           =   12300
      _ExtentX        =   21696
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
            Object.Width           =   16034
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
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido"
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
      Height          =   210
      Left            =   5760
      TabIndex        =   63
      Top             =   1380
      Width           =   870
   End
   Begin VB.Label Lcalculo 
      BackStyle       =   0  'Transparent
      Caption         =   "Calcúlo de carga en dias."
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
      Left            =   6840
      TabIndex        =   46
      Top             =   7560
      Width           =   2895
   End
   Begin VB.Label Lhrsdia 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Hrs. x día:"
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
      Left            =   3240
      TabIndex        =   44
      Top             =   7080
      Width           =   975
   End
   Begin VB.Label Lhrssumar 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Hrs. a sumar o restar x día:"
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
      Height          =   375
      Left            =   240
      TabIndex        =   43
      Top             =   7440
      Width           =   1695
   End
   Begin VB.Label Lcortadores 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "No. de Cortadores?"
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
      Left            =   120
      TabIndex        =   42
      Top             =   7080
      Width           =   1935
   End
   Begin VB.Label Lsumatoria 
      BackStyle       =   0  'Transparent
      Caption         =   "Sumatoria de horas por proceso."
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
      Left            =   6840
      TabIndex        =   40
      Top             =   7080
      Width           =   2895
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   120
      Picture         =   "cargaprod.frx":2C280
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo Final:"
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
      Left            =   5760
      TabIndex        =   39
      Top             =   720
      Width           =   1455
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo Inicial:"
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
      Left            =   5760
      TabIndex        =   38
      Top             =   240
      Width           =   1455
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
      Left            =   2640
      TabIndex        =   35
      Top             =   720
      Width           =   855
   End
   Begin VB.Label Label1 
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
      Left            =   2640
      TabIndex        =   34
      Top             =   240
      Width           =   855
   End
   Begin VB.Menu mnMenu 
      Caption         =   "Menu"
      Visible         =   0   'False
      Begin VB.Menu mnSubmenu 
         Caption         =   "Submenu"
      End
   End
End
Attribute VB_Name = "CARGAPROD"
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

'ist051009 Dim mi_conexion As Connection
'ist051009 Dim mi_recordset As Recordset
'ist051009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Private LastRow        As Long             ' La última fila en que se editó en el grid2

Private LastCol        As Long             ' La última columna en que se editó en el grid2

Dim NoPedido           As String

Dim nohay              As Integer, nohay1 As Integer, nohay2 As Integer

Dim RegTot             As Double

Private Sub CmdFiltrar_Click()

    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    Call usersesion.Consulta("Execute FiltrarPedido2 " & Text1.Text & ",'" & Text3.Text & "', '" & Text11.Text & "'", mi_conexion, mi_recordset, False, False)
    'Call usersesion.Consulta("Execute FiltrarPedido2 " & Text11.Text, mi_conexion, mi_recordset, False, False)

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
    Label21.DataField = "NomCliente"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "PrendasTotales"
    '    Set Label33.DataSource = mi_recordset
    '    Label33.DataField = "PrendasTotales"
    '    Set Label42.DataSource = mi_recordset
    '    Label42.DataField = "ConsumoTotalTela"

    If Len(Trim$(Text11.Text)) > 0 Then
        
        Grid2.Rows = mi_recordset.RecordCount + 2
        i = 2

        While Not mi_recordset.EOF

            Grid2.TextMatrix(i, 0) = Label2  'Secuencia
            Grid2.TextMatrix(i, 1) = Label4  'NoPedido
            Grid2.TextMatrix(i, 2) = Label5  'Consec
            Grid2.TextMatrix(i, 3) = Label21  'Cliente
            Grid2.TextMatrix(i, 4) = Label14  'Coord
            Grid2.TextMatrix(i, 5) = Label15  'Modelo
            Grid2.TextMatrix(i, 6) = Label16  'TELA
            Grid2.TextMatrix(i, 7) = Label17  'Color
            Grid2.TextMatrix(i, 8) = Label22  'pRENDAS A CONFECCIONAR
            Grid2.TextMatrix(i, 9) = Label18  'Status
            Grid2.TextMatrix(i, 10) = Label19  'Tiempo Proceso
            Grid2.TextMatrix(i, 11) = Label20  'Comentarios

            '        Grid2.TextMatrix(i, 12) = Label33  'Prendas a Confeccionar
            '        Grid2.TextMatrix(i, 13) = Label42  'Prendas Totales
            '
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
        '%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%%
    Else

        If Len(Trim$(Text11.Text)) = 0 Then
            Combo1.Locked = False
            Combo2.Locked = False

            If ComboProcesos.Text = "" Or Text3 = "" Then
                MsgBox "Seleccione un Proceso y un programa" & vbCrLf & "para realizar la busqueda.", vbCritical, "Uniformes Altima"
                ComboProcesos.SetFocus
            Else

                If Combo1.Text = "" Or Combo2.Text = "" Then

                    Set mi_recordset = New ADODB.Recordset

                    Call usersesion.Consulta("Execute BuscaPedido " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

                    If mi_recordset.BOF Then
                        MsgBox "No hay registros con ese proceso o ese programa que busca", vbCritical, "Uniformes Altima"

                        mi_recordset.Close
                        Set mi_recordset = Nothing

                    Else
                        CargaGridProcesoPrograma
                        Grid2.Enabled = True
                        Grid2.Visible = True
                        Grid2.SetFocus
                    End If

                Else
            
                    If Combo1.Text <> "" And Combo2.Text <> "" Then
                        Set mi_recordset = New ADODB.Recordset

                        Call usersesion.Consulta("Execute BuscaPedido2 " & Text1.Text & ",'" & Text3.Text & "','" & Combo1.Text & "','" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

                        If mi_recordset.BOF Then
                            MsgBox "No hay registros con los datos que busca", vbCritical, "Uniformes Altima"
                            Combo1.SetFocus
                            mi_recordset.Close
                            Set mi_recordset = Nothing

                        Else
                            CargaGridProcesoXModelos
                            Grid2.Enabled = True
                            Grid2.Visible = True
                            Grid2.SetFocus
                        End If
                    End If
                End If
            End If

            Combo1.Locked = True
            Combo2.Locked = True
            
        End If
       
    End If

    '
End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    
    'mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\Base Altima\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"
  
    '  cn.ConnectionString = _
       "Provider=MS Remote;" & _
       "Remote Server=www.SERVIDOR.com;" & _
       "Remote Provider=Microsoft.Jet.OLEDB.4.0;" & _
       "DSN=dsnCREADO;"
    
    'ist051009
    'mi_conexion.ConnectionString = Cad_Conexion_DB
    'mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'mi_conexion.Close
    ' Set mi_conexion = Nothing
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Calcúlo de Carga de Producción"
    
    LlenarCombos
    LlenaComboProcesos
    'Grid2.Enabled = True
    'Grid2.Visible = True
    Grid2.Enabled = False
    Grid2.Visible = False
    Text1.Visible = False
    Text1.Text = ""
    Text3.Text = ""
    Text6.Text = ""
    Text7.Text = ""
    Text9.Text = ""
    Text4.Text = ""
    Text10.Text = ""
    Text11.Text = ""
    Grid4.Enabled = False
    Grid4.Visible = False
    Text1.MaxLength = 4
    Text3.MaxLength = 5
    'Text5.MaxLength =5
    Text8.MaxLength = 7
    Text2.MaxLength = 6
    Text6.MaxLength = 3
    Text7.MaxLength = 4
    Text9.Locked = True
    Text4.Locked = True
    Text10.Locked = True
    Text6.Visible = False
    Text7.Visible = False
    Text9.Visible = False
    Text4.Visible = False
    Text10.Visible = False
    Lcortadores.Visible = False
    Lhrsdia.Visible = False
    Lhrssumar.Visible = False
    Lsumatoria.Visible = False
    Lcalculo.Visible = False
    CmdCalcular.Visible = False
    cmdModificar.Enabled = False
    CmdFiltrar.Enabled = False
    Text11.Enabled = False
    
    With CboStatus
        .AddItem "C"
        .AddItem "P"
        .AddItem "F"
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
    Set CARGAPROD = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 12                   ' Número de columnas, contando la cabecera
        .Rows = 3                   ' Número de filas, contando la cabecera
        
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
        .TextMatrix(0, 10) = "TIEMPO"
        .TextMatrix(0, 11) = " "
        
        .ColWidth(0) = 700          ' El ancho de la columna 0
        .ColWidth(1) = 2000
        .ColWidth(2) = 0
        .ColWidth(3) = 2400
        .ColWidth(4) = 700
        .ColWidth(5) = 800
        .ColWidth(6) = 800
        .ColWidth(7) = 2200
        .ColWidth(8) = 900
        .ColWidth(9) = 400
        .ColWidth(10) = 950
        .ColWidth(11) = 3000
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Sec."
        .TextMatrix(1, 1) = "NoPedido"
        .TextMatrix(1, 2) = "Consec"
        .TextMatrix(1, 3) = "Cliente"
        .TextMatrix(1, 4) = "Coord"
        .TextMatrix(1, 5) = "Modelo"
        .TextMatrix(1, 6) = "Clave"
        .TextMatrix(1, 7) = Space(13) & "Color"
        .TextMatrix(1, 8) = "Confec."
        .TextMatrix(1, 9) = "St."
        .TextMatrix(1, 10) = "Proceso"
        .TextMatrix(1, 11) = Space(15) & "Comentarios"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignLeftCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignLeftCenter
        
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
        .Cols = 6                   ' Número de columnas, contando la cabecera
        .Rows = 3                   ' Número de filas, contando la cabecera
        
        'el número de filas se asignará dinámicamente
        .TextMatrix(0, 0) = " "
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "TELA"
        .TextMatrix(0, 4) = "TIEMPO"
        .TextMatrix(0, 5) = " "
        
        ' El ancho de la columna 0
        .ColWidth(0) = 1000          ' El ancho de la columna 0
        .ColWidth(1) = 800
        '.ColWidth(2) = 0
        .ColWidth(3) = 650
        .ColWidth(4) = 540
        .ColWidth(5) = 1000
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Secuencia"
        .TextMatrix(1, 1) = "NoPedido"
        .TextMatrix(1, 2) = "Consec"
        .TextMatrix(1, 3) = "Status"
        .TextMatrix(1, 4) = "Proceso"
        .TextMatrix(1, 5) = "Comentarios"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        '.ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignLeftCenter
        .Redraw = True
        
    End With

End Sub

'Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, X As Single, Y As Single)
'    Dim ColumnaTwips As Single
'    Dim FilaTwips As Single
'    Dim columna As Long
'    Dim fila As Long
'    Dim ValorCelda As String
'
'    If Button = 2 Then
'        'Obtenemos los valores de la fila y columna donde esta el mouse
'        ColumnaTwips = X / Grid2.CellWidth
'        FilaTwips = Y / Grid2.CellHeight
'        columna = Fix(ColumnaTwips)
'        fila = Fix(FilaTwips)
'
'        'Obtiene el nombre de la columna sobre la cual se hizo click
'        Select Case Grid2.Col
'
'            Case 0
'                ValorCelda = "Secuencia"
'            Case 1
'                ValorCelda = "NoPedido"
'            Case 2
'                ValorCelda = "Consec"
'            Case 3
'                ValorCelda = "Coord"
'            Case 4
'                ValorCelda = "Modelo"
'            Case 5
'                ValorCelda = "CveTela"
'            Case 6
'                ValorCelda = "Status"
'            Case 7
'                ValorCelda = "Hola"
'            Case 8
'                ValorCelda = "Comentarios"
'            Case 9
'                ValorCelda = "Comentarios"
'
'        End Select
'
'        'Cambia el capion del submenu
'        mnSubmenu.Caption = "Ordenar por: " & ValorCelda
'        'Muestra el submenu
'        PopupMenu mnMenu
'
'    End If
'
'End Sub

'Private Sub mnSubmenu_Click()
'
'    Grid2.Col = Grid2.ColSel
'
'    If Grid2.Col = 0 Or Grid2.Col = 2 Or Grid2.Col = 3 Or Grid2.Col = 8 Then
'        Grid2.Sort = 3
'    ElseIf Grid2.Col = 1 Or Grid2.Col = 4 Or Grid2.Col = 5 Or Grid2.Col = 6 Or Grid2.Col = 7 Or Grid2.Col = 9 Then
'        Grid2.Sort = 7
'    End If
'
''    Grid2.Col = 5
''    Grid2.Sort = 7
''    Grid2.Col = 4
''    Grid2.Sort = 7
''    Grid2.Col = 0
''    Grid2.Sort = 3
'
'End Sub
'    Dim ordena As Integer
'
'
    
'Selecciona una columna según el método Sort.
'Select Case Grid2.ColSel

'   Case 0 Or 2 Or 3 Or 8
'     Grid2.Col = 2
'  Case 1 Or 4 Or 5 Or 6 Or 7 Or 9
'    Grid2.Col = 1
'End Select

' Ordena según el valor de la propiedad seleccionada

Private Sub Grid2_DblClick()
    
    If Grid2.col = 0 Then
        MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
    ElseIf Grid2.col = 9 Then
        'MSFlexGridEdit Grid2, CboStatus, 32 ' Simula un espacio.
    ElseIf Grid2.col = 10 Then
        MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
    ElseIf Grid2.col = 11 Then
        MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    If Grid2.col = 0 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text2, KeyAscii
        End If

    ElseIf Grid2.col = 9 Then
        
        '        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        '
        '        ElseIf KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
        '            MSFlexGridEdit Grid2, CboStatus, KeyAscii
        '        End If
    ElseIf Grid2.col = 10 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text8, KeyAscii
        End If

    ElseIf Grid2.col = 11 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text5, KeyAscii
        End If
    End If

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

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text8.Visible = False
    Text5.Visible = False
    Text2.Visible = False
    CboStatus.Visible = False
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
        
            If Grid2.col = 0 Then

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

            ElseIf Grid2.col = 9 Then
                '            If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
                '                'TxtEdit.Visible = True
                '                Edt = UCase(Chr(KeyAscii))
                '                Edt.SelStart = 1
                '            Else
                '                KeyAscii = 0
                '                Exit Sub
                '                'Edt = Chr(KeyAscii)
                '                'Edt.SelStart = 1
                '            End If
            ElseIf Grid2.col = 11 Then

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

            ElseIf Grid2.col = 10 Then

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
            End If
    
    End Select

    ' Mostrar Edt en la posición correcta.
    'Edt.Move MSFlexGrid.Left + MSFlexGrid.CellLeft, _
     MSFlexGrid.Top + MSFlexGrid.CellTop, _
     MSFlexGrid.CellWidth - 8, _
     MSFlexGrid.CellHeight - 8

    If Grid2.col = 9 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    Else
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
      
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text8_Validate(KeepFocus As Boolean)
    nohay2 = 0
    
    If Text8.Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
        sCuantos = 0
        Inicio = 1
        
        puntos = InStr(Inicio, Text8.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text8.Text, ".")
        Loop

        cuantos = sCuantos
           
        If cuantos = 1 Or cuantos = 0 Then
            nohay2 = 0

            Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
            
            If IsNumeric(Text8) Then
                If Text8 <> 0 Then
                    Text8 = Format(Text8, "####.00")
                        
                    If cuantos = 1 Then
                        cantidadentera = Mid(Text8, 1, InStr(1, Text8, ".") - 1)

                        If cantidadentera = "" Then
                            cantidadentera = 0
                        End If
                        
                        cantidaddecimal = Right(Text8, 2)
                        
                        If cantidaddecimal < 60 Then
                            Text8.Text = cantidadentera & "." & cantidaddecimal
                        Else
                            'Si la cantidad decimal es mayor a 59 entonces _
                             el usuario debe introducir un numero menor
                            
                            nohay2 = 1
                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                            If Text8.Visible = True Then
                                KeepFocus = True
                            End If
                            
                            '                            cantidadreal = cantidaddecimal - 60
                            '                            cantidadentera = cantidadentera + 1
                            '                            If Len(cantidadreal) <= 1 Then
                            '                                cantidadreal = ".0" & cantidadreal
                            '                                cantidadreal = Format(cantidadreal, ".00")
                            '                                Text8.Text = cantidadentera & cantidadreal
                            '                                Text8 = Format(Text8, "####.00")
                            '                            Else
                            '                                cantidadreal = "." & cantidadreal
                            '                                cantidadreal = Format(cantidadreal, ".00")
                            '                                Text8.Text = cantidadentera & cantidadreal
                            '                                Text8 = Format(Text8, "####.00")
                            '                            End If
                        End If
                    End If

                Else
                    nohay2 = 0
                    Text8.Text = 0
                End If

            Else
                nohay2 = 0
                Text8.Text = 0
            End If

        Else
            nohay2 = 1
            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

            If Text8.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        Text8 = 0
    End If

End Sub

Private Sub Text6_Validate(KeepFocus As Boolean)

    Dim Totalhrs As Double, NoCortadores As Integer, Hrsdescontar As Double

    NoCortadores = 0
    Hrsdescontar = 0
    Totalhrs = 0
        
    If Text6 <> "" Then
        If IsNumeric(Text6) Then
            If Text7 <> "" Then
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            Else
                Text7 = 0
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            End If

        Else
            Text6 = 0

            If Text7 <> "" Then
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            Else
                Text7 = 0
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            End If
        End If

    Else
        Text6 = 0

        If Text7 <> "" Then
            NoCortadores = Text6
            Hrsdescontar = Text7
            Totalhrs = (NoCortadores * 9) + Hrsdescontar
            Text9 = Totalhrs
        Else
            Text7 = 0
            NoCortadores = Text6
            Hrsdescontar = Text7
            Totalhrs = (NoCortadores * 9) + Hrsdescontar
            Text9 = Totalhrs
        End If
    End If

End Sub

Private Sub Text7_Validate(KeepFocus As Boolean)

    Dim Totalhrs As Double, NoCortadores As Integer, Hrsdescontar As Double

    Dim cantidad As Double
    
    cantidad = InStr(2, Text7.Text, "-")

    If cantidad <> 0 Then
        MsgBox "Se han encontrado otros signos de menos" & vbCrLf & "¡Verifica que hayas introducido bien la cantidad!", vbCritical, "Cantidad Incorrecta"

        If Text7 <> "" Then
            KeepFocus = True
            Text7.SelStart = 0
            Text7.SelLength = Len(Text7.Text)

            'Text7.SetFocus
            Exit Sub

        Else
            Text7.SetFocus

            Exit Sub

        End If
    End If
    
    NoCortadores = 0
    Hrsdescontar = 0
    Totalhrs = 0
        
    If Text7 <> "" Then
        If IsNumeric(Text7) Then
            If Text6 <> "" Then
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            Else
                Text6 = 0
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            End If

        Else
            Text7 = 0

            If Text6 <> "" Then
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            Else
                Text6 = 0
                NoCortadores = Text6
                Hrsdescontar = Text7
                Totalhrs = (NoCortadores * 9) + Hrsdescontar
                Text9 = Totalhrs
            End If
        End If

    Else
        Text7 = 0

        If Text6 <> "" Then
            NoCortadores = Text6
            Hrsdescontar = Text7
            Totalhrs = (NoCortadores * 9) + Hrsdescontar
            Text9 = Totalhrs
        Else
            Text6 = 0
            NoCortadores = Text6
            Hrsdescontar = Text7
            Totalhrs = (NoCortadores * 9) + Hrsdescontar
            Text9 = Totalhrs
        End If
    End If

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
            'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text8_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text8_Validate (False)

        If nohay2 = 0 Then
            EditKeyCode Grid2, Text8, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text8, KeyCode, Shift
    End If

End Sub

Private Sub Text6_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
    
    If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
    Else
        KeyAscii = 0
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

    If Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    Else

        If Text5.Visible = False Then

            Exit Sub

        ElseIf Text8.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf CboStatus.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()

    If Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    Else

        If Text5.Visible = False Then

            Exit Sub

        ElseIf CboStatus.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text8.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Public Sub LlenarCombos()
    'Llena el combo2 con los sastres dela bd
    
    Combo1.Clear
    Combo2.Clear
        
    'Crear Recordset
    Set mi_recordset = New ADODB.Recordset
    
    'Abrir Recordset
    'ist051009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockReadOnly
    '            .Source = "SELECT NoPrenda" & _
    '            " FROM TPrendas" & _
    '            " WHERE FechaBaja = '0'" & _
    '            " Order By NoPrenda;"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscarPrendas3", mi_conexion, mi_recordset, False, False)
    
    While Not mi_recordset.EOF

        Combo1.AddItem mi_recordset("NoPrenda").value
        Combo2.AddItem mi_recordset("NoPrenda").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close  'Cerrar Recordset
    Set mi_recordset = Nothing
End Sub

Private Sub combo1_Click()
    'Procedimiento para ver que el cliente que se selecciono & _
     sea correcto
    Set mi_recordset = New ADODB.Recordset
    'ist051009
    '    Query = "SELECT NoPrenda" & _
    '            " FROM TPrendas" & _
    '            " WHERE NoPrenda='" & Combo1.Text & "'" & _
    '            " AND FechaBaja='0'" & _
    '            " Order By NoPrenda;"
    '
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = Query
    '    End With
    '    mi_recordset.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute BuscarPrendas4 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
        
    If mi_recordset.BOF = True Then
        MsgBox "El modelo que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Combo1.SetFocus
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)

    'Procedimiento que valida la seleccion del combo
    If Combo1 <> "" Then
        Set mi_recordset = New ADODB.Recordset
    
        'ist051009
        '    Query = "SELECT NoPrenda" & _
        '            " FROM TPrendas" & _
        '            " WHERE NoPrenda='" & Combo1.Text & "'" & _
        '            " AND FechaBaja='0'" & _
        '            " Order By NoPrenda;"
        '
        '    With mi_recordset
        '        .ActiveConnection = mi_conexion
        '        .CursorLocation = adUseClient
        '        .CursorType = adOpenStatic
        '        .LockType = adLockOptimistic
        '        .Source = Query
        '    End With
        '    mi_recordset.Open Options:=adCmdText
    
        Call usersesion.Consulta("Execute BuscarPrendas4 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
    
        If mi_recordset.BOF = True Then
            MsgBox "El modelo que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
            mi_recordset.Close
            Set mi_recordset = Nothing
            KeepFocus = True
        Else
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

Private Sub combo1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Combo2_Click()
    'Procedimiento para ver que el cliente que se selecciono & _
     sea correcto
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    Query = "SELECT NoPrenda" & _
    '            " FROM TPrendas" & _
    '            " WHERE NoPrenda='" & Combo2.Text & "'" & _
    '            " AND FechaBaja='0'" & _
    '            " Order By NoPrenda;"
    '
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = Query
    '    End With
    '    mi_recordset.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute BuscarPrendas4 '" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)
        
    If mi_recordset.BOF = True Then
        MsgBox "El modelo que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Combo2.SetFocus
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)

    'Procedimiento que valida la seleccion del combo
    If Combo2 <> "" Then
        Set mi_recordset = New ADODB.Recordset
        
        'ist051009
        '        Query = "SELECT NoPrenda" & _
        '                " FROM TPrendas" & _
        '                " WHERE NoPrenda='" & Combo2.Text & "'" & _
        '                " AND FechaBaja='0'" & _
        '                " Order By NoPrenda;"
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute BuscarPrendas4 '" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)
        
        If mi_recordset.BOF = True Then
            MsgBox "El modelo que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
            mi_recordset.Close
            Set mi_recordset = Nothing
            KeepFocus = True
        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
        End If
    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select

End Sub

Private Sub Combo2_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long

    Dim strPartial As String, strTotal As String

    'Prevent processing as a result of changes from code
    If m_bEditFromCode Then
        m_bEditFromCode = False

        Exit Sub

    End If

    With Combo2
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

Private Sub Combo2_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdBuscar_Click()

    'Dim Filas As Double
    If ComboProcesos.Text = "" Or Text3 = "" Then
        MsgBox "Seleccione un Proceso y un programa" & vbCrLf & "para realizar la busqueda.", vbCritical, "Uniformes Altima"
        ComboProcesos.SetFocus
    Else

        If Combo1.Text = "" Or Combo2.Text = "" Then
    
            'NoPedido = Text1.Text
            'Consulta para traer los datos de acuerdo al No de Pedido
            Set mi_recordset = New ADODB.Recordset
    
            'ist051009
            '            With mi_recordset
            '                  .ActiveConnection = mi_conexion
            '                  .CursorLocation = adUseClient
            '                  .CursorType = adOpenForwardOnly
            '                  .LockType = adLockReadOnly
            '                  .Source = "SELECT A.CveProceso, A.NoPedido" & _
            '                  ", A.Consec, PM.Programa" & _
            '                  " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM" & _
            '                  " WHERE P.NoPedido=PM.NoPedido" & _
            '                  " AND PM.NoPedido=A.NoPedido" & _
            '                  " AND PM.Consec=A.Consec" & _
            '                  " AND A.CveProceso=" & Text1.Text & "" & _
            '                  " AND PM.Programa='" & Text3.Text & "'" & _
            '                  " AND P.StatusPedido='P'"
            '                  .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute BuscaPedido " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

            'Si no hay datos
            If mi_recordset.BOF Then
                MsgBox "No hay registros con ese proceso o ese programa que busca", vbCritical, "Uniformes Altima"
                'Text1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else

                If cmdBuscar.Caption <> "Cancelar" Then
                    'Si hay datos
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El proceso y programa existe
                    ComboProcesos.Locked = True
                    Text3.Locked = True
                    Combo1.Locked = True
                    Combo2.Locked = True
                    'cmdCerrar.Enabled = False
                    cmdModificar.Enabled = True
                    Text6.Text = ""
                    Text7.Text = ""
                    Text9.Text = ""
                    Text4.Text = ""
                    Text10.Text = ""
                    Text9.Locked = True
                    Text4.Locked = True
                    Text10.Locked = True
                    Text6.Visible = True
                    Text7.Visible = True
                    Text9.Visible = True
                    Text4.Visible = True
                    Text10.Visible = True
                    Lcortadores.Visible = True
                    Lhrsdia.Visible = True
                    Lhrssumar.Visible = True
                    Lsumatoria.Visible = True
                    Lcalculo.Visible = True
                    CmdCalcular.Visible = True
                    CabeceraGrid
                    CmdFiltrar.Enabled = True
                    Text11.Enabled = True
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
    
                    CargaGridProcesoPrograma
                    Grid2.Enabled = True
                    Grid2.Visible = True
                    Grid2.SetFocus
                                    
                    'Si se desea Cancelar se cambian las propiedades de los controles
                ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    'Cambiar las propiedades de los controles
                    Text1.Text = ""
                    Text3.Text = ""
                    Combo1.Text = ""
                    Combo2.Text = ""
                    Text11.Text = ""
                    LlenarCombos
                    LlenaComboProcesos
                    ComboProcesos.Locked = False
                    Text3.Locked = False
                    Combo1.Locked = False
                    Combo2.Locked = False
                    Text6.Text = ""
                    Text7.Text = ""
                    Text9.Text = ""
                    Text4.Text = ""
                    Text10.Text = ""
                    Text9.Locked = True
                    Text4.Locked = True
                    Text10.Locked = True
                    Text6.Visible = False
                    Text7.Visible = False
                    Text9.Visible = False
                    Text4.Visible = False
                    Text10.Visible = False
                    Lcortadores.Visible = False
                    Lhrsdia.Visible = False
                    Lhrssumar.Visible = False
                    Lsumatoria.Visible = False
                    Lcalculo.Visible = False
                    CmdCalcular.Visible = False
                    OcultarControles
                    'cmdCerrar.Enabled = True
                    cmdModificar.Enabled = False
                    ComboProcesos.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    CmdFiltrar.Enabled = False
                    Text11.Enabled = False
                End If
                                    
            End If
    
        ElseIf Combo1.Text <> "" And Combo2.Text <> "" Then
    
            'NoPedido = Text1.Text
            'Consulta para traer los datos de acuerdo al No de Pedido
            
            Set mi_recordset = New ADODB.Recordset
    
            'ist051009
            '            With mi_recordset
            '                  .ActiveConnection = mi_conexion
            '                  .CursorLocation = adUseClient
            '                  .CursorType = adOpenForwardOnly
            '                  .LockType = adLockReadOnly
            '                  .Source = "SELECT A.CveProceso, A.NoPedido" & _
            '                  ", A.Consec, PM.Programa" & _
            '                  " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM" & _
            '                  " WHERE P.NoPedido=PM.NoPedido" & _
            '                  " AND PM.NoPedido=A.NoPedido" & _
            '                  " AND PM.Consec=A.Consec" & _
            '                  " AND A.CveProceso=" & Text1.Text & "" & _
            '                  " AND PM.Programa='" & Text3.Text & "'" & _
            '                  " AND PM.Modelo BETWEEN '" & Combo1.Text & "' AND '" & Combo2.Text & "'" & _
            '                  " AND P.StatusPedido='P'"
            '                  .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute BuscaPedido2 " & Text1.Text & ",'" & Text3.Text & "','" & Combo1.Text & "','" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

            'Si no hay datos
            If mi_recordset.BOF Then
                MsgBox "No hay registros con los datos que busca", vbCritical, "Uniformes Altima"
                Combo1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else

                If cmdBuscar.Caption <> "Cancelar" Then
                    'Si hay datos
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El proceso y programa y modelos existen
                    ComboProcesos.Locked = True
                    Text3.Locked = True
                    Combo1.Locked = True
                    Combo2.Locked = True
                    cmdModificar.Enabled = True
                    'cmdCerrar.Enabled = False
                    Text6.Text = ""
                    Text7.Text = ""
                    Text9.Text = ""
                    Text4.Text = ""
                    Text10.Text = ""
                    Text9.Locked = True
                    Text4.Locked = True
                    Text10.Locked = True
                    Text6.Visible = True
                    Text7.Visible = True
                    Text9.Visible = True
                    Text4.Visible = True
                    Text10.Visible = True
                    Lcortadores.Visible = True
                    Lhrsdia.Visible = True
                    Lhrssumar.Visible = True
                    Lsumatoria.Visible = True
                    Lcalculo.Visible = True
                    CmdCalcular.Visible = True
                    CabeceraGrid
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
    
                    CargaGridProcesoXModelos
                    Grid2.Enabled = True
                    Grid2.Visible = True
                    Grid2.SetFocus
                    
                    'Si se desea Cancelar se cambian las propiedades de los controles
                ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture2.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    'Cambiar las propiedades de los controles
                    Text1.Text = ""
                    Text3.Text = ""
                    Combo1.Text = ""
                    Combo2.Text = ""
                    LlenarCombos
                    Text6.Text = ""
                    Text7.Text = ""
                    Text9.Text = ""
                    Text4.Text = ""
                    Text10.Text = ""
                    Text9.Locked = True
                    Text4.Locked = True
                    Text10.Locked = True
                    Text6.Visible = False
                    Text7.Visible = False
                    Text9.Visible = False
                    Text4.Visible = False
                    Text10.Visible = False
                    Lcortadores.Visible = False
                    Lhrsdia.Visible = False
                    Lhrssumar.Visible = False
                    Lsumatoria.Visible = False
                    Lcalculo.Visible = False
                    CmdCalcular.Visible = False
                    ComboProcesos.Locked = False
                    LlenaComboProcesos
                    Text3.Locked = False
                    Combo1.Locked = False
                    Combo2.Locked = False
                    OcultarControles
                    'cmdCerrar.Enabled = True
                    cmdModificar.Enabled = False
                    ComboProcesos.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                End If
            End If
        End If
    End If

End Sub

Public Sub CargaGridProcesoPrograma()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT A.Secuencia, A.NoPedido, C.NomCliente" & _
    '            ", A.Consec, PM.Coord, PM.Modelo, PM.CveTela, PM.PrendasTotales" & _
    '            ", T.ColorVentas, PM.StatusTela, A.TiempoProceso, A.Comentarios" & _
    '            " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM, TTelas AS T, TClientes AS C" & _
    '            " WHERE P.NoPedido=PM.NoPedido" & _
    '            " AND P.NumCliente=C.NumCliente" & _
    '            " AND PM.CveTela=T.CveTela" & _
    '            " AND PM.NoPedido=A.NoPedido" & _
    '            " AND PM.Consec=A.Consec" & _
    '            " AND A.CveProceso=" & Text1.Text & "" & _
    '            " AND PM.Programa='" & Text3.Text & "'" & _
    '            " AND P.StatusPedido='P'" & _
    '            " ORDER BY A.Secuencia, PM.Modelo, PM.CveTela"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaPedido3 " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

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
    Label21.DataField = "NomCliente"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "PrendasTotales"
    '    Set Label33.DataSource = mi_recordset
    '    Label33.DataField = "PrendasTotales"
    '    Set Label42.DataSource = mi_recordset
    '    Label42.DataField = "ConsumoTotalTela"

    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        Grid2.TextMatrix(i, 1) = Label4  'NoPedido
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label21  'Cliente
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'TELA
        Grid2.TextMatrix(i, 7) = Label17  'Color
        Grid2.TextMatrix(i, 8) = Label22  'pRENDAS A CONFECCIONAR
        Grid2.TextMatrix(i, 9) = Label18  'Status
        Grid2.TextMatrix(i, 10) = Label19  'Tiempo Proceso
        Grid2.TextMatrix(i, 11) = Label20  'Comentarios

        '        Grid2.TextMatrix(i, 12) = Label33  'Prendas a Confeccionar
        '        Grid2.TextMatrix(i, 13) = Label42  'Prendas Totales
        '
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

Public Sub CargaGridProcesoXModelos()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT A.Secuencia, A.NoPedido, C.NomCliente" & _
    '            ", A.Consec, PM.Coord, PM.Modelo, PM.CveTela, PM.PrendasTotales" & _
    '            ", T.ColorVentas, PM.StatusTela, A.TiempoProceso, A.Comentarios" & _
    '            " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM, TTelas AS T, TClientes AS C" & _
    '            " WHERE P.NoPedido=PM.NoPedido" & _
    '            " AND P.NumCliente=C.NumCliente" & _
    '            " AND PM.CveTela=T.CveTela" & _
    '            " AND PM.NoPedido=A.NoPedido" & _
    '            " AND PM.Consec=A.Consec" & _
    '            " AND A.CveProceso=" & Text1.Text & "" & _
    '            " AND PM.Programa='" & Text3.Text & "'" & _
    '            " AND P.StatusPedido='P'" & _
    '            " AND PM.Modelo BETWEEN '" & Combo1.Text & "' AND '" & Combo2.Text & "'" & _
    '            " ORDER BY A.Secuencia, PM.Modelo, PM.CveTela"
    '            .Open Options:=adCmdText
    '    End With

    Call usersesion.Consulta("Execute BuscaPedido4 " & Text1.Text & ",'" & Text3.Text & "','" & Combo1.Text & "','" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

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
    Label21.DataField = "NomCliente"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "PrendasTotales"
    '    Set Label33.DataSource = mi_recordset
    '    Label33.DataField = "PrendasTotales"
    '    Set Label42.DataSource = mi_recordset
    '    Label42.DataField = "ConsumoTotalTela"

    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'Secuencia
        Grid2.TextMatrix(i, 1) = Label4  'NoPedido
        Grid2.TextMatrix(i, 2) = Label5  'Consec
        Grid2.TextMatrix(i, 3) = Label21  'Cliente
        Grid2.TextMatrix(i, 4) = Label14  'Coord
        Grid2.TextMatrix(i, 5) = Label15  'Modelo
        Grid2.TextMatrix(i, 6) = Label16  'TELA
        Grid2.TextMatrix(i, 7) = Label17  'Color
        Grid2.TextMatrix(i, 8) = Label22  'pRENDAS A CONFECCIONAR
        Grid2.TextMatrix(i, 9) = Label18  'Status
        Grid2.TextMatrix(i, 10) = Label19  'Tiempo Proceso
        Grid2.TextMatrix(i, 11) = Label20  'Comentarios

        '        Grid2.TextMatrix(i, 12) = Label33  'Prendas a Confeccionar
        '        Grid2.TextMatrix(i, 13) = Label42  'Prendas Totales
        '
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
    
    If Combo1.Text = "" Or Combo2.Text = "" Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist051009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT A.CveProceso, A.NoPedido" & _
        '                  ", A.Consec, PM.Programa" & _
        '                  " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM" & _
        '                  " WHERE P.NoPedido=PM.NoPedido" & _
        '                  " AND PM.NoPedido=A.NoPedido" & _
        '                  " AND PM.Consec=A.Consec" & _
        '                  " AND A.CveProceso=" & Text1.Text & "" & _
        '                  " AND PM.Programa='" & Text3.Text & "'" & _
        '                  " AND P.StatusPedido='P'"
        '              .Open Options:=adCmdText
        '        End With

        Call usersesion.Consulta("Execute BuscaPedido " & Text1.Text & ",'" & Text3.Text & "'", mi_conexion, mi_recordset, False, False)

        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con ese proceso o ese programa que busca", vbCritical, "Uniformes Altima"
            'Text1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            'CabeceraGrid4
                    
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If CboStatus.Visible = True Then
                If CboStatus.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "F"
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = CboStatus.Text
                End If

            ElseIf Text8.Visible = True Then

                If Text8.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                End If

            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                End If

            ElseIf Text2.Visible = True Then

                If Text2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
                End If
            End If

            'Entrar al procedimiento
            OcultarControles
            
            If Text1 = "" Then
                ComboProcesos_Validate (False)
            End If
            
            Dim i As Integer

            'Entra al procedimiento
            'llenaGridProcesoProg4

            'Grid4.Rows = Grid4.Rows

            'Aoarece la pantalla de proceso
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

                'If Grid4.Rows > i Then
                    
                If Grid2.TextMatrix(i, 0) = "" Then
                    Grid2.TextMatrix(i, 0) = "."
                End If
                    
                If Grid2.TextMatrix(i, 9) = "" Then
                    Grid2.TextMatrix(i, 9) = "F"
                ElseIf Grid2.TextMatrix(i, 9) = "F" Or Grid2.TextMatrix(i, 9) = "P" Or Grid2.TextMatrix(i, 9) = "C" Then
                        
                Else
                    Grid2.TextMatrix(i, 9) = "F"
                End If
                                   
                If Grid2.TextMatrix(i, 10) = "" Then
                    Grid2.TextMatrix(i, 10) = 0
                ElseIf Not IsNumeric(Grid2.TextMatrix(i, 10)) Then
                    Grid2.TextMatrix(i, 10) = 0
                End If
                    
                If Grid2.TextMatrix(i, 11) = "" Then
                    Grid2.TextMatrix(i, 11) = "."
                End If
                    
                'Comando que actualiza un registro
                'On Error Resume Next
                    
                'ist051009
                '                    Query = "UPDATE TAvances" & _
                '                    " SET Secuencia='" & Grid2.TextMatrix(i, 0) & "'" & _
                '                    " WHERE NoPedido='" & Grid2.TextMatrix(i, 1) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
                    
                XSQL = "Execute ActualizarAvance "
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 1) & "',"
                XSQL = XSQL & "" & Grid2.TextMatrix(i, 2) & ","
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 0) & "'"
                    
                Set mi_comando = New ADODB.Command
                '                    With mi_comando
                '                        .ActiveConnection = mi_conexion
                '                        'ist051009 .CommandText = Query
                '                        .CommandText = XSQL
                '                        .CommandType = adCmdText
                '                    End With
                '                    mi_comando.Execute registro
                    
                registro = 0
                Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
                    
                Set mi_comando = Nothing
                    
                'Comando que actualiza un registro
                'On Error Resume Next
                    
                'ist051009
                '                    Query = "UPDATE TAvances" & _
                '                    " SET TiempoProceso=" & Grid2.TextMatrix(i, 10) & "" & _
                '                    ", Comentarios='" & Grid2.TextMatrix(i, 11) & "'" & _
                '                    " WHERE CveProceso=" & Text1.Text & "" & _
                '                    " AND NoPedido='" & Grid2.TextMatrix(i, 1) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 2) & ""
                    
                XSQL = "Execute ActualizarAvance2 "
                XSQL = XSQL & "" & Text1.Text & ","
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 1) & "',"
                XSQL = XSQL & "" & Grid2.TextMatrix(i, 2) & ","
                XSQL = XSQL & "" & Grid2.TextMatrix(i, 10) & ","
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 11) & "'"
                    
                Set mi_comando = New ADODB.Command
                '                    With mi_comando
                '                        .ActiveConnection = mi_conexion
                '                        'ist051009 .CommandText = Query
                '                        .CommandText = XSQL
                '                        .CommandType = adCmdText
                '                    End With
                '                    mi_comando.Execute registro
                    
                registro = 0
                Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
                    
                '                    Set mi_comando = Nothing
                '
                '                    'Comando que actualiza un registro
                '                    'On Error Resume Next
                '                    Query = "UPDATE TPedXMod" & _
                '                    " SET StatusTela='" & Grid2.TextMatrix(i, 9) & "'" & _
                '                    " WHERE NoPedido='" & Grid2.TextMatrix(i, 1) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 2) & "" ' & _
                '                    " AND StatusTela='" & Grid2.TextMatrix(i, 9) & "'"
                '                    Set mi_comando = New ADODB.Command
                '                    With mi_comando
                '                        .ActiveConnection = mi_conexion
                '                        .CommandText = Query
                '                        .CommandType = adCmdText
                '                    End With
                '                    mi_comando.Execute registro
                '
                '                    Set mi_comando = Nothing
                'End If
            Next i

            'Oculta la pantalla de proceso
            FProceso.Visible = False

            If registro > 0 Then
                'Grid4.Clear
                MsgBox "Los registros han sido modificados", vbInformation + vbOKOnly
                '                cmdBuscar.Caption = "&Buscar"
                '                cmdBuscar.Picture = Picture2.Picture
                '                cmdBuscar.ToolTipText = "Buscar un Registro"
                '                'Cambiar las propiedades de los controles
                '                Text1.Text = ""
                '                Text3.Text = ""
                '                combo1.Text = ""
                '                combo1.Text = ""
                '                LlenarCombos
                '                LlenaComboProcesos
                '                ComboProcesos.Locked = False
                '                Text3.Locked = False
                '                combo1.Enabled = True
                '                Combo2.Enabled = True
                '                Text6.Text = ""
                '                Text7.Text = ""
                '                Text9.Text = ""
                '                Text4.Text = ""
                '                Text10.Text = ""
                '                Text9.Locked = True
                '                Text4.Locked = True
                '                Text10.Locked = True
                '                Text6.Visible = False
                '                Text7.Visible = False
                '                Text9.Visible = False
                '                Text4.Visible = False
                '                Text10.Visible = False
                '                Lcortadores.Visible = False
                '                Lhrsdia.Visible = False
                '                Lhrssumar.Visible = False
                '                Lsumatoria.Visible = False
                '                Lcalculo.Visible = False
                '                CmdCalcular.Visible = False
                '                OcultarControles
                '                cmdCerrar.Enabled = True
                '                cmdModificar.Enabled = False
                '                ComboProcesos.SetFocus
                '                Grid2.Clear
                '                Grid2.Enabled = False
                '                Grid2.Visible = False
            End If
        End If
    
    ElseIf Combo1.Text <> "" And Combo2.Text <> "" Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist051009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT A.CveProceso, A.NoPedido" & _
        '                ", A.Consec, PM.Programa" & _
        '                " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM" & _
        '                " WHERE P.NoPedido=PM.NoPedido" & _
        '                " AND PM.NoPedido=A.NoPedido" & _
        '                " AND PM.Consec=A.Consec" & _
        '                " AND A.CveProceso=" & Text1.Text & "" & _
        '                " AND PM.Programa='" & Text3.Text & "'" & _
        '                " AND PM.Modelo BETWEEN '" & Combo1.Text & "' AND '" & Combo2.Text & "'" & _
        '                " AND P.StatusPedido='P'"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute BuscaPedido2 " & Text1.Text & ",'" & Text3.Text & "','" & Combo1.Text & "','" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con los datos que busca", vbCritical, "Uniformes Altima"
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            
            'CabeceraGrid4
                    
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If CboStatus.Visible = True Then
                If CboStatus.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "F"
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = CboStatus.Text
                End If

            ElseIf Text8.Visible = True Then

                If Text8.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                End If

            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                End If

            ElseIf Text2.Visible = True Then

                If Text2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
                End If
            End If

            'Entrar al procedimiento
            OcultarControles
            
            If Text1 = "" Then
                ComboProcesos_Validate (False)
            End If
            
            'Entra al procedimiento
            'llenaGridProcesoXModelos4

            'Grid4.Rows = Grid4.Rows

            'Aoarece la pantalla de proceso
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

                '    If Grid4.Rows > i Then

                If Grid2.TextMatrix(i, 0) = "" Then
                    Grid2.TextMatrix(i, 0) = "."
                End If
                    
                If Grid2.TextMatrix(i, 9) = "" Then
                    Grid2.TextMatrix(i, 9) = "F"
                ElseIf Grid2.TextMatrix(i, 9) = "F" Or Grid2.TextMatrix(i, 9) = "P" Or Grid2.TextMatrix(i, 9) = "C" Then
                        
                Else
                    Grid2.TextMatrix(i, 9) = "F"
                End If
                                   
                If Grid2.TextMatrix(i, 10) = "" Then
                    Grid2.TextMatrix(i, 10) = 0
                ElseIf Not IsNumeric(Grid2.TextMatrix(i, 10)) Then
                    Grid2.TextMatrix(i, 10) = 0
                End If
                    
                If Grid2.TextMatrix(i, 11) = "" Then
                    Grid2.TextMatrix(i, 11) = "."
                End If
                    
                'Comando que actualiza un registro
                'On Error Resume Next
                    
                'ist051009
                '                    Query = "UPDATE TAvances" & _
                '                    " SET Secuencia='" & Grid2.TextMatrix(i, 0) & "'" & _
                '                    " WHERE NoPedido='" & Grid2.TextMatrix(i, 1) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 2) & ""

                XSQL = "Execute ActualizarAvance "
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 1) & "',"
                XSQL = XSQL & "" & Grid2.TextMatrix(i, 2) & ","
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 0) & "'"

                Set mi_comando = New ADODB.Command

                With mi_comando
                    .ActiveConnection = mi_conexion
                    'ist051009 .CommandText = Query
                    .CommandText = XSQL
                    .CommandType = adCmdText
                End With

                mi_comando.Execute registro
                    
                Set mi_comando = Nothing
                    
                'Comando que actualiza un registro
                'On Error Resume Next
                    
                'ist051009
                '                    Query = "UPDATE TAvances" & _
                '                    " SET TiempoProceso=" & Grid2.TextMatrix(i, 10) & "" & _
                '                    ", Comentarios='" & Grid2.TextMatrix(i, 11) & "'" & _
                '                    " WHERE CveProceso=" & Text1.Text & "" & _
                '                    " AND NoPedido='" & Grid2.TextMatrix(i, 1) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 2) & ""

                XSQL = "Execute ActualizarAvance2 "
                XSQL = XSQL & "" & Text1.Text & ","
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 1) & "',"
                XSQL = XSQL & "" & Grid2.TextMatrix(i, 2) & ", "
                XSQL = XSQL & "" & Grid2.TextMatrix(i, 10) & ","
                XSQL = XSQL & "'" & Grid2.TextMatrix(i, 11) & "'"

                Set mi_comando = New ADODB.Command

                With mi_comando
                    .ActiveConnection = mi_conexion
                    'ist051009 .CommandText = Query
                    .CommandText = XSQL
                    .CommandType = adCmdText
                End With

                mi_comando.Execute registro
                    
                '                    Set mi_comando = Nothing
                '                    'Comando que actualiza un registro
                '                    'On Error Resume Next
                '                    Query = "UPDATE TPedXMod" & _
                '                    " SET StatusTela='" & Grid2.TextMatrix(i, 9) & "'" & _
                '                    " WHERE NoPedido='" & Grid2.TextMatrix(i, 1) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 2) & "" '& _
                '                    " AND StatusTela='" & Grid2.TextMatrix(i, 3) & "'"
                '                    Set mi_comando = New ADODB.Command
                '                    With mi_comando
                '                        .ActiveConnection = mi_conexion
                '                        .CommandText = Query
                '                        .CommandType = adCmdText
                '                    End With
                '                    mi_comando.Execute registro
                '
                '                    Set mi_comando = Nothing
                '  End If
            Next i

            'Oculta la pantalla de proceso
            FProceso.Visible = False

            If registro > 0 Then
                ' Grid4.Clear
                MsgBox "Los registros han sido modificado", vbInformation + vbOKOnly
                '                cmdBuscar.Caption = "&Buscar"
                '                cmdBuscar.Picture = Picture2.Picture
                '                cmdBuscar.ToolTipText = "Buscar un Registro"
                '                Text1.Text = ""
                '                Text3.Text = ""
                '                combo1.Text = ""
                '                combo1.Text = ""
                '                LlenarCombos
                '                LlenaComboProcesos
                '                ComboProcesos.Locked = False
                '                Text3.Locked = False
                '                combo1.Enabled = True
                '                Combo2.Enabled = True
                '                Text6.Text = ""
                '                Text7.Text = ""
                '                Text9.Text = ""
                '                Text4.Text = ""
                '                Text10.Text = ""
                '                Text9.Locked = True
                '                Text4.Locked = True
                '                Text10.Locked = True
                '                Text6.Visible = False
                '                Text7.Visible = False
                '                Text9.Visible = False
                '                Text4.Visible = False
                '                Text10.Visible = False
                '                Lcortadores.Visible = False
                '                Lhrsdia.Visible = False
                '                Lhrssumar.Visible = False
                '                Lsumatoria.Visible = False
                '                Lcalculo.Visible = False
                '                CmdCalcular.Visible = False
                '                OcultarControles
                '                cmdCerrar.Enabled = True
                '                cmdModificar.Enabled = False
                '                Text1.SetFocus
                '                Grid2.Clear
                '                Grid2.Enabled = False
                '                Grid2.Visible = False
            End If
        End If
    End If

End Sub

'Public Sub llenaGridProcesoProg4()
'    'Procedimiento para llenar el grid2 o tabla
'    Dim i As Integer
'
'    Set mi_recordset = New ADODB.Recordset
'
'    With mi_recordset
'            .ActiveConnection = mi_conexion
'            .CursorLocation = adUseClient
'            .CursorType = adOpenStatic
'            .LockType = adLockOptimistic
''            .Source = "SELECT P.NoPedido, PM.Consec" & _
''            ", PM.FecRecTela, PM.StatusTela" & _
''            ", PM.CveRuta, PM.Programa, PM.Secuencia" & _
''            " FROM TPedidos AS P, TPedXMod AS PM" & _
''            " WHERE P.NoPedido=PM.NoPedido" & _
''            " AND P.NoPedido='" & Text1 & "'" & _
''            " ORDER BY P.NoPedido, PM.Consec"
'            .Source = "SELECT A.Secuencia, A.NoPedido" & _
'            ", A.Consec, PM.StatusTela, A.TiempoProceso, A.Comentarios" & _
'            " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND PM.NoPedido=A.NoPedido" & _
'            " AND PM.Consec=A.Consec" & _
'            " AND A.CveProceso=" & Text1.Text & "" & _
'            " AND PM.Programa='" & Text3.Text & "'" & _
'            " AND P.StatusPedido='P'" & _
'            " ORDER BY A.Secuencia, PM.Modelo, PM.CveTela"
'            .Open Options:=adCmdText
'    End With
'
'    Set Label6.DataSource = mi_recordset
'    Label6.DataField = "Secuencia"
'    Set Label7.DataSource = mi_recordset
'    Label7.DataField = "NoPedido"
'    Set Label9.DataSource = mi_recordset
'    Label9.DataField = "Consec"
'    Set Label10.DataSource = mi_recordset
'    Label10.DataField = "StatusTela"
'    Set Label11.DataSource = mi_recordset
'    Label11.DataField = "TiempoProceso"
'    Set Label12.DataSource = mi_recordset
'    Label12.DataField = "Comentarios"
''    Set Label13.DataSource = mi_recordset
''    Label13.DataField = "Programa"
''
'    Grid4.Rows = mi_recordset.RecordCount + 2
'
'    i = 2
'    While Not mi_recordset.EOF
'        Grid4.TextMatrix(i, 0) = Label6  'Secuencia
'        Grid4.TextMatrix(i, 1) = Label7  'NoPedido
'        Grid4.TextMatrix(i, 2) = Label9  'Consec
'        Grid4.TextMatrix(i, 3) = Label10  'StatusTela
'        Grid4.TextMatrix(i, 4) = Label11  'TiempoProceso
'        Grid4.TextMatrix(i, 5) = Label12  'Comentarios
'        'Grid4.TextMatrix(i, 6) = Label13  'Programa
'
'        mi_recordset.MoveNext
'        i = i + 1
'    Wend
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'End Sub

Public Sub llenaGridProcesoXModelos4()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    ''            .Source = "SELECT P.NoPedido, PM.Consec" & _
    ''            ", PM.FecRecTela, PM.StatusTela" & _
    ''            ", PM.CveRuta, PM.Programa, PM.Secuencia" & _
    ''            " FROM TPedidos AS P, TPedXMod AS PM" & _
    ''            " WHERE P.NoPedido=PM.NoPedido" & _
    ''            " AND P.NumCliente=" & Text3 & "" & _
    ''            " ORDER BY P.NoPedido, PM.Consec"
    '        .Source = "SELECT A.Secuencia, A.NoPedido" & _
    '        ", A.Consec, PM.StatusTela, A.TiempoProceso, A.Comentarios" & _
    '        " FROM TPedidos AS P, TAvances AS A, TPedXMod AS PM" & _
    '        " WHERE P.NoPedido=PM.NoPedido" & _
    '        " AND PM.NoPedido=A.NoPedido" & _
    '        " AND PM.Consec=A.Consec" & _
    '        " AND A.CveProceso=" & Text1.Text & "" & _
    '        " AND PM.Programa='" & Text3.Text & "'" & _
    '        " AND P.StatusPedido='P'" & _
    '        " AND PM.Modelo BETWEEN '" & Combo1.Text & "' AND '" & Combo2.Text & "'" & _
    '        " ORDER BY A.Secuencia, PM.Modelo, PM.CveTela"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaPedido5 " & Text1.Text & ",'" & Text3.Text & "','" & Combo1.Text & "','" & Combo2.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label6.DataSource = mi_recordset
    Label6.DataField = "Secuencia"
    Set Label7.DataSource = mi_recordset
    Label7.DataField = "NoPedido"
    Set Label9.DataSource = mi_recordset
    Label9.DataField = "Consec"
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "StatusTela"
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "TiempoProceso"
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "Comentarios"
    '    Set Label13.DataSource = mi_recordset
    '    Label13.DataField = "Programa"
    '
    Grid4.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 0) = Label6  'Secuencia
        Grid4.TextMatrix(i, 1) = Label7  'NoPedido
        Grid4.TextMatrix(i, 2) = Label9  'Consec
        Grid4.TextMatrix(i, 3) = Label10  'StatusTela
        Grid4.TextMatrix(i, 4) = Label11  'TiempoProceso
        Grid4.TextMatrix(i, 5) = Label12  'Comentarios
        'Grid4.TextMatrix(i, 6) = Label13  'Programa
        
        mi_recordset.MoveNext
        i = i + 1

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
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

Private Sub Text3_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub CmdCalcular_Click()

    If Text6 <> "" And Text7 <> "" Then

        Dim Dias_Carga As Double, f As Integer, Sumahrsproceso As Double
        
        OcultarControles
        
        'Procedimiento para que la fila del & _
         grid2 este llenada correctamente

        For f = 2 To Grid2.Rows - 1

            If Grid2.TextMatrix(f, 10) <> "" Then
                If IsNumeric(Grid2.TextMatrix(f, 10)) Then
                                                
                Else
                    Grid2.TextMatrix(f, 10) = 0
                End If

            Else
                Grid2.TextMatrix(f, 10) = 0
            End If

        Next f
        
        Dim cantidadentera As String, cantidaddecimal As String, cantidadreal As String

        Dim sumaenteros    As Double, sumadecimales As Double

        Dim puntos         As Double

        Dim cuantos        As Double

        Dim sCuantos       As Double

        Dim Inicio         As Integer
        
        Sumahrsproceso = 0
        sumaenteros = 0
        sumadecimales = 0
        cantidadentera = 0
        cantidaddecimal = 0
        
        'Suma todas las hrs por proceso
        For f = 2 To Grid2.Rows - 1
            
            sCuantos = 0
            Inicio = 1

            puntos = InStr(Inicio, Grid2.TextMatrix(f, 10), ".")

            Do While puntos > 0
                sCuantos = sCuantos + 1
                Inicio = puntos + 1
                puntos = InStr(Inicio, Grid2.TextMatrix(f, 10), ".")
            Loop

            cuantos = sCuantos

            If cuantos = 1 Then
                Grid2.TextMatrix(f, 10) = Format(Grid2.TextMatrix(f, 10), "####.00")
            
                'Saca los valores respetivos de enteros y decimales
                cantidadentera = Mid(Grid2.TextMatrix(f, 10), 1, InStr(1, Grid2.TextMatrix(f, 10), ".") - 1)
                cantidaddecimal = Right(Grid2.TextMatrix(f, 10), 2)
                
                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
                
                If cantidaddecimal = "" Then
                    cantidaddecimal = 0
                End If
                
                If Len(cantidaddecimal) <= 1 Then
                    'cantidaddecimal = "." & cantidaddecimal
                    'Suma los valores de cada operacion entera o decimal
                    sumaenteros = sumaenteros + cantidadentera
                    sumadecimales = sumadecimales + cantidaddecimal
                    
                    If sumadecimales < 60 Then
                        'Text4.Text = cantidadentera & "." & cantidaddecimal
                    Else
                        cantidadreal = sumadecimales - 60
                        sumaenteros = sumaenteros + 1
                        
                        sumadecimales = cantidadreal
                    End If

                Else
                    '                    cantidaddecimal = "." & cantidaddecimal
                    '                    'Suma los valores de cada operacion entera o decimal
                    sumaenteros = sumaenteros + cantidadentera
                    sumadecimales = sumadecimales + cantidaddecimal
                    
                    If sumadecimales < 60 Then
                        'Text4.Text = cantidadentera & "." & cantidaddecimal
                    Else
                        cantidadreal = sumadecimales - 60
                        sumaenteros = sumaenteros + 1
                        
                        sumadecimales = cantidadreal
                    End If
                End If

            Else
                'valores enteros y decimales en 0
                cantidadentera = Grid2.TextMatrix(f, 10)
                cantidaddecimal = 0
                
                'Suma los valores de cada operacion entera o decimal
                sumaenteros = sumaenteros + cantidadentera
                sumadecimales = sumadecimales + cantidaddecimal
            End If
         
        Next f
        
        If sumadecimales < 10 Then
            cantidaddecimal = "." & "0" & sumadecimales
        Else
            cantidaddecimal = "." & sumadecimales
        End If
        
        Text4 = sumaenteros + cantidaddecimal
        
        Text4 = Format(Text4, "####.00")
        
        cantidadentera = Mid(Text4, 1, InStr(1, Text4, ".") - 1)
        
        If cantidadentera = "" Then
            cantidadentera = 0
        End If
              
        cantidaddecimal = Right(Text4, 2)
        
        If cantidaddecimal = "" Then
            cantidaddecimal = 0
        End If
        
        If cantidaddecimal < 60 Then
            Text4.Text = cantidadentera & "." & cantidaddecimal
        Else
            cantidadreal = cantidaddecimal - 60
            cantidadentera = cantidadentera + 1

            If Len(cantidadreal) <= 1 Then
                cantidadreal = ".0" & cantidadreal
                cantidadreal = Format(cantidadreal, ".00")
                Text4.Text = cantidadentera & cantidadreal
                Text4 = Format(Text4, "####.00")
            Else
                cantidadreal = "." & cantidadreal
                cantidadreal = Format(cantidadreal, ".00")
                Text4.Text = cantidadentera & cantidadreal
                Text4 = Format(Text4, "####.00")
            End If
        End If
        
        Text10 = Text4 / Text9
        
        If Text10 <> 0 Or Text10 <> "" Then
            Text10 = Format(Text10, "####.##")

            If Not IsNumeric(Text10) Then
                Text10 = 0
            End If
        End If

    Else
        MsgBox "Debes calcular el Total de Hrs. x Día" & vbCrLf & vbCrLf & "¡Introduce un No de Cortadores y/o las horas a descontar!", vbCritical, "Uniformes Altima"
        Text6.SetFocus
    End If

End Sub

Sub LlenaComboProcesos()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    With mi_recordset   'Abrir un Recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT DesProceso" & _
    '        " FROM TProcesos" & _
    '        " ORDER BY DesProceso;"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaProceso", mi_conexion, mi_recordset, False, False)
    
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
    
    'ist051009
    '    With mi_recordset   'Abrir un Recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT CveProceso" & _
    '        " FROM TProcesos" & _
    '        " WHERE DesProceso='" & ComboProcesos.Text & "';"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaProceso2 '" & ComboProcesos.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Text1.Text = mi_recordset("CveProceso").value
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

'Private Sub cmdCalcular_Click()
'    If Text6 <> "" And Text7 <> "" Then
'        Dim Dias_Carga As Double, f As Integer, Sumahrsproceso As Double
'
'        'Procedimiento para que la fila del & _
'        grid2 este llenada correctamente
'        For f = 2 To Grid2.Rows - 1
'            If Grid2.TextMatrix(f, 8) <> "" Then
'                If IsNumeric(Grid2.TextMatrix(f, 8)) Then
'
'                Else
'                    Grid2.TextMatrix(f, 8) = 0
'                End If
'            Else
'                Grid2.TextMatrix(f, 8) = 0
'            End If
'        Next f
'
'        Dim cantidadentera As String, cantidaddecimal As String, cantidadreal As String
'        Dim sumaenteros As Double, sumadecimales As Double
'        Dim puntos As Double
'        Dim cuantos As Double
'        Dim sCuantos As Double
'        Dim Inicio As Integer
'
'        Sumahrsproceso = 0
'        sumaenteros = 0
'        sumadecimales = 0
'        cantidadentera = 0
'        cantidaddecimal = 0
'
'        'Suma todas las hrs por proceso
'        For f = 2 To Grid2.Rows - 1
'
'            sCuantos = 0
'            Inicio = 1
'
'            puntos = InStr(Inicio, Grid2.TextMatrix(f, 8), ".")
'            Do While puntos > 0
'            sCuantos = sCuantos + 1
'                Inicio = puntos + 1
'                puntos = InStr(Inicio, Grid2.TextMatrix(f, 8), ".")
'            Loop
'            cuantos = sCuantos
'
'            If cuantos = 1 Then
'                Grid2.TextMatrix(f, 8) = Format(Grid2.TextMatrix(f, 8), "####.00")
'
'                'Saca los valores respetivos de enteros y decimales
'                cantidadentera = Mid(Grid2.TextMatrix(f, 8), 1, InStr(1, Grid2.TextMatrix(f, 8), ".") - 1)
'                cantidaddecimal = Right(Grid2.TextMatrix(f, 8), 2)
'
'                If cantidadentera = "" Then
'                    cantidadentera = 0
'                End If
'
'                If cantidaddecimal = "" Then
'                    cantidaddecimal = 0
'                End If
'
'                If Len(cantidaddecimal) <= 1 Then
'                    cantidaddecimal = "." & cantidaddecimal
'                    'Suma los valores de cada operacion entera o decimal
'                    sumaenteros = sumaenteros + cantidadentera
'                    sumadecimales = sumadecimales + cantidaddecimal
'                Else
'                    cantidaddecimal = "." & cantidaddecimal
'                    'Suma los valores de cada operacion entera o decimal
'                    sumaenteros = sumaenteros + cantidadentera
'                    sumadecimales = sumadecimales + cantidaddecimal
'                End If
'            Else
'                'valores enteros y decimales en 0
'                cantidadentera = Grid2.TextMatrix(f, 8)
'                cantidaddecimal = 0
'
'                'Suma los valores de cada operacion entera o decimal
'                sumaenteros = sumaenteros + cantidadentera
'                sumadecimales = sumadecimales + cantidaddecimal
'            End If
'
'         Next f
'
'        Text4 = sumaenteros + sumadecimales
'
'        Text4 = Format(Text4, "####.00")
'
'        cantidadentera = Mid(Text4, 1, InStr(1, Text4, ".") - 1)
'
'        If cantidadentera = "" Then
'            cantidadentera = 0
'        End If
'
'        cantidaddecimal = Right(Text4, 2)
'
'        If cantidaddecimal = "" Then
'            cantidaddecimal = 0
'        End If
'
'        If cantidaddecimal < 60 Then
'            Text4.Text = cantidadentera & "." & cantidaddecimal
'        Else
'            cantidadreal = cantidaddecimal - 60
'            cantidadentera = cantidadentera + 1
'            If Len(cantidadreal) <= 1 Then
'                cantidadreal = ".0" & cantidadreal
'                cantidadreal = Format(cantidadreal, ".00")
'                Text4.Text = cantidadentera & cantidadreal
'                Text4 = Format(Text4, "####.00")
'            Else
'                cantidadreal = "." & cantidadreal
'                cantidadreal = Format(cantidadreal, ".00")
'                Text4.Text = cantidadentera & cantidadreal
'                Text4 = Format(Text4, "####.00")
'            End If
'        End If
'
'        Text10 = Text4 / Text9
'
'        If Text10 <> 0 Or Text10 <> "" Then
'            Text10 = Format(Text10, "####.##")
'            If Not IsNumeric(Text10) Then
'                Text10 = 0
'            End If
'        End If
'    Else
'        MsgBox "Debes calcular el Total de Hrs. x Día" & vbCrLf & vbCrLf & _
'        "¡Introduce un No de Cortadores y/o las horas a descontar!", vbCritical, "Uniformes Altima"
'        Text6.SetFocus
'    End If
'
'End Sub
