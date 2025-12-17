VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form HOJATONOS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   8550
   ClientLeft      =   60
   ClientTop       =   390
   ClientWidth     =   11880
   Icon            =   "hojatonos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8550
   ScaleWidth      =   11880
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton CmdOrdena 
      Caption         =   "Ordenar"
      Height          =   375
      Left            =   2280
      TabIndex        =   61
      Top             =   1080
      Width           =   1095
   End
   Begin VB.TextBox Text7 
      Height          =   285
      Left            =   8880
      TabIndex        =   60
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton ExportarTodo 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Exp. Todo"
      Height          =   735
      Left            =   10080
      MouseIcon       =   "hojatonos.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "hojatonos.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   59
      ToolTipText     =   "Exportar todo"
      Top             =   480
      Width           =   855
   End
   Begin VB.TextBox Text6 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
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
      Left            =   8880
      TabIndex        =   48
      Top             =   0
      Visible         =   0   'False
      Width           =   2895
   End
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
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
      Height          =   285
      Left            =   6840
      TabIndex        =   45
      Top             =   240
      Width           =   1215
   End
   Begin VB.TextBox Text5 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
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
      Height          =   285
      Left            =   6840
      TabIndex        =   44
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   8160
      MouseIcon       =   "hojatonos.frx":AD9E
      MousePointer    =   99  'Custom
      Picture         =   "hojatonos.frx":B0A8
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Buscar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton ExportarExcel 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Exportar"
      Height          =   735
      Left            =   9120
      MouseIcon       =   "hojatonos.frx":B5EB
      MousePointer    =   99  'Custom
      Picture         =   "hojatonos.frx":B8F5
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Exportar"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   11040
      MouseIcon       =   "hojatonos.frx":C3FF
      MousePointer    =   99  'Custom
      Picture         =   "hojatonos.frx":C709
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Salir de la Ventana"
      Top             =   480
      Width           =   855
   End
   Begin VB.ComboBox Combo5 
      BackColor       =   &H00E0D3C5&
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
      Left            =   4680
      TabIndex        =   2
      Top             =   480
      Width           =   1215
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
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
      Left            =   3360
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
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
      Left            =   3360
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6240
      Left            =   0
      TabIndex        =   6
      Top             =   1560
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11007
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "hojatonos.frx":CA13
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "FProceso"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "text2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).ControlCount=   5
      Begin VB.TextBox text2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   120
         TabIndex        =   57
         Top             =   2760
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
         Left            =   4320
         TabIndex        =   50
         Top             =   1560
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
            Picture         =   "hojatonos.frx":CA2F
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   53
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
               TabIndex        =   54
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
            Picture         =   "hojatonos.frx":E7C1
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   51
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
               TabIndex        =   52
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "hojatonos.frx":10553
            TabIndex        =   55
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "hojatonos.frx":105BF
            TabIndex        =   56
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3840
         Left            =   8640
         TabIndex        =   7
         Top             =   2160
         Visible         =   0   'False
         Width           =   3195
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   38
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   37
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   36
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   35
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   34
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   33
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   32
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   31
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   30
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   29
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   28
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   27
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   26
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   24
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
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
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   22
            Top             =   480
            Visible         =   0   'False
            Width           =   615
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
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   375
            Left            =   1320
            TabIndex        =   17
            Top             =   2520
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            Height          =   375
            Left            =   1320
            TabIndex        =   16
            Top             =   2880
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            Height          =   375
            Left            =   1320
            TabIndex        =   15
            Top             =   3240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            Height          =   375
            Left            =   1320
            TabIndex        =   14
            Top             =   3600
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            Height          =   255
            Left            =   360
            TabIndex        =   13
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            Height          =   255
            Left            =   360
            TabIndex        =   12
            Top             =   2760
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            Height          =   255
            Left            =   1320
            TabIndex        =   11
            Top             =   3960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            Height          =   255
            Left            =   1320
            TabIndex        =   10
            Top             =   4200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label34 
            Caption         =   "Label34"
            Height          =   255
            Left            =   1320
            TabIndex        =   9
            Top             =   4440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   375
            Left            =   480
            TabIndex        =   8
            Top             =   4200
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6240
         Left            =   0
         TabIndex        =   49
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   11007
         _Version        =   393216
         Rows            =   5
         Cols            =   10
         FixedRows       =   4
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
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "hojatonos.frx":10625
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6360
         Left            =   0
         Picture         =   "hojatonos.frx":10787
         Stretch         =   -1  'True
         Top             =   -120
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   9360
      Picture         =   "hojatonos.frx":40462
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   43
      Top             =   600
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   8400
      Picture         =   "hojatonos.frx":4076C
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   42
      Top             =   600
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "hojatonos.frx":40CAF
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   58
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
            TextSave        =   "07/11/2015"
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
   Begin VB.Label LAyuda 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   $"hojatonos.frx":40EE3
      Height          =   375
      Left            =   3480
      TabIndex        =   62
      Top             =   1080
      Width           =   5535
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   120
      Picture         =   "hojatonos.frx":40F7D
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
   Begin VB.Label Label36 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Ancho:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   6120
      TabIndex        =   47
      Top             =   600
      Width           =   735
   End
   Begin VB.Label Label35 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Línea:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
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
      TabIndex        =   46
      Top             =   240
      Width           =   855
   End
   Begin VB.Label Label30 
      BackStyle       =   0  'Transparent
      Caption         =   "Coordinado:"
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
      Height          =   255
      Left            =   2280
      TabIndex        =   41
      Top             =   600
      Width           =   1095
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido:"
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
      Height          =   255
      Left            =   2280
      TabIndex        =   40
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Tela:"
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
      Height          =   255
      Left            =   4680
      TabIndex        =   39
      Top             =   240
      Width           =   1095
   End
End
Attribute VB_Name = "HOJATONOS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA HOJA DE TONOS ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización de la captura del TONOS
'             Seleccionando los modelos, telaS.
'
'Observaciones:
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

'ist191009 Dim mi_conexion As Connection
'ist191009 Dim mi_recordset As Recordset
'ist191009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

'Private Grid2.Row As Long             ' La última fila en que se editó en el grid2
'Private Grid2.Col As Long             ' La última columna en que se editó en el grid2
Dim NoPedido           As String

Dim i                  As Integer

Dim Color              As String

Dim RegTot             As Double

Dim NFila              As Integer, seleccion As Integer

Dim nohay              As Integer, Cambio As Integer

Dim AceptaRollos       As Integer

Dim cantidad           As Integer, cantidadAdic As Integer, Total As Double

Dim ctela              As String

Dim Noregistros        As Integer

Dim Rollos             As String, Metraje As String
    
Private Sub cmdCerrar_Click()
    
    If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Cierra la conexion a la bd y cierra la ventana
        mi_conexion.Close
        Unload Me
    End If

End Sub

Private Sub CmdOrdena_Click()

    Dim sinOrdenar As String

    If Grid2.TextMatrix(1, Grid2.col) = "Saco" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
        
    ElseIf Grid2.TextMatrix(1, Grid2.col) = "Pantalón" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
    
    ElseIf Grid2.TextMatrix(1, Grid2.col) = "Falda" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
        
    ElseIf Grid2.TextMatrix(1, Grid2.col) = "Chaleco" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
    
    ElseIf Grid2.TextMatrix(1, Grid2.col) = "Blusa" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
        
    ElseIf Grid2.TextMatrix(1, Grid2.col) = "Abrigo" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
    
    ElseIf Grid2.TextMatrix(1, Grid2.col) = "Camisa" And Grid2.TextMatrix(3, Grid2.col) <> "Cantidad" Then
        
        Grid2.col = Grid2.col
        sinOrdenar = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
        
        Grid2.Sort = flexSortStringAscending
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = sinOrdenar
    
    Else
        
        MsgBox "Solo Puede Ordenar la columna que tenga Tallas", vbCritical, "Uniformes Altima"
    
    End If
    
End Sub

Private Sub ExportarExcel_Click()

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
    
    'Poner los margenes al doc. de excel
    With xlsApp.ActiveSheet.PageSetup
        .LeftMargin = .Application.CentimetersToPoints(1)
        .RightMargin = .Application.CentimetersToPoints(1)
        .TopMargin = .Application.CentimetersToPoints(1)
        .BottomMargin = .Application.CentimetersToPoints(1)
    End With
    
    'Aparece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere mientras se exporta el documento a excel."
    LbCaso.Caption = "Exportando..."
    'RegTot = Grid2.Rows - 1
    
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    For iFila = 0 To Grid2.Rows - 1
            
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

    '    xlsWkHoja.Rows(Celda).Insert Shift:=xlDown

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
    
    For IColumna = 1 To Grid2.Cols - 1

        If Trim(xlsWkHoja.Cells(8, IColumna)) = "Cantidad" Then
            'MsgBox xlsWkHoja.Cells(8, IColumna)
            
            xlsWkHoja.Columns(IColumna).Delete Shift:=xlDown
            IColumna = IColumna - 1
        Else
            'MsgBox xlsWkHoja.Cells(8, IColumna)
        End If

    Next

    'Borramos las columnas que no deseamos _
     que aparezcan en nuestra hoja

    For IColumna = 1 To Grid2.Cols - 1

        If Trim(xlsWkHoja.Cells(5, IColumna)) = "E" Then
            'MsgBox xlsWkHoja.Cells(5, IColumna)
            
            xlsWkHoja.Columns(IColumna).Delete Shift:=xlDown
            IColumna = IColumna - 1
        Else
            'MsgBox xlsWkHoja.Cells(5, IColumna)
            'MsgBox xlsWkHoja.Cells(7, IColumna)
        End If

    Next
    
    'Hacemos nuestro encabezado
    IColumna = (Grid2.Cols) - Rollos

    iFila = Abs(IColumna / 2)
    xlsWkHoja.Cells(1, iFila) = "Hoja de Tonos"
    xlsWkHoja.Cells(1, iFila).HorizontalAlignment = 3
    xlsWkHoja.Cells(1, iFila).VerticalAlignment = 2
    
    xlsWkHoja.Cells(3, 2) = "Pedido:"
    xlsWkHoja.Cells(3, 3) = Text1.Text
    xlsWkHoja.Cells(3, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 2).VerticalAlignment = 2
    xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
    xlsWkHoja.Cells(4, 2) = "Cliente:"
    xlsWkHoja.Cells(4, 3) = Text6.Text
    xlsWkHoja.Cells(4, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, 2).VerticalAlignment = 2
    'xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    'xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
    
    xlsWkHoja.Cells(3, 7) = "Tela:"
    xlsWkHoja.Cells(3, 8) = Combo5.Text
    xlsWkHoja.Cells(3, 7).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 7).VerticalAlignment = 2
    xlsWkHoja.Cells(3, 8).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 8).VerticalAlignment = 2
    
    xlsWkHoja.Cells(4, 8) = "Corte"
    
    'Eliminamos la fila de Consecutivos
    'MsgBox xlsWkHoja.Cells(5, 3)
    xlsWkHoja.Rows(5).Delete Shift:=xlDown
    'Application.Cells(5, 1).EntireRow.Delete
    
    'Desplgamos y abrimos el doc. de excel y los controles
    xlsApp.Visible = True
    xlsApp.UserControl = True
    
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    FProceso.Visible = False
    
    MsgBox "El proceso ha sido efectuado satisfactoriamente" & vbCrLf & vbCrLf & "        Verifique su documento exportado", vbInformation + vbOKOnly, "Uniformes Altima"

End Sub

Private Sub ExportarTodo_Click()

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
    
    'Poner los margenes al doc. de excel
    With xlsApp.ActiveSheet.PageSetup
        .LeftMargin = .Application.CentimetersToPoints(1)
        .RightMargin = .Application.CentimetersToPoints(1)
        .TopMargin = .Application.CentimetersToPoints(1)
        .BottomMargin = .Application.CentimetersToPoints(1)
    End With
    
    'Aparece la pantalla de proceso
    FProceso.Visible = True
    Set_Barra
    LbProceso.Caption = " Espere mientras se exporta el documento a excel."
    LbCaso.Caption = "Exportando..."
    'RegTot = Grid2.Rows - 1
    
    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
    For iFila = 1 To Grid2.Rows - 1
            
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

    '    xlsWkHoja.Rows(Celda).Insert Shift:=xlDown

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
    
    'Borramos las columnas que no deseamos _
     que aparezcan en nuestra hoja
    '    iFila = RegTot + 3
    '    For IColumna = 1 To Rollos
    '        xlsWkHoja.Columns(iFila).Delete Shift:=xlDown
    '    Next
    
    'Hacemos nuestro encabezado
    IColumna = (Grid2.Cols) - Rollos

    iFila = Abs(IColumna / 2)
    xlsWkHoja.Cells(1, iFila) = "Hoja de Tonos"
    xlsWkHoja.Cells(1, iFila).HorizontalAlignment = 3
    xlsWkHoja.Cells(1, iFila).VerticalAlignment = 2
    
    xlsWkHoja.Cells(3, 2) = "Pedido:"
    xlsWkHoja.Cells(3, 3) = Text1.Text
    xlsWkHoja.Cells(3, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 2).VerticalAlignment = 2
    xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
    xlsWkHoja.Cells(4, 2) = "Cliente:"
    xlsWkHoja.Cells(4, 3) = Text6.Text
    xlsWkHoja.Cells(4, 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(4, 2).VerticalAlignment = 2
    'xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
    'xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
    
    xlsWkHoja.Cells(3, IColumna - 3) = "Tela:"
    xlsWkHoja.Cells(3, IColumna - 2) = Combo5.Text
    xlsWkHoja.Cells(3, IColumna - 3).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, IColumna - 3).VerticalAlignment = 2
    xlsWkHoja.Cells(3, IColumna - 2).HorizontalAlignment = 3
    xlsWkHoja.Cells(3, IColumna - 2).VerticalAlignment = 2
    
    xlsWkHoja.Cells(5, IColumna) = "Corte"
    
    'Eliminamos la fila de Consecutivos
    'MsgBox xlsWkHoja.Cells(5, 3)
    'xlsWkHoja.Rows(5).Delete Shift:=xlDown
    
    'Desplgamos y abrimos el doc. de excel y los controles
    xlsApp.Visible = True
    xlsApp.UserControl = True
    
    ' limpiamos las referencias de Excel
    Set xlsWkBook = Nothing
    Set xlsWkHoja = Nothing
    Set xlsApp = Nothing
    
    'Se oculta la pantalla de status
    FProceso.Visible = False
    
    MsgBox "El proceso ha sido efectuado satisfactoriamente" & vbCrLf & vbCrLf & "        Verifique su documento exportado", vbInformation + vbOKOnly, "Uniformes Altima"

End Sub

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist191009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist191009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Hoja de Tonos"
    LlenaCombo5
    Text1.Enabled = True
    Text3.Enabled = True
    Grid2.Enabled = False
    Grid2.Visible = False
    LAyuda.Visible = False
    CmdOrdena.Visible = False
    Combo5.Enabled = True
    ExportarExcel.Enabled = False
    ExportarTodo.Enabled = False
    Text1.Text = ""
    Text3.Text = ""
    Text6.Text = ""
    Text1.MaxLength = 15
    Text3.MaxLength = 2
    Text4.Text = ""
    Text4.Locked = True
    Text5.Locked = True
    Color = 0
    seleccion = 0
    Grid2.Rows = 5
    Grid2.Cols = 2
    OcultarControles    'Instrucción de Procedimiento
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set HOJATONOS = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 4
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 2                  ' Número de columnas, contando la cabecera
        .Rows = 5                  ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        '.RowHeight(0) = 210
        '.RowHeight(0) = 0
        .ColWidth(0) = 500          ' El ancho de la columna 0
        .TextMatrix(0, 0) = ""
        .TextMatrix(1, 0) = ""
        .TextMatrix(2, 0) = ""
        .TextMatrix(3, 0) = "Folio"
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .ColAlignment(0) = flexAlignCenterCenter
        
    End With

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
            'MSFlexGrid.CellBackColor = &H93BE89

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            'SiguienteCelda
            MSFlexGrid.SetFocus
            'MSFlexGrid.CellBackColor = &H93BE89

        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            'MSFlexGrid.CellBackColor = &H93BE89

        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            'MSFlexGrid.CellBackColor = &H93BE89

        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            'MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            ' MSFlexGrid.CellBackColor = &H93BE89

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

            'If Grid2.Col = 1 Then
            '         '   If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            '                'TxtEdit.Visible = True
            '                Edt = Chr(KeyAscii)
            '                Edt.SelStart = 1
            '            Else
            '                KeyAscii = 0
            '                Exit Sub
            '                'Edt = Chr(KeyAscii)
            '                'Edt.SelStart = 1
            '            End If
            '        ElseIf Grid2.Col = 2 Then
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
        
            '        ElseIf Grid2.Col = 3 Then
            '            If KeyAscii <> 39 Then
            '                'TxtEdit.Visible = True
            '                Edt = UCase(Chr(KeyAscii))
            '                Edt.SelStart = 1
            '            Else
            '                KeyAscii = 0
            '                Exit Sub
            '                'Edt = Chr(KeyAscii)
            '                'Edt.SelStart = 1
            '            End If
            '
            '        ElseIf Grid2.Col = 4 Then
            '            If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
            '                'TxtEdit.Visible = True
            '                Edt = UCase(Chr(KeyAscii))
            '                Edt.SelStart = 1
            '            Else
            '                KeyAscii = 0
            '                Exit Sub
            '                'Edt = Chr(KeyAscii)
            '                'Edt.SelStart = 1
            '            End If
            '
            '        ElseIf Grid2.Col = 5 Then
            '            If KeyAscii <> 39 Then
            '                'TxtEdit.Visible = True
            '                Edt = Chr(KeyAscii)
            '                Edt.SelStart = 1
            '            Else
            '                KeyAscii = 0
            '                Exit Sub
            '                'Edt = Chr(KeyAscii)
            '                'Edt.SelStart = 1
            '            End If
            '
            '        End If

    End Select
    
    '    If Grid2.Col = 2 Then
    '        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
    '        Grid2.CellTop - Screen.TwipsPerPixelY
    '        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    '
    '    ElseIf Grid2.Col = 3 Then
    '        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
    '        Grid2.CellTop - Screen.TwipsPerPixelY
    '        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    '
    '    Else
    ' Mostrar Edt en la posición correcta.
    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    '   End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Grid2_Click()
    
    If Grid2.ROW = Grid2.Rows - 1 Then
        If Cambio = 1 Then
            If Grid2.CellBackColor <> &HFFFFFF Then
                Color = Grid2.CellBackColor
                Grid2.CellBackColor = &HFFFFFF
                Cambio = 0
            End If

        Else
            
        End If

    Else

        If Grid2.TextMatrix(0, Grid2.col) = "E" Then
        
            If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Then
                LimpiaFila
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "*"
                Grid2.TextMatrix(Grid2.ROW, Grid2.Cols - 1) = Grid2.TextMatrix(2, Grid2.col)
                
                If Cambio = 1 Then
                    
                    If Grid2.CellBackColor <> &HFFFFFF Then
                        Color = Grid2.CellBackColor
                        Grid2.CellBackColor = &HFFFFFF
                        Cambio = 0
                    End If
                    
                Else
                    
                End If
                
                CalculaConsumoXRollo
                
            Else
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Grid2.TextMatrix(Grid2.ROW, Grid2.Cols - 1) = ""

                If Cambio = 1 Then
                    If Grid2.CellBackColor <> &HFFFFFF Then
                        Color = Grid2.CellBackColor
                        Grid2.CellBackColor = &HFFFFFF
                        Cambio = 0
                    End If
                    
                Else
                    
                End If
                
                CalculaConsumoXRollo
                
            End If

        Else

            If Cambio = 1 Then
                If Grid2.CellBackColor <> &HFFFFFF Then
                    Color = Grid2.CellBackColor
                    Grid2.CellBackColor = &HFFFFFF
                    Cambio = 0
                End If

            Else
                
            End If
        End If
    End If
    
End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    If Cambio = 1 Then
        If Grid2.CellBackColor <> &HFFFFFF Then
            Color = Grid2.CellBackColor
            Grid2.CellBackColor = &HFFFFFF
            Cambio = 0
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
  
    '    If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
    '
    '    Else
    '        MSFlexGridEdit Grid2, text2, KeyAscii
    '    End If
            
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

Sub grid2_LeaveCell()
    
    If Color <> &HFFFFFF Then
        Grid2.CellBackColor = Color
        'Color = Grid2.CellBackColor
        Color = &HFFFFFF
        Cambio = 0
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

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text2.Visible = False
End Sub

Private Sub Combo5_KeyPress(KeyAscii As Integer)

    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    
    If KeyAscii <> 39 Then

    Else
        KeyAscii = 0
    End If
    
End Sub

Private Sub Combo5_KeyDown(KeyCode As Integer, Shift As Integer)

    Select Case KeyCode

        Case vbKeyDelete
            m_bEditFromCode = True

        Case vbKeyBack
            m_bEditFromCode = True
    End Select
    
End Sub

Private Sub Combo5_Validate(KeepFocus As Boolean)
    'Procedimiento que sirve para validar que lo que se haya seleccionado & _
     del combo sea correcto
    
    If Combo5.Text <> "" Then

        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        Query = "SELECT CveTela" & _
        '        " FROM TTelas" & _
        '        " WHERE CveTela='" & Combo5.Text & "'"
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta617 '" & Combo5.Text & "'", mi_conexion, mi_recordset, False, False)

        If Not mi_recordset.EOF Then
            
        Else
            MsgBox "La Tela que escogio no es admitida, por favor selecciona una tela del combo", vbCritical, "Uniformes Altima"
           
            If Combo5.Visible = True Then
                KeepFocus = True
            End If
            
        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    Else
        Combo5.Text = ""
    End If

End Sub

Private Sub Combo5_Change()

    'Procedimiento que va buscando al cliente conforme se va escribiendo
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
            End If
        End If

    End With

End Sub

Public Sub LlenaCombo5()

    'Procedimiento que llena el combo con los clientes de la bd
    With Combo5
        .Clear
        
        'Crear Recordset
        Set rst = New ADODB.Recordset
        
        'ist191009
        '        With rst   'Abrir un Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockReadOnly
        '            .Source = "SELECT CveTela" & _
        '            " FROM TTelas" & _
        '            " ORDER BY CveTela;"
        '            rst.Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta618", mi_conexion, rst, False, False)
    
        While Not rst.EOF

            Me.Combo5.AddItem rst("CveTela").value
            rst.MoveNext

        Wend
    
        rst.Close  'Cerrar el Recordset
        Set rst = Nothing
    
    End With

End Sub

Private Sub cmdBuscar_Click()
    
    If Text1.Text = "" Then
        MsgBox "Introduce un numero de Pedido a buscar", vbExclamation + vbOKOnly
        Text1.SetFocus
        
    ElseIf Combo5.Text = "" Then
        MsgBox "Introduce una Clave de Tela a buscar", vbExclamation + vbOKOnly
        Combo5.SetFocus
        
    ElseIf Text3.Text = "" Then
        MsgBox "Introduce un numero de Coordinado a buscar", vbExclamation + vbOKOnly
        Text3.SetFocus
        
    Else
    
        'Consulta para Saber Si los registros existen
        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        Query = "SELECT P.NoPedido, PM.CveTela, PM.Coord, C.NomCliente" & _
        '        " FROM TPedidos AS P,TPedXMod AS PM, TClientes AS C" & _
        '        " WHERE P.NoPedido=PM.NoPedido" & _
        '        " AND P.NumCliente=C.NumCliente" & _
        '        " AND P.NoPedido ='" & Text1.Text & "'" & _
        '        " AND PM.CveTela='" & Combo5.Text & "'" & _
        '        " AND PM.Coord=" & Text3.Text & ""
        '
        '        mi_recordset.ActiveConnection = mi_conexion
        '        mi_recordset.CursorLocation = adUseClient
        '        mi_recordset.CursorType = adOpenForwardOnly
        '        mi_recordset.LockType = adLockReadOnly
        '        mi_recordset.Source = Query
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta619 '" & Text1.Text & "','" & Combo5.Text & "'," & Text3.Text, mi_conexion, mi_recordset, False, False)
        
        'Si hay datos
        If Not mi_recordset.EOF Then
            
            Text6 = mi_recordset("NomCliente").value
            
            mi_recordset.Close
            Set mi_recordset = Nothing
                    
            If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
            
                NoPedido = Text1.Text
                'Consulta para traer los datos de acuerdo al No de Pedido
                Set mi_recordset = New ADODB.Recordset
                    
                'ist191009
                '                With mi_recordset
                '                      .ActiveConnection = mi_conexion
                '                      .CursorLocation = adUseClient
                '                      .CursorType = adOpenForwardOnly
                '                      .LockType = adLockReadOnly
                '                      .Source = "SELECT PM.Modelo, PRENDA.TipoPrenda" & _
                '                      ", PRENDA.ConsTela" & _
                '                      " FROM TPedidos AS P, TPedXMod AS PM, TPrendas AS PRENDA" & _
                '                      " WHERE P.NoPedido=PM.NoPedido" & _
                '                      " AND PM.Modelo=PRENDA.NoPrenda" & _
                '                      " AND P.NoPedido ='" & Text1.Text & "'" & _
                '                      " AND PM.CveTela='" & Combo5.Text & "'" & _
                '                      " AND PM.Coord=" & Text3.Text & "" & _
                '                      " ORDER BY PM.Consec"
                '                      .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta620 '" & Text1.Text & "','" & Combo5.Text & "'," & Text3.Text, mi_conexion, mi_recordset, False, False)
                
                'Si no hay datos
                If mi_recordset.BOF Then
                    MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"
                    Text1.SetFocus
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                Else
                    'Si hay datos
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    CabeceraGrid
                                  
                    Set mi_recordset = New ADODB.Recordset
                    
                    'ist191009
                    '                    With mi_recordset
                    '                        .ActiveConnection = mi_conexion
                    '                        .CursorLocation = adUseClient
                    '                        .CursorType = adOpenStatic
                    '                        .LockType = adLockOptimistic
                    '                        .Source = "SELECT LinTela, Ancho" & _
                    '                        " FROM TTelas" & _
                    '                        " WHERE CveTela='" & Combo5.Text & "'"
                    '                        mi_recordset.Open Options:=adCmdText
                    '                    End With
                    
                    Call usersesion.Consulta("Execute Consulta621 '" & Combo5.Text & "'", mi_conexion, mi_recordset, False, False)
                
                    If mi_recordset.BOF Then
                        MsgBox " No hay Linea o Ancho para la tela que selecciono", vbCritical, "Tela sin Linea"
                        mi_recordset.Close
                        Set mi_recordset = Nothing

                        Exit Sub

                    Else
                        Text4 = mi_recordset("LinTela").value
                        Text5 = mi_recordset("Ancho").value
                        mi_recordset.Close
                        Set mi_recordset = Nothing
                    End If
                    
                    CargaGrid2
                    
                    If AceptaRollos = 0 Then
                        
                        MsgBox "Se ha cancelado el proceso." & vbCrLf & vbCrLf & "¡Por favor verifica que hayas" & vbCrLf & "introducido correctamente el" & vbCrLf & "No. de rollos de Tela con su" & vbCrLf & "respectivo metraje!", vbCritical, "Uniformes Altima"
                        Grid2.Clear

                        Exit Sub

                    End If
                    
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'Cambia propiedad de controles
                    Text1.Locked = True
                    Combo5.Locked = True
                    Text3.Locked = True
                    LAyuda.Visible = True
                    CmdOrdena.Visible = True
                    ExportarExcel.Enabled = True
                    ExportarTodo.Enabled = True
                    'cmdCerrar.Enabled = False
                    Grid2.Visible = True
                    Grid2.Enabled = True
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
                Text3.Text = ""
                Text4.Text = ""
                Text5.Text = ""
                Text6.Text = ""
                LlenaCombo5
                Combo5.Locked = False
                Text1.Locked = False
                Text3.Locked = False
                LAyuda.Visible = False
                CmdOrdena.Visible = False
                OcultarControles
                'cmdCerrar.Enabled = True
                Color = 0
                seleccion = 0
                Text1.SetFocus
                
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
                ExportarExcel.Enabled = False
                ExportarTodo.Enabled = False
            End If

        Else
            MsgBox "No hay registros que mostrar", vbCritical, "Uniformes Altima"
            Text1.SetFocus
        End If
    End If

End Sub

Public Sub CargaGrid2()

    Dim avance As Double

    Dim cadena As String
    
    'Aparece la Pantalla de Proceso
    FProceso.Visible = True
    LbProceso.Caption = " Espere mientras se realizan las peticiones."
    LbCaso.Caption = "Procesando..."
    
    'Entra al procedimiento
    Set_Barra
    avance = 1
    DibujaBarra (avance / 9)
    CargaEncabezadoInicial
    avance = avance + 1
    DibujaBarra (avance / 9)
    CargaFolios
    avance = avance + 1
    DibujaBarra (avance / 9)
    CalculaTotales
    avance = avance + 1
    DibujaBarra (avance / 9)
    CargaConsumoXPersona
    Grid2.TextMatrix(Grid2.Rows - 1, 0) = "Total"
    avance = avance + 1
    DibujaBarra (avance / 9)
    avance = avance + 1
    DibujaBarra (avance / 9)
    CargaColorGrid
    avance = avance + 1
    DibujaBarra (avance / 9)
    
    Dim a As Integer, IniciaRollo As Integer

    Dim c As Integer, r As Integer
    
    AceptaRollos = 0

    Do
        Rollos = InputBox("Ingresa el No de rollos a utilizar", Space(22) & "¡Uniformes Altima ! ")
        
        If IsNumeric(Rollos) Then
            If Rollos = 0 Then
                MsgBox "Ingresa un valor numerico mayor a 0", vbCritical, "Uniformes Altima"
                Rollos = 0
                AceptaRollos = 0
            
            ElseIf Rollos < 0 Then
                MsgBox "Ingresa un valor numerico mayor a 0", vbCritical, "Uniformes Altima"
                Rollos = 0
                AceptaRollos = 0
            End If
            
        ElseIf Rollos = "" Then
            AceptaRollos = 0
        Else
            MsgBox "Ingresa un valor numerico", vbCritical, "Clave Incorrecta"
            Rollos = 0
            AceptaRollos = 0
        End If
    
    Loop Until Trim(Rollos) = "" Or Trim(Rollos) <> 0
         
    If Trim(Rollos) = "" Then
        MsgBox "No se introdujo ningun rollo.", vbExclamation, "Uniformes Altima"
        AceptaRollos = 0
        'La Pantalla de Proceso se oculta
        FProceso.Visible = False

        Exit Sub

    Else
        AceptaRollos = 1
        IniciaRollo = Grid2.Cols
        Grid2.Cols = Grid2.Cols + (Rollos * 2)
           
        For a = 1 To Rollos
            
            Do
                Metraje = InputBox("Ingresa el metraje del rollo No. " & a, Space(22) & "¡Uniformes Altima ! ")
                
                If IsNumeric(Metraje) Then
                    If Metraje = 0 Then
                        MsgBox "Ingresa un valor numerico mayor a 0", vbCritical, "Uniformes Altima"
                        Metraje = 0
                    ElseIf Metraje < 0 Then
                        MsgBox "Ingresa un valor numerico mayor a 0", vbCritical, "Uniformes Altima"
                        Metraje = 0
                    End If

                ElseIf Metraje = "" Then
                    AceptaRollos = 0
                Else
                    MsgBox "Ingresa un valor numerico", vbCritical, "Clave Incorrecta"
                    Metraje = 0
                End If
            
            Loop Until Trim(Metraje) = "" Or Trim(Metraje) <> 0
                    
            If Trim(Metraje) = "" Then
                MsgBox "No se introdujo ningun metraje, esto cancela todo el proceso." & vbCrLf & vbCrLf & "¡Ingresa todo lo que se te pide para lograr el proceso!", vbCritical, "Uniformes Altima"
                AceptaRollos = 0
                'La Pantalla de Proceso se oculta
                FProceso.Visible = False

                Exit Sub

            Else
                AceptaRollos = 1
                Grid2.TextMatrix(0, IniciaRollo) = "E"
                Grid2.TextMatrix(1, IniciaRollo) = "Rollo"
                Grid2.TextMatrix(2, IniciaRollo) = a
                Grid2.TextMatrix(3, IniciaRollo) = Format$(Metraje, "####.00")
                
                Grid2.TextMatrix(0, IniciaRollo + Rollos) = ""
                Grid2.TextMatrix(1, IniciaRollo + Rollos) = "Rollo"
                Grid2.TextMatrix(2, IniciaRollo + Rollos) = a
                Grid2.TextMatrix(3, IniciaRollo + Rollos) = Format$(Metraje, "####.00")
                
                'Color a la columna del rollo editable
                c = IniciaRollo

                For r = 4 To Grid2.Rows - 1
                    Grid2.ROW = r
                    Grid2.col = c
                    'Pone el color a todos los Folios
                    Grid2.CellBackColor = &H93BE89        '&H005563DD&      'Azul
                Next
                
                'Color a la columna del rollo no editable
                c = IniciaRollo + Rollos

                For r = 4 To Grid2.Rows - 1
                    Grid2.ROW = r
                    Grid2.col = c
                    'Pone el color a todos los Folios
                    Grid2.CellBackColor = &HB49A78         '&H005563DD&      'Azul
                Next
                
                IniciaRollo = IniciaRollo + 1
                
            End If

        Next
                
    End If
       
    Grid2.FixedCols = 2 'RegTot + 2
    ColoreaEncabezados
    avance = avance + 1
    DibujaBarra (avance / 9)
    'MsgBox Grid2.TextMatrix(3, RegTot + 2)
    Grid2.col = RegTot + 2
    cadena = Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col)
    Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = "ZZZZ"
    Grid2.Sort = flexSortStringAscending
    Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = cadena
    AumentaFilayColumna
    avance = avance + 1
    DibujaBarra (avance / 9)
    'La Pantalla de Proceso se oculta
    FProceso.Visible = False
    
End Sub

Public Sub CargaEncabezadoInicial()
    
    Dim lineaCD     As String

    Dim consumt     As Double

    Dim Diferencia  As Double

    Dim ConsumoTela As Double
    
    Set mi_recordset = New ADODB.Recordset
        
    'ist191009
    '    With mi_recordset
    '          .ActiveConnection = mi_conexion
    '          .CursorLocation = adUseClient
    '          .CursorType = adOpenForwardOnly
    '          .LockType = adLockReadOnly
    '          .Source = "SELECT  PM.Consec, PM.Modelo" & _
    '                    ", PRENDA.TipoPrenda, PRENDA.ConsTela" & _
    '                    " FROM TPedidos AS P, TPedXMod AS PM, TPrendas AS PRENDA" & _
    '                    " WHERE P.NoPedido=PM.NoPedido" & _
    '                    " AND PM.Modelo=PRENDA.NoPrenda" & _
    '                    " AND P.NoPedido ='" & Text1.Text & "'" & _
    '                    " AND PM.CveTela='" & Combo5.Text & "'" & _
    '                    " AND PM.Coord=" & Text3.Text & "" & _
    '                    " ORDER BY PM.Consec"
    '                    .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta622 '" & Text1.Text & "','" & Combo5.Text & "'," & Text3.Text, mi_conexion, mi_recordset, False, False)
    
    If mi_recordset.RecordCount <> 0 Then
        Grid2.Cols = Grid2.Cols + (mi_recordset.RecordCount * 2)
        RegTot = mi_recordset.RecordCount
    End If
    
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "Consec"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "Modelo"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "TipoPrenda"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ConsTela"
    
    i = 2

    While Not mi_recordset.EOF
        
        Grid2.TextMatrix(0, i) = Label20  'consecutivo
        Grid2.TextMatrix(1, i) = Label15  'Tipo de Prenda
        Grid2.TextMatrix(2, i) = Label16  'Modelo
        Grid2.TextMatrix(3, i) = "Cantidad" 'CanPren + CanEsp
        
        Grid2.TextMatrix(0, i + mi_recordset.RecordCount) = Label20 'consecutivo
        Grid2.TextMatrix(1, i + mi_recordset.RecordCount) = Label15 'Tipo de Prenda
        Grid2.TextMatrix(2, i + mi_recordset.RecordCount) = Label16 'Modelo
        
        'Obtiene la linea de la tela,
        'y si es a cuadros le suma 10cm al consumo de la lista de materiales
            
        lineaCD = Right(Text4, 2)

        If lineaCD = "CD" Then
            consumt = Label17 + 0.1
            'tott = consumt * Grid2.TextMatrix(i, 2)
        Else
            consumt = Label17
            'tott = consumt * Grid2.TextMatrix(i, 2)
        End If
            
        Diferencia = 1.5 - Text5
        ConsumoTela = consumt + Diferencia
        
        Grid2.TextMatrix(3, i + mi_recordset.RecordCount) = ConsumoTela 'Consumos de Tela
        
        mi_recordset.MoveNext
        i = i + 1

    Wend
 
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub CalculaTotales()

    Dim a As Integer, CantidadTotal As Integer, i As Integer
    
    Grid2.Rows = Grid2.Rows + 1
    
    For a = 2 To RegTot + 1
        
        CantidadTotal = 0
        
        For i = 4 To Grid2.Rows - 1
        
            If Grid2.TextMatrix(i, a) = "" Then
                CantidadTotal = CantidadTotal + 0
            Else
                CantidadTotal = CantidadTotal + Grid2.TextMatrix(i, a)
            End If
        
        Next
   
        Grid2.TextMatrix(Grid2.Rows - 1, a) = CantidadTotal
        Grid2.TextMatrix(Grid2.Rows - 1, a + RegTot) = CantidadTotal
        
        'a = a + 1
    Next
    
End Sub

Public Sub AumentaFilayColumna()

    Dim i As Integer
    
    Grid2.Cols = Grid2.Cols + 1
    
    Grid2.TextMatrix(2, Grid2.Cols - 1) = "No."
    Grid2.TextMatrix(3, Grid2.Cols - 1) = "Rollo"
        
    For i = 0 To Grid2.Cols - 1
        Grid2.ColAlignment(i) = flexAlignCenterCenter
    Next i
        
End Sub

Public Sub CargaFolios()

    Dim myFolio  As Integer, q As Integer, suma As String

    Dim MyPrenda As String
    
    'Procedimiento para llenar el grid2 o tabla
    Set mi_recordset = New ADODB.Recordset
        
    'ist191009
    '    With mi_recordset
    '          .ActiveConnection = mi_conexion
    '          .CursorLocation = adUseClient
    '          .CursorType = adOpenForwardOnly
    '          .LockType = adLockReadOnly
    '          .Source = "SELECT PE.NoFolio, PM.Modelo, PER.CanPren, PER.CanEsp" & _
    '          ", IIf(PRENDAS.TipoPrenda='Saco',PE.TallaSaco,IIf(PRENDAS.TipoPrenda='Pantalón',PE.TallaPant" & _
    '          ", IIf(PRENDAS.TipoPrenda='Chaleco',PE.TallaChal,IIf(PRENDAS.TipoPrenda='Falda',PE.TallaFal" & _
    '          ", IIf(PRENDAS.TipoPrenda='Blusa',PE.TallaBlusa,IIf(PRENDAS.TipoPrenda='Abrigo',PE.TallaAbrigo" & _
    '          ", IIf(PRENDAS.TipoPrenda='Camisa',PE.TallaCamisa,'S/T'))))))) AS Talla " & _
    '          " FROM TPersonal AS PE, TPersonalXCan AS PER, TPedXMod AS PM, TPrendas AS PRENDAS" & _
    '          " WHERE PM.NoPedido = PE.NoPedido" & _
    '          " AND PM.Consec=PER.Consec" & _
    '          " AND PE.NoFolio=PER.NoFolio" & _
    '          " AND PM.Modelo=PRENDAS.NoPrenda" & _
    '          " AND Mid(PE.NomEmp,1,3)<>'SPF'" & _
    '          " AND PE.NoPedido=PER.NoPedido" & _
    '          " AND PM.NoPedido ='" & Text1.Text & "'" & _
    '          " AND PM.CveTela='" & Combo5.Text & "'" & _
    '          " AND PM.Coord=" & Text3.Text & "" & _
    '          " ORDER BY PE.NoFolio, PM.Consec"
    '          .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta623 '" & Text1.Text & "','" & Combo5.Text & "'," & Text3.Text, mi_conexion, mi_recordset, False, False)

    Set Label23.DataSource = mi_recordset
    Label23.DataField = "NoFolio"
    Set Label25.DataSource = mi_recordset
    Label25.DataField = "Modelo"
    Set Label26.DataSource = mi_recordset
    Label26.DataField = "CanPren"
    Set Label27.DataSource = mi_recordset
    Label27.DataField = "CanEsp"
    Set Label28.DataSource = mi_recordset
    Label28.DataField = "Talla"

    i = 4

    While Not mi_recordset.EOF
            
        If myFolio = Label23 Then
                
            myFolio = Label23
            MyPrenda = Label25
                
            For q = 2 To Grid2.Cols - 1

                If Trim(Grid2.TextMatrix(2, q)) = Label25 Then
                        
                    'Se llena la suma de CanPren y CanEsp
                    suma = mi_recordset("CanPren").value + mi_recordset("CanEsp").value
                        
                    If suma = 0 Then
                        Grid2.TextMatrix(i, q) = ""
                        Grid2.TextMatrix(i, q + RegTot) = ""
                    Else
                            
                        'Se llena la talla
                        If Label28 = "S/T" Then
                            Grid2.TextMatrix(i, q + RegTot) = ""
                        Else
                            Grid2.TextMatrix(i, q + RegTot) = Label28 'Secuencia
                        End If
                            
                        Grid2.TextMatrix(i, q) = suma 'suma de CanPren y CanEsp
                    End If
                        
                    Exit For
                    
                Else
                        
                    'q = q + 1
                            
                End If
                    
            Next
            
        Else
                
            myFolio = Label23
            MyPrenda = Label25
                
            Grid2.TextMatrix(i, 0) = Label23  'No Folio

            For q = 2 To Grid2.Cols - 1

                If Trim(Grid2.TextMatrix(2, q)) = Label25 Then
                        
                    'Se llena la suma de CanPren y CanEsp
                    suma = mi_recordset("CanPren").value + mi_recordset("CanEsp").value
                        
                    If suma = 0 Then
                        Grid2.TextMatrix(i, q) = ""
                        Grid2.TextMatrix(i, q + RegTot) = ""
                    Else
                            
                        'Se llena la talla
                        If Label28 = "S/T" Then
                            Grid2.TextMatrix(i, q + RegTot) = ""
                        Else
                            Grid2.TextMatrix(i, q + RegTot) = Label28 'Talla
                        End If
                            
                        Grid2.TextMatrix(i, q) = suma 'suma de CanPren y CanEsp
                    End If
                        
                    Exit For
                    
                Else
                        
                    'q = q + 1
                            
                End If
                    
            Next
                
        End If
            
        mi_recordset.MoveNext
            
        If Label23 <> "" And Label25 <> "" Then
            If myFolio = Label23 Then
                    
            Else
                Grid2.Rows = Grid2.Rows + 1
                i = i + 1
            End If
        End If
            
    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Public Sub CargaConsumoXPersona()

    Dim i            As Integer, a As Integer, p As Integer

    Dim TotalConsumo As Double, ConsumoIndividual As Double
    
    Grid2.TextMatrix(1, 1) = "Consumo"
    Grid2.TextMatrix(2, 1) = "X"
    Grid2.TextMatrix(3, 1) = "Persona"
    
    For a = 4 To Grid2.Rows - 1
    
        TotalConsumo = 0

        For i = 2 To RegTot + 1
            
            If Grid2.TextMatrix(a, i) = "" Then
                TotalConsumo = TotalConsumo + 0
            Else
                ConsumoIndividual = Grid2.TextMatrix(a, i) * Grid2.TextMatrix(3, i + RegTot)
                TotalConsumo = TotalConsumo + ConsumoIndividual
            End If
            
            'i = i + 1
        Next
        
        Grid2.TextMatrix(a, 1) = TotalConsumo
        
    Next

End Sub

Public Sub CargaTallas()

    Dim i As Integer, a As Integer, p As Integer
    
    For a = 4 To Grid2.Rows - 1
        
        Set mi_recordset = New ADODB.Recordset
            
        'ist191009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT TallaSaco, TallaChal" & _
        '              ", TallaFal, TallaPant" & _
        '              ", TallaBlusa, TallaAbrigo, TallaCamisa" & _
        '              " FROM TPersonal" & _
        '              " WHERE NoPedido ='" & Text1.Text & "'" & _
        '              " AND NoFolio=" & Grid2.TextMatrix(a, 0) & ""
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta624 '" & Text1.Text & "'," & Grid2.TextMatrix(a, 0), mi_conexion, mi_recordset, False, False)
        
        If mi_recordset.RecordCount <> 0 Then
                    
            p = 2

            For i = 1 To RegTot
                
                If Grid2.TextMatrix(a, p) = "" Then
                    
                Else
                
                    If Trim(Grid2.TextMatrix(1, p)) = "Saco" Then
                   
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaSaco").value
                    
                    ElseIf Trim(Grid2.TextMatrix(1, p)) = "Pantalón" Then
                    
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaPant").value
                    
                    ElseIf Trim(Grid2.TextMatrix(1, p)) = "Falda" Then
                    
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaFal").value
                    
                    ElseIf Trim(Grid2.TextMatrix(1, p)) = "Chaleco" Then
                    
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaChal").value
                        
                    ElseIf Trim(Grid2.TextMatrix(1, p)) = "Blusa" Then
                        
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaBlusa").value
                    
                    ElseIf Trim(Grid2.TextMatrix(1, p)) = "Abrigo" Then
                        
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaAbrigo").value
                        
                    ElseIf Trim(Grid2.TextMatrix(1, p)) = "Camisa" Then
                    
                        Grid2.TextMatrix(a, p) = mi_recordset("TallaCamisa").value
                        
                    Else
                        Grid2.TextMatrix(a, p) = "Error"
                    End If
                    
                End If
                
                p = p + 1
            Next
            
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
    
    Next

End Sub

Public Sub CargaColorGrid()
    
    'Variable para obtener las filas y columnas
    Dim r       As Integer

    Dim c       As Integer

    Dim i       As Integer

    Dim Fila    As Integer

    Dim columna As Integer
        
    With Grid2
        ' ----------------------------------------------------------------------------'
        
        c = 2

        For i = 2 To RegTot + 1

            If .TextMatrix(1, c) = "Saco" Then
        
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HA68CF0         'Rosa Mexicano
                Next
                
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HA68CF0         'Rosa Mexicano
                Next
                        
            ElseIf .TextMatrix(1, c) = "Pantalón" Then

                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaPant
                    .CellBackColor = &H96C8D8   'Cafe subido
                Next
                
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &H96C8D8         'Cafe subido
                Next
            
            ElseIf .TextMatrix(1, c) = "Chaleco" Then

                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaChal
                    .CellBackColor = &HADABFE   'Rosa
                Next
                    
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HADABFE   'Rosa
                Next
                
            ElseIf .TextMatrix(1, c) = "Falda" Then

                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaFal
                    .CellBackColor = &HC4CECA   'Gris
                Next
            
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HC4CECA   'Gris
                Next
                
            ElseIf .TextMatrix(1, c) = "Blusa" Then

                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaBlusa
                    .CellBackColor = &HC5B4DB   'lila
                Next
            
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HC5B4DB   'lila
                Next
                
            ElseIf .TextMatrix(1, c) = "Abrigo" Then

                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaAbrigo
                    .CellBackColor = &HB8D8C2   'verde militar
                Next
                
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &HB8D8C2   'verde militar
                Next
            
            ElseIf .TextMatrix(1, c) = "Camisa" Then

                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c
                    'Pone el color a todos los que sean TallaJumper
                    .CellBackColor = &H8EB1FE       'melon
                Next
                
                For r = 0 To Grid2.Rows - 2
                    .ROW = r
                    .col = c + RegTot
                    'Pone el color a todos los que sean TallaSaco
                    .CellBackColor = &H8EB1FE       'melon
                Next
    
            End If
            
            c = c + 1
            'i = i + 1
        Next
        
        '---------------------------------------------------------------------------
        
        'Color a la columna 0
        c = 0

        For r = 0 To Grid2.Rows - 2
            .ROW = r
            .col = c
            'Pone el color a todos los Folios
            .CellBackColor = &H1EA489     '&H005563DD&      'Azul
        Next
        
        '---------------------------------------------------------------------------

        'Color a la columna 1
        c = 1

        For r = 0 To Grid2.Rows - 2
            .ROW = r
            .col = c
            'Pone el color a todos los Folios
            .CellBackColor = &HB49A78        '&H005563DD&      'Azul
        Next
        
        '---------------------------------------------------------------------------
        
    End With
    
End Sub

Public Sub ColoreaEncabezados()
    
    'Variable para obtener las filas y columnas
    Dim r As Integer

    Dim c As Integer

    'Dim i As Integer
        
    With Grid2
        
        'Color a la columna 0
        For c = 0 To Grid2.Cols - 1
            For r = 0 To 3
                .ROW = r
                .col = c
                'Pone el color a todos los Folios
                .CellBackColor = &H5563DD '&H195D3
            Next
        Next c
       
    End With
    
End Sub

Public Sub LimpiaFila()

    Dim p                  As Integer, m As Integer, n As Integer

    Dim ConsumoTotal       As Double, ConsumoRollo As Double

    Dim ConsumoActualRollo As Double

    Dim a                  As Integer, TotalSeleccionados As Integer
    
    m = (Grid2.Cols - 1) - (Rollos * 2)
    n = m + Rollos - 1

    For p = m To n
        
        If Grid2.TextMatrix(Grid2.ROW, p) = "*" Then
            
            Grid2.TextMatrix(Grid2.ROW, p) = ""
            ConsumoTotal = 0
            TotalSeleccionados = 0

            For a = 4 To Grid2.Rows - 2
                
                If Grid2.TextMatrix(a, p) = "*" Then
                    TotalSeleccionados = TotalSeleccionados + 1
                    ConsumoTotal = ConsumoTotal + Grid2.TextMatrix(a, 1)
                    
                    If ConsumoTotal = 0 Then
                        ConsumoTotal = 0
                    Else
                        ConsumoTotal = Format$(ConsumoTotal, "####.00")
                    End If
                
                    Grid2.TextMatrix(a, p + Rollos) = Grid2.TextMatrix(a, 1)
                        
                Else
                    TotalSeleccionados = TotalSeleccionados + 0
                    ConsumoTotal = ConsumoTotal + 0
                    
                    If ConsumoTotal = 0 Then
                        ConsumoTotal = 0
                    Else
                        ConsumoTotal = Format$(ConsumoTotal, "####.00")
                    End If
                
                    Grid2.TextMatrix(a, p + Rollos) = ""
                        
                End If
                
            Next
            
            ConsumoRollo = Grid2.TextMatrix(3, p)
            
            If ConsumoRollo <> 0 Then
            
                ConsumoRollo = Format$(ConsumoRollo, "####.00")
            
            End If
            
            If ConsumoTotal = 0 Then
                
                Grid2.TextMatrix(Grid2.Rows - 1, p + Rollos) = ConsumoTotal
                Grid2.TextMatrix(Grid2.Rows - 1, p) = TotalSeleccionados
                ConsumoActualRollo = 0
                Grid2.TextMatrix(3, p + Rollos) = ConsumoActualRollo

                If Grid2.TextMatrix(3, p + Rollos) <> 0 Then
                    Grid2.TextMatrix(3, p + Rollos) = Format$(Grid2.TextMatrix(3, p + Rollos), "####.00")
                End If

            Else
                Grid2.TextMatrix(Grid2.Rows - 1, p + Rollos) = ConsumoTotal
                Grid2.TextMatrix(Grid2.Rows - 1, p) = TotalSeleccionados
                ConsumoActualRollo = ConsumoRollo - ConsumoTotal
                ConsumoActualRollo = Format$(ConsumoActualRollo, "####.00")
                Grid2.TextMatrix(3, p + Rollos) = ConsumoActualRollo

                If Grid2.TextMatrix(3, p + Rollos) <> 0 Then
                    Grid2.TextMatrix(3, p + Rollos) = Format$(Grid2.TextMatrix(3, p + Rollos), "####.00")
                End If
            End If
            
        End If
    
    Next

End Sub

Public Sub CalculaConsumoXRollo()

    Dim ConsumoTotal       As Double, ConsumoRollo As Double

    Dim ConsumoActualRollo As Double

    Dim a                  As Integer, TotalSeleccionados As Integer
        
    ConsumoTotal = 0
    TotalSeleccionados = 0

    For a = 4 To Grid2.Rows - 1
        
        If Grid2.TextMatrix(a, Grid2.col) = "*" Then
            TotalSeleccionados = TotalSeleccionados + 1
            ConsumoTotal = ConsumoTotal + Grid2.TextMatrix(a, 1)
            
            If ConsumoTotal = 0 Then
                ConsumoTotal = 0
            Else
                ConsumoTotal = Format$(ConsumoTotal, "####.00")
            End If
        
            Grid2.TextMatrix(a, Grid2.col + Rollos) = Grid2.TextMatrix(a, 1)
                
        Else
            TotalSeleccionados = TotalSeleccionados + 0
            ConsumoTotal = ConsumoTotal + 0
            
            If ConsumoTotal = 0 Then
                ConsumoTotal = 0
            Else
                ConsumoTotal = Format$(ConsumoTotal, "####.00")
            End If
        
            Grid2.TextMatrix(a, Grid2.col + Rollos) = ""
                
        End If
        
    Next
    
    ConsumoRollo = Grid2.TextMatrix(3, Grid2.col)
    
    If ConsumoRollo <> 0 Then
    
        ConsumoRollo = Format$(ConsumoRollo, "####.00")
    
    End If
    
    If ConsumoTotal = 0 Then
        
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col + Rollos) = ConsumoTotal
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = TotalSeleccionados
        
        If ConsumoActualRollo <> 0 Then
            ConsumoActualRollo = Format$(ConsumoActualRollo, "####.00")
        Else
            ConsumoActualRollo = ConsumoRollo
        End If
        
        Grid2.TextMatrix(3, Grid2.col + Rollos) = ConsumoActualRollo

        If Grid2.TextMatrix(3, Grid2.col + Rollos) <> 0 Then
            Grid2.TextMatrix(3, Grid2.col + Rollos) = Format$(Grid2.TextMatrix(3, Grid2.col + Rollos), "####.00")
        End If

    Else
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col + Rollos) = ConsumoTotal
        Grid2.TextMatrix(Grid2.Rows - 1, Grid2.col) = TotalSeleccionados
        ConsumoActualRollo = ConsumoRollo - ConsumoTotal
        
        If ConsumoActualRollo <> 0 Then
            ConsumoActualRollo = Format$(ConsumoActualRollo, "####.00")
        Else
            ConsumoActualRollo = ConsumoRollo
        End If
        
        Grid2.TextMatrix(3, Grid2.col + Rollos) = ConsumoActualRollo

        If Grid2.TextMatrix(3, Grid2.col + Rollos) <> 0 Then
            Grid2.TextMatrix(3, Grid2.col + Rollos) = Format$(Grid2.TextMatrix(3, Grid2.col + Rollos), "####.00")
        End If
    End If

End Sub

'Public Sub LlenaComboTalla()
'    Const CB_FINDSTRINGEXACT = &H158
'    Dim s_valor As String
'    Dim lng_posicion As Long
'
'
'
'    For i = 2 To Grid2.Cols - 1
'
'        If Trim(Grid2.TextMatrix(2, i)) = "Saco" Then
'
'            s_valor = "TallaSaco"
'            s_valorencontrado = SendMessage(CbTalla.hwnd, CB_FINDSTRINGEXACT, -1, ByVal s_valor)
'            CbTalla.Text = CbTalla.List(s_valorencontrado)
'
'            CbTalla.AddItem s_valor
'
'        ElseIf Trim(Grid2.TextMatrix(2, i)) = "Pantalón" Then
'
'            s_valor = "TallaPant"
'            s_valorencontrado = SendMessage(CbTalla.hwnd, CB_FINDSTRINGEXACT, -1, ByVal s_valor)
'            CbTalla.Text = CbTalla.List(s_valorencontrado)
'
'            CbTalla.AddItem s_valor
'
'
'        End If
'
'        i = i + 1
'
'    Next
'End Sub

Private Sub Grid2_SelChange()

    If Cambio = 0 Then
        Cambio = 1
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
      
    Else
        KeyAscii = 0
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
