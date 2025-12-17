VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form RUTAESTANDAR 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Asignación de Ruta Estandar"
   ClientHeight    =   8490
   ClientLeft      =   165
   ClientTop       =   555
   ClientWidth     =   12090
   BeginProperty Font 
      Name            =   "MS Serif"
      Size            =   6.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "rutaestandar.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   12090
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdAplicarPrograma 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Aplicar Programa al Pedido"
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
      Left            =   5700
      MousePointer    =   99  'Custom
      Picture         =   "rutaestandar.frx":9F8A
      Style           =   1  'Graphical
      TabIndex        =   52
      Top             =   900
      Width           =   2070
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
      Left            =   3960
      MaxLength       =   5
      TabIndex        =   51
      Top             =   1080
      Width           =   1455
   End
   Begin VB.TextBox Text3 
      BackColor       =   &H00C0C0C0&
      Height          =   255
      Left            =   7800
      TabIndex        =   21
      Top             =   60
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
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
      Left            =   11040
      MouseIcon       =   "rutaestandar.frx":AC54
      MousePointer    =   99  'Custom
      Picture         =   "rutaestandar.frx":AF5E
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Salir de la Ventana"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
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
      Left            =   9960
      MouseIcon       =   "rutaestandar.frx":B268
      MousePointer    =   99  'Custom
      Picture         =   "rutaestandar.frx":B572
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Modificar el Registro"
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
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
      Left            =   8880
      MouseIcon       =   "rutaestandar.frx":B9C7
      MousePointer    =   99  'Custom
      Picture         =   "rutaestandar.frx":BCD1
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Buscar un Registro"
      Top             =   360
      Width           =   855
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
      Left            =   3960
      TabIndex        =   1
      Top             =   360
      Width           =   4815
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
      Height          =   285
      Left            =   2280
      TabIndex        =   0
      Top             =   360
      Width           =   1455
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6255
      Left            =   0
      TabIndex        =   5
      Top             =   1560
      Width           =   11955
      _ExtentX        =   21087
      _ExtentY        =   11033
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "rutaestandar.frx":C214
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "List1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "CboStatus"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "txt_FechaRecibo"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Text8"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "FProceso"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).ControlCount=   10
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
         Left            =   3600
         TabIndex        =   41
         Top             =   1200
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
            Picture         =   "rutaestandar.frx":C230
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   44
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
               TabIndex        =   45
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
            Picture         =   "rutaestandar.frx":DFC2
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   42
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
               TabIndex        =   43
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "rutaestandar.frx":FD54
            TabIndex        =   46
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "rutaestandar.frx":FDC0
            TabIndex        =   47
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
         Left            =   240
         TabIndex        =   37
         Top             =   3000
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
         Left            =   240
         TabIndex        =   36
         Top             =   3360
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
         Left            =   240
         TabIndex        =   35
         Top             =   2640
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
         Left            =   240
         TabIndex        =   34
         Top             =   4080
         Width           =   855
      End
      Begin VB.ListBox List1 
         Appearance      =   0  'Flat
         BackColor       =   &H00C0C0C0&
         ForeColor       =   &H00000000&
         Height          =   1680
         Left            =   4200
         TabIndex        =   33
         Top             =   3240
         Visible         =   0   'False
         Width           =   1815
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3735
         Left            =   8520
         TabIndex        =   6
         Top             =   2640
         Visible         =   0   'False
         Width           =   3315
         Begin VB.Label Label23 
            Caption         =   "Label23"
            Height          =   255
            Left            =   360
            TabIndex        =   49
            Top             =   2400
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   32
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   31
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   30
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   29
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   28
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   27
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   26
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   25
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   24
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1200
            TabIndex        =   18
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1200
            TabIndex        =   17
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   16
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   15
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   14
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   13
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   12
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1200
            TabIndex        =   11
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   10
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   9
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   8
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   360
            TabIndex        =   7
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1440
         TabIndex        =   38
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
         Height          =   6255
         Left            =   0
         TabIndex        =   39
         Top             =   0
         Width           =   11955
         _ExtentX        =   21087
         _ExtentY        =   11033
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
         Redraw          =   -1  'True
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
         MouseIcon       =   "rutaestandar.frx":FE26
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6255
         Left            =   0
         Picture         =   "rutaestandar.frx":FF88
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11955
      End
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   9000
      Picture         =   "rutaestandar.frx":2B4A2
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   23
      Top             =   480
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   9960
      Picture         =   "rutaestandar.frx":2B9E5
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   22
      Top             =   480
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "rutaestandar.frx":2BCEF
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   40
      Top             =   8220
      Width           =   12090
      _ExtentX        =   21325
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
            Object.Width           =   15663
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:52 p.m."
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
   Begin VB.Label Label26 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Sin nada"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   75
      TabIndex        =   54
      Top             =   720
      Visible         =   0   'False
      Width           =   3645
   End
   Begin VB.Label Label25 
      BackStyle       =   0  'Transparent
      Caption         =   "Agente: "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   3960
      TabIndex        =   53
      Top             =   660
      Width           =   4635
   End
   Begin VB.Label Label24 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Programa:"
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
      Left            =   2880
      TabIndex        =   50
      Top             =   1140
      Width           =   1005
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   9480
      TabIndex        =   48
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Image Image7 
      Height          =   735
      Left            =   0
      Picture         =   "rutaestandar.frx":2BF23
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1575
   End
   Begin VB.Label Label1 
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
      Left            =   2280
      TabIndex        =   20
      Top             =   120
      Width           =   1470
   End
   Begin VB.Label Label3 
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
      Left            =   3960
      TabIndex        =   19
      Top             =   120
      Width           =   1335
   End
End
Attribute VB_Name = "RUTAESTANDAR"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA RUTA ESTANDAR ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la asignacion de la ruta estandar de un pedido
'             Seleccionando al Cliente, los modelos, telas y costos adicionales
'             que este contenga.
'
'Observaciones: La información capturada se almacena en las tablas TPedidos y TPedXMod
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

Private LastRow        As Long             ' La última fila en que se editó en el grid2

Private LastCol        As Long             ' La última columna en que se editó en el grid2

Dim NoPedido           As String

Dim nohay              As Integer, nohay1 As Integer

Dim RegTot             As Double

Private FechaEscogida  As String

Private Sub cmdAplicarPrograma_Click()

    Dim i              As Integer

    Dim r              As Integer, c As Integer

    'Dim vValorRuta As Integer
    Dim vValorPrograma As String
    
    If Len(Trim(Text2.Text)) > 0 Then
    
        'vValorRuta = Trim(Text2.Text)
        vValorPrograma = Trim(Text2.Text)
    
        If Text1.Text <> "" Then
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta632 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
    
            Grid2.Rows = mi_recordset.RecordCount + 2
    
            i = 2

            While Not mi_recordset.EOF

                'Grid2.TextMatrix(i, 9) = vValorRuta  'Cve Ruta
                Grid2.TextMatrix(i, 10) = vValorPrograma  'Programa
    
                If i Mod 2 <> 0 Then
                    'Dim r As Integer, c As Integer
    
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
    
        ElseIf Text1.Text = "" And CboCliente <> "" Then
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta633 " & Text3, mi_conexion, mi_recordset, False, False)
    
            Grid2.Rows = mi_recordset.RecordCount + 2
    
            i = 2

            While Not mi_recordset.EOF

                'Grid2.TextMatrix(i, 9) = vValorRuta  'Cve Ruta
                Grid2.TextMatrix(i, 10) = vValorPrograma  'Programa
    
                If i Mod 2 <> 0 Then
                    'Dim r As Integer, c As Integer
    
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
    
        End If
    
    Else
    
        MsgBox "Ingresa un valor", Box_Exclamacion, "Validaciòn de captura"
        Text2.SetFocus
    
    End If
    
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
    Me.Caption = "Asignación de Ruta y Programa X Pedido"
    LlenaCboCliente
    
    'Grid2.Enabled = True
    'Grid2.Visible = True
    Grid2.Enabled = False
    Grid2.Visible = False
    CboCliente = ""
    Text1.Text = ""
    Grid4.Enabled = False
    Grid4.Visible = False
    Text1.MaxLength = 15
    Text5.MaxLength = 4
    Text8.MaxLength = 4
    'Text2.MaxLength = 3
    txt_FechaRecibo.MaxLength = 10
    cmdModificar.Enabled = False
    Label24.Visible = False
    Label25.Visible = False
    Text2.Visible = False
    cmdAplicarPrograma.Visible = False
    
    With CboStatus
        .AddItem "C"
        .AddItem "P"
        .AddItem "F"
    End With
    
    OcultarControles    'Instrucción de Procedimiento
    'CabeceraGrid4       'Instrucción de Procedimiento
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set RUTAESTANDAR = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 15                   ' Número de columnas, contando la cabecera
        .Rows = 3                   ' Número de filas, contando la cabecera
        
        .TextMatrix(0, 0) = "DATOS GENERALES"     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "DATOS GENERALES"
        .TextMatrix(0, 3) = "DATOS GENERALES"
        .TextMatrix(0, 4) = "DATOS GENERALES"
        .TextMatrix(0, 5) = "TELA"
        .TextMatrix(0, 6) = "TELA"
        .TextMatrix(0, 7) = "TELA"
        .TextMatrix(0, 8) = "TELA"
        .TextMatrix(0, 9) = " "
        .TextMatrix(0, 10) = " "
        .TextMatrix(0, 11) = "PRENDAS"
        .TextMatrix(0, 12) = "PRENDAS"
        .TextMatrix(0, 13) = "ENTREGA"
        .TextMatrix(0, 14) = " "
        
        .ColWidth(0) = 2000          ' El ancho de la columna 0
        .ColWidth(1) = 0
        .ColWidth(2) = 700
        .ColWidth(3) = 1100
        .ColWidth(4) = 800
        .ColWidth(5) = 800
        .ColWidth(6) = 2400
        .ColWidth(7) = 1250
        .ColWidth(8) = 400
        .ColWidth(9) = 550
        .ColWidth(10) = 1050
        .ColWidth(11) = 900
        .ColWidth(12) = 1000
        .ColWidth(13) = 1250
        .ColWidth(14) = 2500
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextMatrix(1, 0) = "NoPedido"    ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 1) = "Consec"
        .TextMatrix(1, 2) = "Coord"
        .TextMatrix(1, 3) = Space(3) & "Prenda"
        .TextMatrix(1, 4) = "Modelo"
        .TextMatrix(1, 5) = "Clave"
        .TextMatrix(1, 6) = Space(9) & "Color"
        .TextMatrix(1, 7) = "Fec. Recibo"
        .TextMatrix(1, 8) = "St."
        .TextMatrix(1, 9) = "Ruta"
        .TextMatrix(1, 10) = "Programa"
        .TextMatrix(1, 11) = "Confec."
        .TextMatrix(1, 12) = "Consumo"
        .TextMatrix(1, 13) = "Pedido"
        .TextMatrix(1, 14) = "Observaciones"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        '.ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignLeftCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .ColAlignment(9) = flexAlignCenterCenter
        .ColAlignment(10) = flexAlignCenterCenter
        .ColAlignment(11) = flexAlignCenterCenter
        .ColAlignment(12) = flexAlignCenterCenter
        .ColAlignment(13) = flexAlignCenterCenter
        .ColAlignment(14) = flexAlignLeftCenter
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
        
        .TextMatrix(0, 0) = "DATOS GENERALES"     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "DATOS GENERALES"
        .TextMatrix(0, 2) = "TELA"
        .TextMatrix(0, 3) = "TELA"
        .TextMatrix(0, 4) = " "
        .TextMatrix(0, 5) = " "
        
        .ColWidth(0) = 800          ' El ancho de la columna 0
        .ColWidth(1) = 0
        .ColWidth(2) = 1050
        .ColWidth(3) = 540
        .ColWidth(4) = 800
        .ColWidth(5) = 800
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextMatrix(1, 0) = "NoPedido"    ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 1) = "Consec"
        .TextMatrix(1, 2) = "FechaRecibo"
        .TextMatrix(1, 3) = "Status"
        .TextMatrix(1, 4) = "Cve. Ruta"
        .TextMatrix(1, 5) = "Programa"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        '.ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .Redraw = True
        
    End With

End Sub

Private Sub Grid2_DblClick()
    
    If Grid2.col = 7 Then
        MSFlexGridEdit Grid2, txt_FechaRecibo, 32 ' Simula un espacio.
    ElseIf Grid2.col = 8 Then
        MSFlexGridEdit Grid2, CboStatus, 32 ' Simula un espacio.
    ElseIf Grid2.col = 9 Then
        MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
    ElseIf Grid2.col = 10 Then
        MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    If Grid2.col = 7 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, txt_FechaRecibo, KeyAscii
        End If

    ElseIf Grid2.col = 8 Then
        
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        ElseIf KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
            MSFlexGridEdit Grid2, CboStatus, KeyAscii
        End If

    ElseIf Grid2.col = 9 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text5, KeyAscii
        End If

    ElseIf Grid2.col = 10 Then

        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text8, KeyAscii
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

Private Sub CboCliente_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta625 '" & CboCliente.Text & "'", mi_conexion, mi_recordset, False, False)
        
    If mi_recordset.BOF = True Then
        MsgBox "El cliente que selecciono no existe, selecciona uno del combo", vbCritical, "Error de selección"
        mi_recordset.Close
        Set mi_recordset = Nothing
        Text3.Text = ""
        CboCliente.SetFocus
    Else
        Text3 = mi_recordset("NumCliente").value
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
            Text3 = mi_recordset("NumCliente").value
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

    'Procedimiento que llena el combo con los clientes de la bd
    With CboCliente
        .Clear
        'Crear Recordset
        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenForwardOnly
        '            .LockType = adLockReadOnly
        '            .Source = "SELECT NomCliente" & _
        '                    " FROM TClientes" & _
        '                    " Order By NomCliente"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta627", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            CboCliente.AddItem mi_recordset("NomCliente").value
            mi_recordset.MoveNext

        Wend
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
    End With

End Sub

'Private Sub Grid2_Scroll()
'    ' Comprobar si la columna en la que está el control está visible
'    ' si es así, ocultar los controles
'    '
'    If Grid2.ColIsVisible(LastCol) = False Then
'        OcultarControles    'Instrucción de Procedimiento
'        Exit Sub
'    End If
'    If Grid2.RowIsVisible(LastRow) = False Then
'        OcultarControles    'Instrucción de Procedimiento
'        Exit Sub
'    End If
'    ' Comprobar si estaba visible antes de ocultarlo
'    ' y posicionarlo en la misma celda
'    If ControlVisible Then
'        'MostrarCelda    'Instrucción de Procedimiento
'    End If
'End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text8.Visible = False
    Text5.Visible = False
    txt_FechaRecibo.Visible = False
    CboStatus.Visible = False
End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid

            If Grid2.col = 7 Then
                Edt.SelStart = 1000
            Else
                Edt.SelStart = 1000
            End If

            ' Otro carácter reemplaza el texto actual.
        Case Else
        
            If Grid2.col = 7 Then
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                    List1.Visible = False
                Else
                    KeyAscii = 0

                    Exit Sub

                    List1.Visible = False
                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 8 Then

                If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Or KeyAscii = 67 Or KeyAscii = 70 Or KeyAscii = 80 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                    List1.Visible = False
                Else
                    KeyAscii = 0
                    List1.Visible = False

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 9 Then

                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                    List1.Visible = False
                Else
                    KeyAscii = 0
                    List1.Visible = False

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 10 Then

                'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                If KeyAscii <> 39 Then
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                    List1.Visible = False
                Else
                    KeyAscii = 0
                    List1.Visible = False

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

    If Grid2.col = 8 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    ElseIf Grid2.col = 7 Then
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        
    ElseIf Grid2.col = 9 Then
        'mueve el calendario debajo del text_fecharecibo
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
        List1.Left = Text5.Left - 550
        List1.Top = Text5.Top + 200
    Else
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
      
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Grid2_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Text5.Visible = True Then
        List1.Visible = False
    End If

End Sub

'Private Sub Text2_KeyPress(KeyAscii As Integer)
'
'    If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then 'admite solo números, Back Space
'        KeyAscii = Asc(Chr(KeyAscii))
'    Else
'        KeyAscii = 0
'    End If
'
'End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        If KeyAscii <> 39 Then
            'CONVERTIR A MAYUSCULAS
            KeyAscii = Asc(UCase(Chr(KeyAscii)))
        Else
            KeyAscii = 0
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

Sub Text8_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text8, KeyCode, Shift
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

Private Sub Text5_KeyPress(KeyAscii As Integer)

    ' Elimina los retornos para quitar los pitidos.
    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text5_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, Text5, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text5, KeyCode, Shift
    End If

End Sub

Private Sub Text5_Validate(KeepFocus As Boolean)
    nohay1 = 0

    If Text5 <> "" Then
        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        With mi_recordset
        '           .ActiveConnection = mi_conexion
        '           .CursorLocation = adUseClient
        '           .CursorType = adOpenForwardOnly
        '           .LockType = adLockReadOnly
        '           .Source = "SELECT P.DesProceso" & _
        '           " FROM TRutaProd AS R, TProcesos AS P" & _
        '           " WHERE R.CveProceso=P.CveProceso" & _
        '           " AND R.CveRuta=" & Text5.Text & ""
        '           .Open Options:=adCmdText
        '
        '           If .RecordCount > 0 Then
        '
        '           Else
        '                MsgBox "Debes ingresar una clave de ruta valida", vbCritical, "Uniformes Altima"
        '                Text5.SetFocus
        '                nohay1 = 1
        '                If Text5.Visible = True Then
        '                    KeepFocus = True
        '                End If
        '           End If
        '
        '        End With
        
        Call usersesion.Consulta("Execute Consulta628 " & Text5.Text, mi_conexion, mi_recordset, False, False)
        
        If mi_recordset.RecordCount > 0 Then
                
        Else
            MsgBox "Debes ingresar una clave de ruta valida", vbCritical, "Uniformes Altima"
            Text5.SetFocus
            nohay1 = 1

            If Text5.Visible = True Then
                KeepFocus = True
            End If
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
    End If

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
            List1.Visible = False

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            MSFlexGrid.SetFocus
            List1.Visible = False
    
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            List1.Visible = False

        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            List1.Visible = False
    
        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            List1.Visible = False

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            List1.Visible = False
      
    End Select

End Sub

Sub grid2_GotFocus()

    If Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    ElseIf txt_FechaRecibo.Visible = True Then
        Grid2 = txt_FechaRecibo
        txt_FechaRecibo.Visible = False
    ElseIf CboStatus.Visible = True Then
        Grid2 = CboStatus
        CboStatus.Visible = False
    Else

        If Text5.Visible = False Then

            Exit Sub

        ElseIf Text8.Visible = False Then

            Exit Sub

        ElseIf txt_FechaRecibo.Visible = False Then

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
    ElseIf txt_FechaRecibo.Visible = True Then
        Grid2 = txt_FechaRecibo
        txt_FechaRecibo.Visible = False
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    Else

        If Text5.Visible = False Then

            Exit Sub

        ElseIf CboStatus.Visible = False Then

            Exit Sub

        ElseIf txt_FechaRecibo.Visible = False Then

            Exit Sub

        ElseIf Text8.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub cmdBuscar_Click()

    'Dim Filas As Double
    If Text1.Text = "" And CboCliente = "" Then
        MsgBox "Seleccione un No de Pedido ó " & vbCrLf & "un Cliente para realizar la busqueda.", vbCritical, "Uniformes Altima"
        Text1.SetFocus
    Else

        If Text1.Text <> "" Then
    
            NoPedido = Text1.Text
            'Consulta para traer los datos de acuerdo al No de Pedido
            Set mi_recordset = New ADODB.Recordset
    
            'ist191009
            '            With mi_recordset
            '                  .ActiveConnection = mi_conexion
            '                  .CursorLocation = adUseClient
            '                  .CursorType = adOpenForwardOnly
            '                  .LockType = adLockReadOnly
            '                  .Source = "SELECT P.NoPedido, P.NumCliente, C.NomCliente" & _
            '                  " FROM TPedidos AS P, TClientes AS C" & _
            '                  " WHERE P.NumCliente=C.NumCliente" & _
            '                  " AND P.NoPedido='" & Text1.Text & "'"
            '                  .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Consulta629 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)

            'Si no hay datos
            If mi_recordset.BOF Then
                MsgBox "El Pedido No: " & NoPedido & " que busca no existe o ha cambiado su status", vbCritical, "Error al buscar el Pedido"
                Text1.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else

                If cmdBuscar.Caption <> "Cancelar" Then
                    'Si hay datos
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El Expediente ya esta cerrado
                    Text1.Locked = True
                    CboCliente.Locked = True
                    cmdCerrar.Enabled = True
                    cmdModificar.Enabled = True
                    
                    'Se llena el cliente
                    Text3.Text = mi_recordset("NumCliente").value
                    CboCliente.Text = mi_recordset("NomCliente").value
                    Label25.Caption = "Agente: " & mi_recordset("NombreAgente").value
                    
                    CabeceraGrid
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
    
                    CargaGridPedido
                    
                    'Mostrando Controles de Aplicar Programa
                    Label24.Visible = True
                    Label25.Visible = True
                    Text2.Visible = True
                    cmdAplicarPrograma.Visible = True
                    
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
                    CboCliente.Text = ""
                    LlenaCboCliente
                    Text1.Locked = False
                    CboCliente.Locked = False
                    OcultarControles
                    cmdCerrar.Enabled = True
                    cmdModificar.Enabled = False
                    Text1.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    Label24.Visible = False
                    Label25.Visible = False
                    Text2.Text = ""
                    Text2.Visible = False
                    cmdAplicarPrograma.Visible = False
                    
                End If
                                    
            End If
    
        ElseIf Text1.Text = "" And CboCliente <> "" Then
    
            NoPedido = Text1.Text
            'Consulta para traer los datos de acuerdo al No de Pedido
            Set mi_recordset = New ADODB.Recordset
    
            'ist191009
            '            With mi_recordset
            '                  .ActiveConnection = mi_conexion
            '                  .CursorLocation = adUseClient
            '                  .CursorType = adOpenForwardOnly
            '                  .LockType = adLockReadOnly
            '                  .Source = "SELECT NoPedido" & _
            '                  " FROM TPedidos" & _
            '                  " WHERE NumCliente=" & Text3.Text & ""
            '                  .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Consulta631 " & Text3.Text, mi_conexion, mi_recordset, False, False)

            'Si no hay datos
            If mi_recordset.BOF Then
                MsgBox "El Cliente: " & CboCliente.Text & " que busca no tiene ningún pedido relacionado o su status del pedido cambio", vbCritical, "Uniformes Altima"
                CboCliente.SetFocus
                mi_recordset.Close
                Set mi_recordset = Nothing
            Else

                If cmdBuscar.Caption <> "Cancelar" Then
                    'Si hay datos
                    'Se cambia de nombre este botón y la imagen
                    cmdBuscar.Caption = "Cancelar"
                    cmdBuscar.Picture = Picture3.Picture
                    cmdBuscar.ToolTipText = "Cancelar"
                    'El Expediente ya esta cerrado
                    Text1.Locked = True
                    CboCliente.Locked = True
                    cmdModificar.Enabled = True
                    cmdCerrar.Enabled = False
                    CabeceraGrid
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
    
                    CargaGridCliente
                    
                    'Mostrando Controles de Aplicar Programa
                    Label24.Visible = True
                    Label25.Visible = True
                    Text2.Visible = True
                    cmdAplicarPrograma.Visible = True
                    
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
                    CboCliente.Text = ""
                    LlenaCboCliente
                    Text1.Locked = False
                    CboCliente.Locked = False
                    OcultarControles
                    cmdCerrar.Enabled = True
                    cmdModificar.Enabled = False
                    Text1.SetFocus
                    Grid2.Clear
                    Grid2.Enabled = False
                    Grid2.Visible = False
                    Label24.Visible = False
                    Label25.Visible = False
                    Text2.Text = ""
                    Text2.Visible = False
                    cmdAplicarPrograma.Visible = False
                    
                End If
            End If
        End If
    End If

End Sub

Public Sub CargaGridPedido()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT P.NoPedido, PM.Consec" & _
    '            ", PM.Coord, PM.Modelo, PM.CveTela" & _
    '            ", T.ColorVentas, PRENDA.TipoPrenda, PM.FecRecTela, PM.StatusTela" & _
    '            ", PM.PrendasTotales, PM.ConsumoTotalTela, PM.CveRuta, PM.Observaciones" & _
    '            ", PM.Programa, P.FechaEntrega" & _
    '            " FROM TPedidos AS P, TPedXMod AS PM, TPrendas AS PRENDA, TTelas AS T" & _
    '            " WHERE P.NoPedido=PM.NoPedido" & _
    '            " AND PM.Modelo=PRENDA.NoPrenda" & _
    '            " AND PM.CveTela=T.CveTela" & _
    '            " AND P.NoPedido='" & Text1 & "'" & _
    '            " ORDER BY P.NoPedido, PM.Consec"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta632 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "NoPedido"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Consec"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Coord"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "TipoPrenda"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "FecRecTela"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "StatusTela"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "CveRuta"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "PrendasTotales"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "ConsumoTotalTela"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "FechaEntrega"
    Set Label23.DataSource = mi_recordset
    Label23.DataField = "Observaciones"
    
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'NoPedido
        Grid2.TextMatrix(i, 1) = Label4  'Consec
        Grid2.TextMatrix(i, 2) = Label5  'Coord
        Grid2.TextMatrix(i, 3) = Label14  'Prenda
        Grid2.TextMatrix(i, 4) = Label15  'Modelo
        Grid2.TextMatrix(i, 5) = Label16  'Clave
        Grid2.TextMatrix(i, 6) = Label17  'Color
        Grid2.TextMatrix(i, 7) = Label18  'FechaRecibo
        Grid2.TextMatrix(i, 8) = Label19  'Status
        Grid2.TextMatrix(i, 9) = Label21  'Cve Ruta
        Grid2.TextMatrix(i, 10) = Label22  'Programa
        Grid2.TextMatrix(i, 11) = Label33  'Prendas a Confeccionar
        Grid2.TextMatrix(i, 12) = Label42  'Prendas Totales
        Grid2.TextMatrix(i, 13) = Label20  'FechaEntrega
        Grid2.TextMatrix(i, 14) = Label23  'Observaciones
        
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

Public Sub CargaGridCliente()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT P.NoPedido, PM.Consec" & _
    '            ", PM.Coord, PM.Modelo, PM.CveTela" & _
    '            ", T.ColorVentas, PRENDA.TipoPrenda, PM.FecRecTela, PM.StatusTela" & _
    '            ", PM.PrendasTotales, PM.ConsumoTotalTela, PM.CveRuta, PM.Observaciones" & _
    '            ", PM.Programa, P.FechaEntrega" & _
    '            " FROM TPedidos AS P, TPedXMod AS PM, TPrendas AS PRENDA, TTelas AS T" & _
    '            " WHERE P.NoPedido=PM.NoPedido" & _
    '            " AND PM.Modelo=PRENDA.NoPrenda" & _
    '            " AND PM.CveTela=T.CveTela" & _
    '            " AND P.NumCliente=" & Text3 & "" & _
    '            " ORDER BY P.NoPedido, PM.Consec"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta633 " & Text3, mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "NoPedido"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "Consec"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Coord"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "TipoPrenda"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Modelo"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "CveTela"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "ColorVentas"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "FecRecTela"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "StatusTela"
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "CveRuta"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "Programa"
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "PrendasTotales"
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "ConsumoTotalTela"
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "FechaEntrega"
    Set Label23.DataSource = mi_recordset
    Label23.DataField = "Observaciones"
    
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'NoPedido
        Grid2.TextMatrix(i, 1) = Label4  'Consec
        Grid2.TextMatrix(i, 2) = Label5  'Coord
        Grid2.TextMatrix(i, 3) = Label14  'Prenda
        Grid2.TextMatrix(i, 4) = Label15  'Modelo
        Grid2.TextMatrix(i, 5) = Label16  'Clave
        Grid2.TextMatrix(i, 6) = Label17  'Color
        Grid2.TextMatrix(i, 7) = Label18  'FechaRecibo
        Grid2.TextMatrix(i, 8) = Label19  'Status
        Grid2.TextMatrix(i, 9) = Label21  'Cve Ruta
        Grid2.TextMatrix(i, 10) = Label22  'Programa
        Grid2.TextMatrix(i, 11) = Label33  'Prendas a Confeccionar
        Grid2.TextMatrix(i, 12) = Label42  'Prendas Totales
        Grid2.TextMatrix(i, 13) = Label20  'FechaEntrega
        Grid2.TextMatrix(i, 14) = Label23  'FechaEntrega
        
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
    
    If Text1.Text <> "" Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist191009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT NoPedido, StatusPedido" & _
        '              " FROM TPedidos" & _
        '              " WHERE NoPedido='" & Text1.Text & "'"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta634 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
        Set Label8.DataSource = mi_recordset
        Label8.DataField = "StatusPedido"
        
        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "El Pedido No: " & Text1 & " que quiere modificar no existe o ha cambiado su Status", vbCritical, "Error al Modificar el Pedido"
            'Text1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            'CabeceraGrid4

            mi_recordset.Close
            Set mi_recordset = Nothing

            If txt_FechaRecibo.Visible = True Then
                If txt_FechaRecibo.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = txt_FechaRecibo.Text
                End If

            ElseIf CboStatus.Visible = True Then

                If CboStatus.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "F"
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = CboStatus.Text
                End If

            ElseIf Text8.Visible = True Then

                If Text8.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                End If

            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 1
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                End If

            End If

            'Entrar al procedimiento
            OcultarControles

            Dim i As Integer

            '            'Procedimiento para que la fila del & _
            '            grid2 este llenada correctamente
            '            For i = 1 To Grid2.Rows - 1
            '                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
            '                    If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
            '                        If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            '                            Exit Sub
            '                        Else
            '                            Eliminafilas (i)
            '                            LastRow = Grid2.Rows - 1
            '                            LastCol = 1
            '                            Grid2.Col = LastCol
            '                            Grid2.Row = LastRow
            '                            Grid2.RowSel = LastRow
            '                            Grid2.ColSel = LastCol
            '                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation
            '                            Exit Sub
            '                        End If
            '                    End If
            '                End If
            '            Next i

            'Entra al procedimiento
            'llenaGridPedido4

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

                If Grid2.TextMatrix(i, 7) = "" Then
                    Grid2.TextMatrix(i, 7) = "."
                ElseIf Not IsDate(Grid2.TextMatrix(i, 7)) Then
                    Grid2.TextMatrix(i, 7) = "."
                End If

                If Grid2.TextMatrix(i, 8) = "" Then
                    Grid2.TextMatrix(i, 8) = "F"
                ElseIf Grid2.TextMatrix(i, 8) = "F" Or Grid2.TextMatrix(i, 8) = "P" Or Grid2.TextMatrix(i, 8) = "C" Then

                Else
                    Grid2.TextMatrix(i, 8) = "F"
                End If

                If Grid2.TextMatrix(i, 9) = "" Then
                    Grid2.TextMatrix(i, 9) = 1
                ElseIf Not IsNumeric(Grid2.TextMatrix(i, 9)) Then
                    Grid2.TextMatrix(i, 9) = 1
                End If

                If Grid2.TextMatrix(i, 10) = "" Then
                    Grid2.TextMatrix(i, 10) = "."
                End If
                    
                If Label8 = "P" Then
                    
                    'Comando que actualiza un registro
                    'On Error Resume Next
                    'ist191009
                    '                        Query = "UPDATE TPedXMod" & _
                    '                        " SET FecRecTela='" & Grid2.TextMatrix(i, 7) & "'" & _
                    '                        ", StatusTela='" & Grid2.TextMatrix(i, 8) & "'" & _
                    '                        " WHERE NoPedido ='" & Grid2.TextMatrix(i, 0) & "'" & _
                    '                        " AND Consec=" & Grid2.TextMatrix(i, 1) & ""
                        
                    Query = "Execute Actualizar135 "
                    Query = Query & "'" & Grid2.TextMatrix(i, 0) & "',"
                    Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                    Query = Query & "'" & Format(Grid2.TextMatrix(i, 7), "dd/mm/yyyy") & "',"
                    Query = Query & "'" & Grid2.TextMatrix(i, 8) & "'"
                        
                Else
                    
                    'Comando que actualiza un registro
                    'On Error Resume Next
                    'ist191009
                    '                        Query = "UPDATE TPedXMod" & _
                    '                        " SET FecRecTela='" & Grid2.TextMatrix(i, 7) & "'" & _
                    '                        ", StatusTela='" & Grid2.TextMatrix(i, 8) & "'" & _
                    '                        ", CveRuta=" & Grid2.TextMatrix(i, 9) & "" & _
                    '                        ", Programa='" & Grid2.TextMatrix(i, 10) & "'" & _
                    '                        " WHERE NoPedido ='" & Grid2.TextMatrix(i, 0) & "'" & _
                    '                        " AND Consec=" & Grid2.TextMatrix(i, 1) & ""
                        
                    Query = "Execute Actualizar136 "
                    Query = Query & "'" & Grid2.TextMatrix(i, 0) & "',"
                    Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                    Query = Query & "'" & Format(Grid2.TextMatrix(i, 7), "dd/mm/yyyy") & "',"
                    Query = Query & "'" & Grid2.TextMatrix(i, 8) & "',"
                    Query = Query & "" & Grid2.TextMatrix(i, 9) & ","
                    Query = Query & "'" & Grid2.TextMatrix(i, 10) & "'"
                    
                End If

                Set mi_comando = New ADODB.Command
                '                    With mi_comando
                '                        .ActiveConnection = mi_conexion
                '                        .CommandText = Query
                '                        .CommandType = adCmdText
                '                    End With
                '                    mi_comando.Execute registro
                    
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)

                Set mi_comando = Nothing
                'End If
            Next i

            'Oculta la pantalla de proceso
            FProceso.Visible = False

            If registro > 0 Then
                Grid4.Clear

                If Label8 = "P" Then
                    MsgBox "Los registros Fecha Rec. Tela y Status Tela han sido modificados", vbInformation + vbOKOnly, "Uniformes Altima"
                Else
                
                    MsgBox "Los registros han sido modificados", vbInformation + vbOKOnly, "Uniformes Altima"
                
                End If

                '                cmdBuscar.Caption = "&Buscar"
                '                cmdBuscar.Picture = Picture2.Picture
                '                cmdBuscar.ToolTipText = "Buscar un Registro"
                '                Text1.Text = ""
                '                'Text2.Text = ""
                '                Text5.Text = ""
                '                txt_FechaRecibo.Text = ""
                '                CboCliente = ""
                '                LlenaCboCliente
                '                CboCliente.Enabled = True
                '                Text1.Enabled = True
                '                Grid2.Clear
                '                Grid2.Enabled = False
                '                Grid2.Visible = False
                '                cmdModificar.Enabled = False
                '                cmdCerrar.Enabled = True
                '                Text1.SetFocus
            End If
        End If
    
    ElseIf Text1.Text = "" And CboCliente <> "" Then

        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist191009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              '.Source = "SELECT NoPedido" & _
        '              " FROM TPedidos" & _
        '              " WHERE NumCliente=" & Text3.Text & "" & _
        '              " AND StatusPedido<>'P'"
        '              .Source = "SELECT NoPedido" & _
        '              " From TPedidos" & _
        '              " Where NumCliente =" & Text3.Text & "" & _
        '              " AND  StatusPedido= (SELECT StatusPedido" & _
        '              " FROM TPedidos" & _
        '              " WHERE NumCliente =" & Text3.Text & "" & _
        '              " AND StatusPedido='P')"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta635 " & Text3.Text, mi_conexion, mi_recordset, False, False)

        'Si no hay datos
        If mi_recordset.RecordCount > 0 Then
            MsgBox "El Cliente: " & CboCliente.Text & " que busca no tiene ningún pedido relacionado" & vbCrLf & "O ha cambiado su Status en alguno de los pedidos seleccionados", vbCritical, "Uniformes Altima"
            'CboCliente.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            
            'CabeceraGrid4
                    
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If txt_FechaRecibo.Visible = True Then
                If txt_FechaRecibo.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = txt_FechaRecibo.Text
                End If

            ElseIf CboStatus.Visible = True Then

                If CboStatus.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "F"
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = CboStatus.Text
                End If
            
            ElseIf Text8.Visible = True Then

                If Text8.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                End If

            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 1
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                End If

            End If

            'Entrar al procedimiento
            OcultarControles

            'Dim i As Integer

            '            'Procedimiento para que la fila del & _
            '            grid2 este llenada correctamente
            '            For i = 1 To Grid2.Rows - 1
            '                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
            '                    If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
            '                        If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            '                            Exit Sub
            '                        Else
            '                            Eliminafilas (i)
            '                            LastRow = Grid2.Rows - 1
            '                            LastCol = 1
            '                            Grid2.Col = LastCol
            '                            Grid2.Row = LastRow
            '                            Grid2.RowSel = LastRow
            '                            Grid2.ColSel = LastCol
            '                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation
            '                            Exit Sub
            '                        End If
            '                    End If
            '                End If
            '            Next i

            'Entra al procedimiento
            'llenaGridCliente4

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

                If i < Grid2.Rows Then
                    DibujaBarra (i / RegTot)
                End If

                ' If Grid4.Rows > i Then

                If Grid2.TextMatrix(i, 7) = "" Then
                    Grid2.TextMatrix(i, 7) = "."
                ElseIf Not IsDate(Grid2.TextMatrix(i, 7)) Then
                    Grid2.TextMatrix(i, 7) = "."
                End If

                If Grid2.TextMatrix(i, 8) = "" Then
                    Grid2.TextMatrix(i, 8) = "F"
                ElseIf Grid2.TextMatrix(i, 8) = "F" Or Grid2.TextMatrix(i, 8) = "P" Or Grid2.TextMatrix(i, 8) = "C" Then
                        
                Else
                    Grid2.TextMatrix(i, 8) = "F"
                End If
                    
                If Grid2.TextMatrix(i, 9) = "" Then
                    Grid2.TextMatrix(i, 9) = 1
                ElseIf Not IsNumeric(Grid2.TextMatrix(i, 9)) Then
                    Grid2.TextMatrix(i, 9) = 1
                End If
                    
                If Grid2.TextMatrix(i, 10) = "" Then
                    Grid2.TextMatrix(i, 10) = "."
                End If
                    
                'Comando que actualiza un registro
                'On Error Resume Next
                'ist191009
                '                    Query = "UPDATE TPedXMod" & _
                '                    " SET FecRecTela='" & Grid2.TextMatrix(i, 7) & "'" & _
                '                    ", StatusTela='" & Grid2.TextMatrix(i, 8) & "'" & _
                '                    ", CveRuta=" & Grid2.TextMatrix(i, 9) & "" & _
                '                    ", Programa='" & Grid2.TextMatrix(i, 10) & "'" & _
                '                    " WHERE NoPedido ='" & Grid2.TextMatrix(i, 0) & "'" & _
                '                    " AND Consec=" & Grid2.TextMatrix(i, 1) & ""
                    
                Query = "Execute Actualizar137 "
                Query = Query & "'" & Grid2.TextMatrix(i, 0) & "',"
                Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                Query = Query & "'" & Format(Grid2.TextMatrix(i, 7), "dd/mm/yyyy") & "',"
                Query = Query & "'" & Grid2.TextMatrix(i, 8) & "',"
                Query = Query & "" & Grid2.TextMatrix(i, 9) & ","
                Query = Query & "'" & Grid2.TextMatrix(i, 10) & "'"
                    
                Set mi_comando = New ADODB.Command
                '                    With mi_comando
                '                        .ActiveConnection = mi_conexion
                '                        .CommandText = Query
                '                        .CommandType = adCmdText
                '                    End With
                '                    mi_comando.Execute registro

                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                Set mi_comando = Nothing
                ' End If
            Next i

            'Oculta la pantalla de proceso
            FProceso.Visible = False

            If registro > 0 Then
                Grid4.Clear
                MsgBox "Los registros han sido modificado", vbInformation + vbOKOnly
                '                cmdBuscar.Caption = "&Buscar"
                '                cmdBuscar.Picture = Picture2.Picture
                '                cmdBuscar.ToolTipText = "Buscar un Registro"
                '                Text1.Text = ""
                '                Text5.Text = ""
                '                txt_FechaRecibo.Text = ""
                '                CboCliente = ""
                '                LlenaCboCliente
                '                CboCliente.Enabled = True
                '                Text1.Enabled = True
                '                Grid2.Clear
                '                Grid2.Enabled = False
                '                Grid2.Visible = False
                '                cmdModificar.Enabled = False
                '                cmdCerrar.Enabled = True
                '                Text1.SetFocus
            End If
        End If
    End If

End Sub

'Public Sub llenaGridPedido4()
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
'            .Source = "SELECT P.NoPedido, PM.Consec" & _
'            ", PM.FecRecTela, PM.StatusTela" & _
'            ", PM.CveRuta, PM.Programa" & _
'            " FROM TPedidos AS P, TPedXMod AS PM" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND P.NoPedido='" & Text1 & "'" & _
'            " AND P.StatusPedido='R'" & _
'            " ORDER BY P.NoPedido, PM.Consec"
'            .Open Options:=adCmdText
'    End With
'
'     Set Label6.DataSource = mi_recordset
'    Label6.DataField = "NoPedido"
'    Set Label7.DataSource = mi_recordset
'    Label7.DataField = "Consec"
'    Set Label9.DataSource = mi_recordset
'    Label9.DataField = "FecRecTela"
'    Set Label10.DataSource = mi_recordset
'    Label10.DataField = "StatusTela"
'    'Set Label11.DataSource = mi_recordset
'    'Label11.DataField = "Secuencia"
'    Set Label12.DataSource = mi_recordset
'    Label12.DataField = "CveRuta"
'    Set Label13.DataSource = mi_recordset
'    Label13.DataField = "Programa"
'
'    Grid4.Rows = mi_recordset.RecordCount + 2
'
'    i = 2
'    While Not mi_recordset.EOF
'        Grid4.TextMatrix(i, 0) = Label6  'NoPedido
'        Grid4.TextMatrix(i, 1) = Label7  'Consec
'        Grid4.TextMatrix(i, 2) = Label9  'FechaRecibo
'        Grid4.TextMatrix(i, 3) = Label10  'Status
'        'Grid4.TextMatrix(i, 4) = Label11  'Secuencia
'        Grid4.TextMatrix(i, 4) = Label12  'Cve Ruta
'        Grid4.TextMatrix(i, 5) = Label13  'Programa
'
'        mi_recordset.MoveNext
'        i = i + 1
'    Wend
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'End Sub
'
'Public Sub llenaGridCliente4()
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
'            .Source = "SELECT P.NoPedido, PM.Consec" & _
'            ", PM.FecRecTela, PM.StatusTela" & _
'            ", PM.CveRuta, PM.Programa" & _
'            " FROM TPedidos AS P, TPedXMod AS PM" & _
'            " WHERE P.NoPedido=PM.NoPedido" & _
'            " AND P.NumCliente=" & Text3 & "" & _
'            " AND P.StatusPedido='R'" & _
'            " ORDER BY P.NoPedido, PM.Consec"
'            .Open Options:=adCmdText
'    End With
'
'    Set Label6.DataSource = mi_recordset
'    Label6.DataField = "NoPedido"
'    Set Label7.DataSource = mi_recordset
'    Label7.DataField = "Consec"
'    Set Label9.DataSource = mi_recordset
'    Label9.DataField = "FecRecTela"
'    Set Label10.DataSource = mi_recordset
'    Label10.DataField = "StatusTela"
'    'Set Label11.DataSource = mi_recordset
'    'Label11.DataField = "Secuencia"
'    Set Label12.DataSource = mi_recordset
'    Label12.DataField = "CveRuta"
'    Set Label13.DataSource = mi_recordset
'    Label13.DataField = "Programa"
'
'    Grid4.Rows = mi_recordset.RecordCount + 2
'
'    i = 2
'    While Not mi_recordset.EOF
'        Grid4.TextMatrix(i, 0) = Label6  'NoPedido
'        Grid4.TextMatrix(i, 1) = Label7  'Consec
'        Grid4.TextMatrix(i, 2) = Label9  'FechaRecibo
'        Grid4.TextMatrix(i, 3) = Label10  'Status
'        'Grid4.TextMatrix(i, 4) = Label11  'Secuencia
'        Grid4.TextMatrix(i, 4) = Label12  'Cve Ruta
'        Grid4.TextMatrix(i, 5) = Label13  'Programa
'
'        mi_recordset.MoveNext
'        i = i + 1
'    Wend
'
'    mi_recordseIf condition Thenlose
'    Set mi_recordset = Nothing
'End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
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

Private Sub txt_FechaRecibo_KeyPress(KeyAscii As Integer)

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

Private Sub txt_FechaRecibo_Validate(KeepFocus As Boolean)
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

Private Sub Text5_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    List1.Clear
    List1.Visible = False
End Sub

Private Sub Text5_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Text5.Text <> "" Then
        'Dim Procesos As Integer
        
        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        With mi_recordset
        '           .ActiveConnection = mi_conexion
        '           .CursorLocation = adUseClient
        '           .CursorType = adOpenForwardOnly
        '           .LockType = adLockReadOnly
        '           .Source = "SELECT P.DesProceso" & _
        '           " FROM TRutaProd AS R, TProcesos AS P" & _
        '           " WHERE R.CveProceso=P.CveProceso" & _
        '           " AND R.CveRuta=" & Text5.Text & ""
        '           .Open Options:=adCmdText
        '
        '           List1.Clear
        '           If .RecordCount > 0 Then
        '                While Not .EOF
        '                    List1.AddItem mi_recordset("DesProceso").Value
        '                    .MoveNext
        '                Wend
        '                List1.Visible = True
        '           Else
        '                List1.AddItem "No Hay Procesos"
        '                List1.AddItem "para esta Ruta"
        '                List1.Visible = True
        '           End If
        '
        '        End With
        
        Call usersesion.Consulta("Execute Consulta636 " & Text5.Text, mi_conexion, mi_recordset, False, False)
        
        List1.Clear

        If mi_recordset.RecordCount > 0 Then

            While Not mi_recordset.EOF

                List1.AddItem mi_recordset("DesProceso").value
                mi_recordset.MoveNext

            Wend

            List1.Visible = True
        Else
            List1.AddItem "No Hay Procesos"
            List1.AddItem "para esta Ruta"
            List1.Visible = True
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
    Else
    
    End If

End Sub

''Option Explicit
''Dim sql As String
''Dim mi_conexion As Connection
''Dim mi_comando As Command
''Dim rs As Recordset
''
''Private Sub Command1_Click()
''    rs.Update
''    Set DataGrid1.DataSource = rs
''
''End Sub
''
''Private Sub DataGrid1_Click()
''    rs.Requery
''    DataGrid1.Refresh
''
''End Sub
''
''Private Sub Form_Load()
''
''    'Abrir Conexion a la Base de datos
''    Set mi_conexion = New ADODB.Connection
'mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE ALTIMA\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"
''    mi_conexion.Open
''
''    sql = "SELECT P.NoPedido, P.NoPedidoEsp" & _
''        ", PM.Modelo, PM.Observaciones" & _
''        " FROM TPedidos AS P, TPedXMod AS PM" & _
''        " WHERE  P.NoPedido=PM.NoPedido" & _
''        " ORDER BY P.NoPedido,PM.Consec"
''
''        Set rs = New ADODB.Recordset
''        With rs
''            .ActiveConnection = mi_conexion
''            .CursorLocation = adUseClient
''           .CursorType = adOpenStatic
''           .LockType = adLockOptimistic
''            .Open sql, , , , adCmdText
''        End With
''
''Set DataGrid1.DataSource = rs
''    'rs.Close
''    'Set rs = Nothing
''
''
''End Sub
''
''Private Sub Form_Unload(Cancel As Integer)
''    rs.Close
''    mi_conexion.Close
''    Set rs = Nothing
''    Set mi_conexion = Nothing
''
''End Sub

