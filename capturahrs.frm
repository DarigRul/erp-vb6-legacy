VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CAPTURAHRS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   6285
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9840
   Icon            =   "capturahrs.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6285
   ScaleWidth      =   9840
   StartUpPosition =   1  'CenterOwner
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   8160
      MouseIcon       =   "capturahrs.frx":9F8A
      MousePointer    =   99  'Custom
      Picture         =   "capturahrs.frx":A294
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Salir de la Ventana"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   6960
      MouseIcon       =   "capturahrs.frx":A59E
      MousePointer    =   99  'Custom
      Picture         =   "capturahrs.frx":A8A8
      Style           =   1  'Graphical
      TabIndex        =   28
      ToolTipText     =   "Modificar el Registro"
      Top             =   240
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   5760
      MouseIcon       =   "capturahrs.frx":ACFD
      MousePointer    =   99  'Custom
      Picture         =   "capturahrs.frx":B007
      Style           =   1  'Graphical
      TabIndex        =   27
      ToolTipText     =   "Buscar un Registro"
      Top             =   240
      Width           =   855
   End
   Begin MSComCtl2.DTPicker DTP2 
      Height          =   255
      Left            =   4080
      TabIndex        =   3
      Top             =   720
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   450
      _Version        =   393216
      Format          =   174522369
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin MSComCtl2.DTPicker DTP1 
      Height          =   255
      Left            =   4080
      TabIndex        =   2
      Top             =   360
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   450
      _Version        =   393216
      Format          =   174522369
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4515
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   9675
      _ExtentX        =   17066
      _ExtentY        =   7964
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "capturahrs.frx":B54A
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Grid4"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Frame1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Text3"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Text1"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Text8"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text5"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Text2"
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
         Left            =   3360
         TabIndex        =   41
         Top             =   840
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
            Picture         =   "capturahrs.frx":B566
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   44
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
               TabIndex        =   45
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
            Picture         =   "capturahrs.frx":D2F8
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   42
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
               TabIndex        =   43
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "capturahrs.frx":F08A
            TabIndex        =   46
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "capturahrs.frx":F0F6
            TabIndex        =   47
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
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
         Left            =   1440
         TabIndex        =   38
         Top             =   1920
         Width           =   855
      End
      Begin VB.TextBox Text5 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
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
         Left            =   1440
         TabIndex        =   37
         Top             =   1560
         Width           =   855
      End
      Begin VB.TextBox Text8 
         BackColor       =   &H00C0C0C0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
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
         Left            =   1440
         TabIndex        =   36
         Top             =   1200
         Width           =   855
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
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
         Left            =   1440
         TabIndex        =   35
         Top             =   2760
         Width           =   855
      End
      Begin VB.TextBox Text3 
         Alignment       =   2  'Center
         BackColor       =   &H00C0C0C0&
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "0"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   1
         EndProperty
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
         Left            =   1440
         TabIndex        =   34
         Top             =   2400
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3075
         Left            =   6960
         TabIndex        =   5
         Top             =   1200
         Visible         =   0   'False
         Width           =   2595
         Begin VB.Label Label25 
            AutoSize        =   -1  'True
            Caption         =   "Label25"
            Height          =   195
            Left            =   1260
            TabIndex        =   51
            Top             =   1860
            Visible         =   0   'False
            Width           =   570
         End
         Begin VB.Label Label24 
            AutoSize        =   -1  'True
            Caption         =   "Label24"
            ForeColor       =   &H8000000E&
            Height          =   195
            Left            =   1200
            TabIndex        =   50
            Top             =   1560
            Visible         =   0   'False
            Width           =   570
         End
         Begin VB.Label Label3 
            Caption         =   "Label3"
            Height          =   255
            Left            =   360
            TabIndex        =   33
            Top             =   3720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   255
            Left            =   360
            TabIndex        =   32
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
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
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   1080
         TabIndex        =   39
         Top             =   3120
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         PictureType     =   1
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
         Height          =   4515
         Left            =   0
         TabIndex        =   40
         Top             =   0
         Width           =   9675
         _ExtentX        =   17066
         _ExtentY        =   7964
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
         MouseIcon       =   "capturahrs.frx":F15C
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4515
         Left            =   0
         Picture         =   "capturahrs.frx":F2BE
         Stretch         =   -1  'True
         Top             =   0
         Width           =   9675
      End
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   5880
      Picture         =   "capturahrs.frx":29A7D
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   30
      Top             =   360
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   7080
      Picture         =   "capturahrs.frx":29FC0
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   31
      Top             =   360
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "capturahrs.frx":2A2CA
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   48
      Top             =   6015
      Width           =   9840
      _ExtentX        =   17357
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
            Object.Width           =   11695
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
      Height          =   255
      Left            =   240
      OleObjectBlob   =   "capturahrs.frx":2A4FE
      TabIndex        =   49
      Top             =   1080
      Width           =   2175
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   240
      Picture         =   "capturahrs.frx":2A55C
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Inicial:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2640
      TabIndex        =   1
      Top             =   360
      Width           =   1455
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Final:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2640
      TabIndex        =   0
      Top             =   720
      Width           =   1215
   End
End
Attribute VB_Name = "CAPTURAHRS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA CAPTURA DE HRS ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para la capturar las hrs. de TDiasProduccion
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

'ist051009
'Dim mi_conexion As Connection
'Dim mi_recordset As Recordset
'Dim rst As Recordset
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

Dim stringfecha1       As String

Dim stringfecha2       As String

Private Sub Form_Load()

    Ajusta Me
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    Me.Caption = "Captura de horas hábiles"
       
    Grid2.Enabled = False
    Grid2.Visible = False
    DTP1 = Date
    DTP2 = Date
    Grid4.Enabled = False
    Grid4.Visible = False
    Text1.MaxLength = 9
    Text3.MaxLength = 9
    Text2.MaxLength = 9
    Text5.MaxLength = 9
    cmdModificar.Enabled = False
    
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
    Set CAPTURAHRS = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 6                   ' Número de columnas, contando la cabecera
        .Rows = 3                   ' Número de filas, contando la cabecera
        
        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "HORAS"
        .TextMatrix(0, 2) = "HORAS"
        .TextMatrix(0, 3) = "HORAS"
        .TextMatrix(0, 4) = "HORAS"
        .TextMatrix(0, 5) = " "
        
        .ColWidth(0) = 1200          ' El ancho de la columna 0
        .ColWidth(1) = 1200
        .ColWidth(2) = 1200
        .ColWidth(3) = 1200
        .ColWidth(4) = 1200
        .ColWidth(5) = 3000
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Fecha"
        .TextMatrix(1, 1) = "Hombre"
        .TextMatrix(1, 2) = "Adeudo"
        .TextMatrix(1, 3) = "Muestras"
        .TextMatrix(1, 4) = "Habiles"
        .TextMatrix(1, 5) = Space(20) & "Comentarios"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignLeftCenter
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
        
        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "HORAS"
        .TextMatrix(0, 2) = "HORAS"
        .TextMatrix(0, 3) = "HORAS"
        .TextMatrix(0, 4) = "HORAS"
        .TextMatrix(0, 5) = " "
        
        .ColWidth(0) = 1200          ' El ancho de la columna 0
        .ColWidth(1) = 1200
        .ColWidth(2) = 1200
        .ColWidth(3) = 1200
        .ColWidth(4) = 1200
        .ColWidth(5) = 3000
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Fecha"
        .TextMatrix(1, 1) = "Hombre"
        .TextMatrix(1, 2) = "Adeudo"
        .TextMatrix(1, 3) = "Muestras"
        .TextMatrix(1, 4) = "Habiles"
        .TextMatrix(1, 5) = Space(20) & "Comentarios"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        .ColAlignment(4) = flexAlignCenterCenter
        .ColAlignment(5) = flexAlignLeftCenter
        .Redraw = True
        
    End With
    
End Sub

Private Sub Grid2_DblClick()

    If oUsuario.DepartamentoId = 2 Then  'Corte
    
    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Text1, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text8, 32 ' Simula un espacio.
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)

    If oUsuario.DepartamentoId = 2 Then  'Corte
    
    Else
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text1, KeyAscii
            End If

        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If
            
        ElseIf Grid2.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text3, KeyAscii
            End If
            
        ElseIf Grid2.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text8, KeyAscii
            End If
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
    Text1.Visible = False
    Text3.Visible = False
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
        
            If Grid2.col = 1 Then
                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub
                
                End If

            ElseIf Grid2.col = 2 Then

                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 3 Then

                'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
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

            ElseIf Grid2.col = 4 Then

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
            
            ElseIf Grid2.col = 5 Then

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
    'Edt.Move MSFlexGrid.Left + MSFlexGrid.CellLeft, _
     MSFlexGrid.Top + MSFlexGrid.CellTop, _
     MSFlexGrid.CellWidth - 8, _
     MSFlexGrid.CellHeight - 8
    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
      
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text1_Validate(KeepFocus As Boolean)
    nohay2 = 0
    
    If Text1.Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer

        Dim HrsHA    As Double, HrsHAM As Double, HrsHabiles As Double

        Dim minutos1 As Double, minutos2 As Double, minutos3 As Double

        Dim CEntero  As Double, CDecimal As Double

        sCuantos = 0
        Inicio = 1
        
        puntos = InStr(Inicio, Text1.Text, ".")

        Do While puntos > 0
            sCuantos = sCuantos + 1
            Inicio = puntos + 1
            puntos = InStr(Inicio, Text1.Text, ".")
        Loop

        cuantos = sCuantos
           
        If cuantos = 1 Or cuantos = 0 Then
            nohay2 = 0

            Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
            
            If IsNumeric(Text1) Then
                If Text1 <> 0 Then
                    
                    'Se sacan los minutos de las horas Hombre
                    Text1 = Format(Text1, "####.00")
                        
                    cantidadentera = Mid(Text1, 1, InStr(1, Text1, ".") - 1)

                    If cantidadentera = "" Then
                        cantidadentera = 0
                    End If
                    
                    cantidaddecimal = Right(Text1, 2)
                    
                    If cantidaddecimal < 60 Then
                        'Se sacan los minutos de las horas Hombre
                        Text1.Text = cantidadentera & "." & cantidaddecimal
                        cantidadentera = cantidadentera * 60
                        
                        If cantidaddecimal <> 0 Then
                            cantidaddecimal = Format$(cantidaddecimal, "##")
                        End If
                        
                        CEntero = cantidadentera
                        CDecimal = cantidaddecimal
                        
                        minutos1 = CEntero + CDecimal
                    
                    Else
                        'Si la cantidad decimal es mayor a 59 entonces _
                         el usuario debe introducir un numero menor
                        
                        nohay2 = 1
                        MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                        If Text1.Visible = True Then
                            KeepFocus = True

                            Exit Sub

                        End If
                    End If
                    
                Else
                    
                    nohay2 = 0
                    Text1.Text = 0

                    Exit Sub

                    'Se sacan los minutos de las horas Hombre
                    minutos1 = 0
                    
                End If
            
            Else
                    
                nohay2 = 0
                Text1.Text = 0

                Exit Sub

                'Se sacan los minutos de las horas Hombre
                minutos1 = 0
                
            End If
        
        Else
            nohay2 = 1
            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

            If Text1.Visible = True Then
                KeepFocus = True
            End If
        End If
                             
        '-----------------------------------------------------------------------------------------------------------'
                            
        'Se sacan los minutos de las horas Adeudo
               
        If Grid2.TextMatrix(Grid2.ROW, 2) <> 0 Then
            cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 2), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 2), ".") - 1)

            If cantidadentera = "" Then
                cantidadentera = 0
            End If
                
            cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 2), 2)
                                            
            cantidadentera = cantidadentera * 60
                
            If cantidaddecimal <> 0 Then
                cantidaddecimal = Format$(cantidaddecimal, "##")
            End If
                
            CEntero = cantidadentera
            CDecimal = cantidaddecimal
                
            minutos2 = CEntero + CDecimal
        Else
            minutos2 = 0

        End If
    End If
                
    '-----------------------------------------------------------------------------------------------------------'
                            
    'Se sacan los minutos de las horas muestras
            
    If Grid2.TextMatrix(Grid2.ROW, 3) <> 0 Then
            
        cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 3), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 3), ".") - 1)

        If cantidadentera = "" Then
            cantidadentera = 0
        End If
                
        cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 3), 2)
                                            
        cantidadentera = cantidadentera * 60
                
        If cantidaddecimal <> 0 Then
            cantidaddecimal = Format$(cantidaddecimal, "##")
        End If
                
        CEntero = cantidadentera
        CDecimal = cantidaddecimal
                
        minutos3 = CEntero + CDecimal
    Else
        minutos3 = 0
    End If
                            
    '-----------------------------------------------------------------------------------------------------------'
                            
    'Empieza a restar las hrs Adeudo y Hrs muestra
       
    HrsHA = minutos1 - minutos2 - minutos3
            
    HrsHabiles = HrsHA / 60
            
    HrsHabiles = Abs(HrsHabiles)
            
    CEntero = Fix(HrsHabiles)
    CDecimal = Abs(HrsHA) - (CEntero * 60)
            
    cantidaddecimal = CDecimal
            
    If Len(cantidaddecimal) > 1 Then
        cantidaddecimal = CDecimal
    Else
        cantidaddecimal = "0" & cantidaddecimal
    End If
            
    If HrsHA < 0 Then
        Grid2.TextMatrix(Grid2.ROW, 4) = "-" & CEntero & "." & cantidaddecimal
        HrsHabiles = Grid2.TextMatrix(Grid2.ROW, 4)
        Grid2.TextMatrix(Grid2.ROW, 4) = HrsHabiles
                
        If Grid2.TextMatrix(Grid2.ROW, 4) <> 0 Then
            Grid2.TextMatrix(Grid2.ROW, 4) = Format(Grid2.TextMatrix(Grid2.ROW, 4), "####.00")
        End If
                
    Else
        Grid2.TextMatrix(Grid2.ROW, 4) = CEntero & "." & cantidaddecimal
        HrsHabiles = Grid2.TextMatrix(Grid2.ROW, 4)
        Grid2.TextMatrix(Grid2.ROW, 4) = HrsHabiles
                
        If Grid2.TextMatrix(Grid2.ROW, 4) <> 0 Then
            Grid2.TextMatrix(Grid2.ROW, 4) = Format(Grid2.TextMatrix(Grid2.ROW, 4), "####.00")
        End If
                
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text2_Validate(KeepFocus As Boolean)

    If Text2.Text <> 0 Then
        nohay2 = 0

        If Text2.Text <> "" Then

            Dim puntos   As Double

            Dim cuantos  As Double

            Dim sCuantos As Double

            Dim Inicio   As Integer

            Dim HrsHA    As Double, HrsHAM As Double, HrsHabiles As Double

            Dim minutos1 As Double, minutos2 As Double, minutos3 As Double

            Dim CEntero  As Double, CDecimal As Double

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
                nohay2 = 0

                Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
            
                If IsNumeric(Text2) Then
                    If Text2 <> 0 Then
                        Text2 = Format(Text2, "####.00")
                    
                        cantidadentera = Mid(Text2, 1, InStr(1, Text2, ".") - 1)

                        If cantidadentera = "" Then
                            cantidadentera = 0
                        End If
                    
                        cantidaddecimal = Right(Text2, 2)
                    
                        If cantidaddecimal < 60 Then
                            'Se sacan los minutos de las horas Adeudo
                            Text2.Text = cantidadentera & "." & cantidaddecimal
                            cantidadentera = cantidadentera * 60
                        
                            If cantidaddecimal <> 0 Then
                                cantidaddecimal = Format$(cantidaddecimal, "##")
                            End If
                        
                            CEntero = cantidadentera
                            CDecimal = cantidaddecimal
                        
                            minutos2 = CEntero + CDecimal
                        Else
                            'Si la cantidad decimal es mayor a 59 entonces _
                             el usuario debe introducir un numero menor
                        
                            nohay2 = 1
                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                            If Text2.Visible = True Then
                                KeepFocus = True

                                Exit Sub

                            End If
                        End If
                    
                    Else
                        nohay2 = 0
                        Text2.Text = 0

                        Exit Sub

                        'Se sacan los minutos de las horas Hombre
                
                        minutos2 = 0
                    End If
            
                Else
                    nohay2 = 0
                    Text2.Text = 0

                    Exit Sub

                    'Se sacan los minutos de las horas Hombre
            
                    minutos2 = 0
                End If
        
            Else
                nohay2 = 1
                MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

                If Text2.Visible = True Then
                    KeepFocus = True
                End If
            End If
            
            '-----------------------------------------------------------------------------------------------------------'
                            
            'Se sacan los minutos de las horas Hombre
        
            If Grid2.TextMatrix(Grid2.ROW, 1) <> 0 Then
                cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 1), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 1), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
            
                cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 1), 2)
                                        
                cantidadentera = cantidadentera * 60
            
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
            
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
            
                minutos1 = CEntero + CDecimal
            Else
                minutos1 = 0
            End If
                            
            '-----------------------------------------------------------------------------------------------------------'
                            
            'Se sacan los minutos de las horas muestras
        
            If Grid2.TextMatrix(Grid2.ROW, 3) <> 0 Then
        
                cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 3), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 3), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
            
                cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 3), 2)
                                        
                cantidadentera = cantidadentera * 60
            
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
            
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
            
                minutos3 = CEntero + CDecimal
            Else
                minutos3 = 0
            End If
                            
            '-----------------------------------------------------------------------------------------------------------'

            HrsHA = minutos1 - minutos2 - minutos3
        
            HrsHabiles = HrsHA / 60
        
            HrsHabiles = Abs(HrsHabiles)
        
            CEntero = Fix(HrsHabiles)
            CDecimal = Abs(HrsHA) - (CEntero * 60)
        
            cantidaddecimal = CDecimal
        
            If Len(cantidaddecimal) > 1 Then
                cantidaddecimal = CDecimal
            Else
                cantidaddecimal = "0" & cantidaddecimal
            End If
        
            If HrsHA < 0 Then
                Grid2.TextMatrix(Grid2.ROW, 4) = "-" & CEntero & "." & cantidaddecimal
                HrsHabiles = Grid2.TextMatrix(Grid2.ROW, 4)
                Grid2.TextMatrix(Grid2.ROW, 4) = HrsHabiles
            
                If Grid2.TextMatrix(Grid2.ROW, 4) <> 0 Then
                    Grid2.TextMatrix(Grid2.ROW, 4) = Format(Grid2.TextMatrix(Grid2.ROW, 4), "####.00")
                End If
            
            Else
                Grid2.TextMatrix(Grid2.ROW, 4) = CEntero & "." & cantidaddecimal
                HrsHabiles = Grid2.TextMatrix(Grid2.ROW, 4)
                Grid2.TextMatrix(Grid2.ROW, 4) = HrsHabiles
            
                If Grid2.TextMatrix(Grid2.ROW, 4) <> 0 Then
                    Grid2.TextMatrix(Grid2.ROW, 4) = Format(Grid2.TextMatrix(Grid2.ROW, 4), "####.00")
  
                End If
            
            End If
        End If

        '            '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    Else

        If Text2.Text = 0 Then
            Grid2.TextMatrix(Grid2.ROW, 4) = 0
            
            If Text2.Text = 0 Then
            
                Dim resta As Integer

                resta = Text1.Text - Text3.Text
                Grid2.TextMatrix(Grid2.ROW, 4) = resta
            
            Else
            
                Dim suma As Integer

                suma = Text1.Text + Text3.Text
                Grid2.TextMatrix(Grid2.ROW, 4) = suma
            End If
                 
        End If

        '                '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&

    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text3_Validate(KeepFocus As Boolean)

    If Text3.Text <> 0 Then
        nohay2 = 0
    
        If Text3.Text <> "" Then

            Dim puntos   As Double

            Dim cuantos  As Double

            Dim sCuantos As Double

            Dim Inicio   As Integer

            Dim HrsHA    As Double, HrsHAM As Double, HrsHabiles As Double

            Dim minutos1 As Double, minutos2 As Double, minutos3 As Double

            Dim CEntero  As Double, CDecimal As Double
        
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
                nohay2 = 0

                Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
            
                If IsNumeric(Text3) Then
                    If Text3 <> 0 Then
                        Text3 = Format(Text3, "####.00")
                        
                        cantidadentera = Mid(Text3, 1, InStr(1, Text3, ".") - 1)

                        If cantidadentera = "" Then
                            cantidadentera = 0
                        End If
                    
                        cantidaddecimal = Right(Text3, 2)
                    
                        If cantidaddecimal < 60 Then
                            'Se sacan los minutos de las horas Muestras
                            Text3.Text = cantidadentera & "." & cantidaddecimal
                            cantidadentera = cantidadentera * 60
                        
                            If cantidaddecimal <> 0 Then
                                cantidaddecimal = Format$(cantidaddecimal, "##")
                            End If
                        
                            CEntero = cantidadentera
                            CDecimal = cantidaddecimal
                        
                            minutos3 = CEntero + CDecimal
                        
                        Else
                            'Si la cantidad decimal es mayor a 59 entonces _
                             el usuario debe introducir un numero menor
                        
                            nohay2 = 1
                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                            If Text3.Visible = True Then
                                KeepFocus = True

                                Exit Sub

                            End If
                        End If
                        
                    Else
                        nohay2 = 0
                        Text3.Text = 0

                        Exit Sub

                        'Se sacan los minutos de las horas Hombre
                
                        minutos3 = 0
                    End If
            
                Else
                    nohay2 = 0
                    Text3.Text = 0

                    Exit Sub

                    'Se sacan los minutos de las horas Hombre
            
                    minutos3 = 0
                End If
        
            Else
                nohay2 = 1
                MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

                If Text3.Visible = True Then
                    KeepFocus = True
                End If
            End If
                                              
            '-----------------------------------------------------------------------------------------------------------'
                            
            'Se sacan los minutos de las horas Hombre
        
            If Grid2.TextMatrix(Grid2.ROW, 1) <> 0 Then
                cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 1), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 1), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
            
                cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 1), 2)
                                        
                cantidadentera = cantidadentera * 60
            
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
            
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
            
                minutos1 = CEntero + CDecimal
            Else
                minutos1 = 0
            End If
                            
            '-----------------------------------------------------------------------------------------------------------'
                            
            'Se sacan los minutos de las horas muestras
        
            If Grid2.TextMatrix(Grid2.ROW, 2) <> 0 Then
        
                cantidadentera = Mid(Grid2.TextMatrix(Grid2.ROW, 2), 1, InStr(1, Grid2.TextMatrix(Grid2.ROW, 2), ".") - 1)

                If cantidadentera = "" Then
                    cantidadentera = 0
                End If
            
                cantidaddecimal = Right(Grid2.TextMatrix(Grid2.ROW, 2), 2)
                                        
                cantidadentera = cantidadentera * 60
            
                If cantidaddecimal <> 0 Then
                    cantidaddecimal = Format$(cantidaddecimal, "##")
                End If
            
                CEntero = cantidadentera
                CDecimal = cantidaddecimal
            
                minutos2 = CEntero + CDecimal
            Else
                minutos2 = 0
            End If
                            
            '-----------------------------------------------------------------------------------------------------------'
                            
            'Empieza a restar las hrs Adeudo y Hrs muestra

            HrsHA = minutos1 - minutos2 - minutos3
        
            HrsHabiles = HrsHA / 60
        
            HrsHabiles = Abs(HrsHabiles)
        
            CEntero = Fix(HrsHabiles)
            CDecimal = Abs(HrsHA) - (CEntero * 60)
        
            cantidaddecimal = CDecimal
        
            If Len(cantidaddecimal) > 1 Then
                cantidaddecimal = CDecimal
            Else
                cantidaddecimal = "0" & cantidaddecimal
            End If
        
            If HrsHA < 0 Then
                Grid2.TextMatrix(Grid2.ROW, 4) = "-" & CEntero & "." & cantidaddecimal
                HrsHabiles = Grid2.TextMatrix(Grid2.ROW, 4)
                Grid2.TextMatrix(Grid2.ROW, 4) = HrsHabiles
            
                If Grid2.TextMatrix(Grid2.ROW, 4) <> 0 Then
                    Grid2.TextMatrix(Grid2.ROW, 4) = Format(Grid2.TextMatrix(Grid2.ROW, 4), "####.00")
                End If
            
            Else
                Grid2.TextMatrix(Grid2.ROW, 4) = CEntero & "." & cantidaddecimal
                HrsHabiles = Grid2.TextMatrix(Grid2.ROW, 4)
                Grid2.TextMatrix(Grid2.ROW, 4) = HrsHabiles
            
                If Grid2.TextMatrix(Grid2.ROW, 4) <> 0 Then
                    Grid2.TextMatrix(Grid2.ROW, 4) = Format(Grid2.TextMatrix(Grid2.ROW, 4), "####.00")
                End If
            End If
        End If

        '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    Else

        If Text3.Text = 0 Then
            Grid2.TextMatrix(Grid2.ROW, 4) = 0
            
            If Text3.Text = 0 Then

                Dim resta As Integer

                resta = Text1.Text - Text2.Text
                Grid2.TextMatrix(Grid2.ROW, 4) = resta
            Else
            
                Dim suma As Integer

                suma = Text1.Text + Text3.Text
                Grid2.TextMatrix(Grid2.ROW, 4) = suma
            End If
        
            '&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&&
    
        End If
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text5_Validate(KeepFocus As Boolean)
    nohay2 = 0
    
    If Text5.Text <> "" Then

        Dim puntos   As Double

        Dim cuantos  As Double

        Dim sCuantos As Double

        Dim Inicio   As Integer
        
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
            nohay2 = 0

            Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
            
            If IsNumeric(Text5) Then
                If Text5 <> 0 Then
                    Text5 = Format(Text5, "####.00")
                        
                    If cuantos = 1 Then
                        cantidadentera = Mid(Text5, 1, InStr(1, Text5, ".") - 1)

                        If cantidadentera = "" Then
                            cantidadentera = 0
                        End If
                        
                        cantidaddecimal = Right(Text5, 2)
                        
                        If cantidaddecimal < 60 Then
                            Text5.Text = cantidadentera & "." & cantidaddecimal
                        Else
                            'Si la cantidad decimal es mayor a 59 entonces _
                             el usuario debe introducir un numero menor
                            
                            nohay2 = 1
                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                            If Text5.Visible = True Then
                                KeepFocus = True
                            End If
                        End If
                    End If

                Else
                    nohay2 = 0
                    Text5.Text = 0
                End If

            Else
                nohay2 = 0
                Text5.Text = 0
            End If

        Else
            nohay2 = 1
            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

            If Text5.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        Text5 = 0
    End If

End Sub

Private Sub Text8_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
            'KeyAscii = Asc(UCase(Chr(KeyAscii)))
            'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text1_Validate (False)

        If nohay2 = 0 Then
            EditKeyCode Grid2, Text1, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text1, KeyCode, Shift
    End If

End Sub

Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text2_Validate (False)

        If nohay2 = 0 Then
            EditKeyCode Grid2, Text2, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text2, KeyCode, Shift
    End If

End Sub

Sub Text3_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text3_Validate (False)

        If nohay2 = 0 Then
            EditKeyCode Grid2, Text3, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text3, KeyCode, Shift
    End If

End Sub

Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text5_Validate (False)

        If nohay2 = 0 Then
            EditKeyCode Grid2, Text5, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text5, KeyCode, Shift
    End If

End Sub

Sub Text8_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text8, KeyCode, Shift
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

    If Text1.Visible = True Then
        Grid2 = Text1
        Text1.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text3.Visible = True Then
        Grid2 = Text3
        Text3.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    Else

        If Text1.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text3.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text8.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

'*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*/*
Sub grid2_LeaveCell()

    If Text1.Visible = True Then
        Grid2 = Text1
        Text1.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text3.Visible = True Then
        Grid2 = Text3
        Text3.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf Text8.Visible = True Then
        Grid2 = Text8
        Text8.Visible = False
    Else

        If Text1.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text3.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf Text8.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub cmdBuscar_Click()
    'Dim Filas As Double
       
    If DTP1.value = "" Or DTP2.value = "" Then
        MsgBox "Seleccione un rango de fechas a visualizar", vbInformation, "Uniformes Altima"
        DTP1.SetFocus
    Else
        stringfecha1 = Format$(DTP1, "dd/mm/yyyy")
        stringfecha2 = Format$(DTP2, "dd/mm/yyyy")
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist051009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT Fecha" & _
        '              " FROM TDiasProduccion" & _
        '              " WHERE Fecha between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute BuscaNumPedidoPorFecha '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con ese rango que busca", vbCritical, "Uniformes Altima"
            DTP1.SetFocus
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
                DTP1.Enabled = False
                DTP2.Enabled = False
                'cmdCerrar.Enabled = False
                cmdModificar.Enabled = IIf((oUsuario.EsGerente Or oUsuario.EsAdministrador), True, False)
                CabeceraGrid
                
                mi_recordset.Close
                Set mi_recordset = Nothing

                CargaGridHoras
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
                DTP1.value = Date
                DTP2.value = Date
                DTP1.Enabled = True
                DTP2.Enabled = True
                OcultarControles
                cmdCerrar.Enabled = True
                cmdModificar.Enabled = False
                DTP1.SetFocus
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
            End If
        End If
    End If

End Sub

Public Sub CargaGridHoras()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT Fecha, HorasHombre" & _
    '              ", HorasAdeudo, HorasMuestra" & _
    '              ", HorasHabiles, Comentarios" & _
    '              " FROM TDiasProduccion" & _
    '              " WHERE Fecha between #" & stringfecha1 & "# AND #" & stringfecha2 & "#" & _
    '              " ORDER BY Fecha"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaNumPedidoPorFecha2 '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "Fecha"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "HorasHombre"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "HorasAdeudo"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "HorasMuestra"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "HorasHabiles"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "Comentarios"
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'fecha
        
        If Label4 = 0 Then
            Grid2.TextMatrix(i, 1) = Label4  'horas hombre
        Else
            Grid2.TextMatrix(i, 1) = Label4  'horas hombre
            Grid2.TextMatrix(i, 1) = Format(Grid2.TextMatrix(i, 1), "####.00")
        End If
        
        If Label5 = 0 Then
            Grid2.TextMatrix(i, 2) = Label5  'horas Adeudo
        Else
            Grid2.TextMatrix(i, 2) = Label5  'horas Adeudo
            Grid2.TextMatrix(i, 2) = Format(Grid2.TextMatrix(i, 2), "####.00")
        End If
        
        If Label14 = 0 Then
            Grid2.TextMatrix(i, 3) = Label14  'horas muestra
        Else
            Grid2.TextMatrix(i, 3) = Label14  'horas muestra
            Grid2.TextMatrix(i, 3) = Format(Grid2.TextMatrix(i, 3), "####.00")
        End If
        
        If Label15 = 0 Then
            Grid2.TextMatrix(i, 4) = Label15  'horas habiles
        Else
            Grid2.TextMatrix(i, 4) = Label15  'horas habiles
            Grid2.TextMatrix(i, 4) = Format(Grid2.TextMatrix(i, 4), "####.00")
        End If
        
        Grid2.TextMatrix(i, 5) = Label16  'Comentarios
        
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
    
    If DTP1.value <> "" Or DTP2.value <> "" Then

        stringfecha1 = Format$(DTP1, "dd/mm/yyyy")
        stringfecha2 = Format$(DTP2, "dd/mm/yyyy")
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist051009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT Fecha" & _
        '              " FROM TDiasProduccion" & _
        '              " WHERE Fecha between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute BuscaNumPedidoPorFecha '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con ese rango que busca", vbCritical, "Uniformes Altima"
            DTP1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else

            Dim CambioFecha As Date

            CabeceraGrid4
                    
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If Text1.Visible = True Then
                If Text1.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text1.Text
                End If

            ElseIf Text2.Visible = True Then

                If Text2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
                End If

            ElseIf Text3.Visible = True Then

                If Text3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text3.Text
                End If
            
            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = 0
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5.Text
                End If
                
            ElseIf Text8.Visible = True Then

                If Text8.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "."
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text8.Text
                End If
            End If

            'Entrar al procedimiento
            OcultarControles

            Dim i As Integer

            'Entra al procedimiento
            llenaGrid4

            Grid4.Rows = Grid4.Rows

            'Aoarece la pantalla de proceso
            FProceso.Visible = True
            Set_Barra
            LbProceso.Caption = " Espere un momento mientra se modifican los registros."
            LbCaso.Caption = "Modificando..."
            RegTot = Grid2.Rows

            'Procedimiento que actualiza registros
            For i = 2 To Grid2.Rows

                'Barra de Estado del porcentaje que se & _
                 va recorriendo de acuerdo al guardado

                If i <= Grid2.Rows Then
                    DibujaBarra (i / RegTot)
                End If

                If Grid4.Rows > i Then
                    
                    If Grid2.TextMatrix(i, 1) = "" Then
                        Grid2.TextMatrix(i, 1) = 0
                    ElseIf Not IsNumeric(Grid2.TextMatrix(i, 1)) Then
                        Grid2.TextMatrix(i, 1) = 0
                    End If
                    
                    If Grid2.TextMatrix(i, 2) = "" Then
                        Grid2.TextMatrix(i, 2) = 0
                    ElseIf Not IsNumeric(Grid2.TextMatrix(i, 2)) Then
                        Grid2.TextMatrix(i, 2) = 0
                    End If
                                   
                    If Grid2.TextMatrix(i, 3) = "" Then
                        Grid2.TextMatrix(i, 3) = 0
                    ElseIf Not IsNumeric(Grid2.TextMatrix(i, 3)) Then
                        Grid2.TextMatrix(i, 3) = 0
                    End If
                    
                    If Grid2.TextMatrix(i, 4) = "" Then
                        Grid2.TextMatrix(i, 4) = 0
                    ElseIf Not IsNumeric(Grid2.TextMatrix(i, 4)) Then
                        Grid2.TextMatrix(i, 4) = 0
                    End If
                    
                    If Grid2.TextMatrix(i, 5) = "" Then
                        Grid2.TextMatrix(i, 5) = "."
                    End If
                    
                    'Cambiar formato de la fecha para que se pueda guardar
                    CambioFecha = Format$(Grid2.TextMatrix(i, 0), "dd/mm/yyyy")
                    
                    Set mi_recordset = New ADODB.Recordset
                    
                    'ist051009
                    '                    With mi_recordset
                    '                            .ActiveConnection = mi_conexion
                    '                            .CursorLocation = adUseClient
                    '                            .CursorType = adOpenStatic
                    '                            .LockType = adLockOptimistic
                    ''                            .Source = "SELECT HorasProgramadas" & _
                    ''                              " FROM TDiasProduccion" & _
                    ''                              " WHERE Fecha = #" & CambioFecha & "#"
                    '                            .Source = "SELECT HorasProgramadas" & _
                    '                              ", ExcedenteFaltante" & _
                    '                              " FROM TDiasProduccion" & _
                    '                              " WHERE Fecha = #" & CambioFecha & "#"
                    '                            .Open Options:=adCmdText
                    '                    End With
                    
                    Call usersesion.Consulta("Execute DiasProduccion '" & Format(CambioFecha, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
                    
                    Dim hp As String, ef As String
                    
                    Set Label1.DataSource = mi_recordset
                    Label1.DataField = "HorasProgramadas"
                    
                    If Label1 = 0 Then
                        hp = Label1
                    Else
                        hp = Label1
                        hp = Format(hp, "####.00")
                    End If
                    
                    Set Label3.DataSource = mi_recordset
                    Label3.DataField = "ExcedenteFaltante"

                    If Label3 = 0 Then
                        ef = Label3
                    Else
                        ef = Label3
                        ef = Format(ef, "####.00")
                    End If
                    
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    
                    If Grid2.TextMatrix(i, 4) <> 0 Then
                        Grid2.TextMatrix(i, 4) = Format(Grid2.TextMatrix(i, 4), "####.00")
                    End If
                    
                    Dim Diferencia As Double

                    Diferencia = CalculaHRS(Grid2.TextMatrix(i, 4), hp, ef)
                    
                    'Comando que actualiza un registro
                    'On Error Resume Next
                    'ist051009
                    '                    Query = "UPDATE TDiasProduccion" & _
                    '                    " SET HorasHombre=" & Grid2.TextMatrix(i, 1) & "" & _
                    '                    ", HorasAdeudo=" & Grid2.TextMatrix(i, 2) & "" & _
                    '                    ", HorasMuestra=" & Grid2.TextMatrix(i, 3) & "" & _
                    '                    ", HorasHabiles=" & Grid2.TextMatrix(i, 4) & "" & _
                    '                    ", HorasProgramadas=" & hp & "" & _
                    '                    ", ExcedenteFaltante=" & ef & "" & _
                    '                    ", Comentarios='" & Grid2.TextMatrix(i, 5) & "'" & _
                    '                    " WHERE Fecha=#" & CambioFecha & "#" & _
                    '                    " AND HorasHombre=" & Grid4.TextMatrix(i, 1) & "" & _
                    '                    " AND HorasAdeudo=" & Grid4.TextMatrix(i, 2) & "" & _
                    '                    " AND HorasMuestra=" & Grid4.TextMatrix(i, 3) & "" & _
                    '                    " AND HorasHabiles=" & Grid4.TextMatrix(i, 4) & "" & _
                    '                    " AND Comentarios='" & Grid4.TextMatrix(i, 5) & "'"
                    
                    XSQL = "Execute ActualizarDiaProduccion "
                    XSQL = XSQL & "'" & Format(CambioFecha, "yyyymmdd") & "',"
                    XSQL = XSQL & "" & Grid4.TextMatrix(i, 1) & ","
                    XSQL = XSQL & "" & Grid4.TextMatrix(i, 2) & ","
                    XSQL = XSQL & "" & Grid4.TextMatrix(i, 3) & ","
                    XSQL = XSQL & "" & Grid4.TextMatrix(i, 4) & ","
                    XSQL = XSQL & "'" & Grid4.TextMatrix(i, 5) & "',"
                    XSQL = XSQL & "" & Grid2.TextMatrix(i, 1) & ","
                    XSQL = XSQL & "" & Grid2.TextMatrix(i, 2) & ","
                    XSQL = XSQL & "" & Grid2.TextMatrix(i, 3) & ","
                    XSQL = XSQL & "" & Grid2.TextMatrix(i, 4) & ","
                    XSQL = XSQL & "" & hp & ","
                    XSQL = XSQL & "" & ef & ","
                    XSQL = XSQL & "'" & Grid2.TextMatrix(i, 5) & "'"
                    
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
                    
                End If

            Next i

            'Oculta la pantalla de proceso
            FProceso.Visible = False

            If registro > 0 Then
                Grid4.Clear
                MsgBox "Los registros han sido modificados", vbInformation + vbOKOnly
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture2.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                'Cambiar las propiedades de los controles
                DTP1.value = Date
                DTP2.value = Date
                DTP1.Enabled = True
                DTP2.Enabled = True
                OcultarControles
                cmdCerrar.Enabled = True
                cmdModificar.Enabled = False
                DTP1.SetFocus
                Grid2.Clear
                Grid2.Enabled = False
                Grid2.Visible = False
            End If
        End If
    End If

End Sub

Public Sub llenaGrid4()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist051009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT Fecha, HorasHombre" & _
    '          ", HorasAdeudo, HorasMuestra" & _
    '          ", HorasHabiles, Comentarios" & _
    '          " FROM TDiasProduccion" & _
    '          " WHERE Fecha between #" & stringfecha1 & "# AND #" & stringfecha2 & "#" & _
    '          " ORDER BY Fecha"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute BuscaNumPedidoPorFecha2 '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    Set Label6.DataSource = mi_recordset
    Label6.DataField = "Fecha"
    Set Label7.DataSource = mi_recordset
    Label7.DataField = "HorasHombre"
    Set Label9.DataSource = mi_recordset
    Label9.DataField = "HorasAdeudo"
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "HorasMuestra"
    Set Label11.DataSource = mi_recordset
    Label11.DataField = "HorasHabiles"
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "Comentarios"
    'Set Label13.DataSource = mi_recordset
    'Label13.DataField = "Programa"

    Grid4.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 0) = Label6  'fecha
        
        If Label7 = 0 Then
            Grid4.TextMatrix(i, 1) = Label7  'horas hombre
        Else
            Grid4.TextMatrix(i, 1) = Label7  'horas hombre
            Grid4.TextMatrix(i, 1) = Format(Grid4.TextMatrix(i, 1), "####.00")
        End If
        
        If Label9 = 0 Then
            Grid4.TextMatrix(i, 2) = Label9  'horas Adeudo
        Else
            Grid4.TextMatrix(i, 2) = Label9  'horas Adeudo
            Grid4.TextMatrix(i, 2) = Format(Grid4.TextMatrix(i, 2), "####.00")
        End If
        
        If Label10 = 0 Then
            Grid4.TextMatrix(i, 3) = Label10  'horas muestra
        Else
            Grid4.TextMatrix(i, 3) = Label10  'horas muestra
            Grid4.TextMatrix(i, 3) = Format(Grid4.TextMatrix(i, 3), "####.00")
        End If
        
        If Label11 = 0 Then
            Grid4.TextMatrix(i, 4) = Label11  'horas habiles
        Else
            Grid4.TextMatrix(i, 4) = Label11  'horas habiles
            Grid4.TextMatrix(i, 4) = Format(Grid4.TextMatrix(i, 4), "####.00")
        End If
    
        Grid4.TextMatrix(i, 5) = Label12  'Comentarios
        'Grid4.TextMatrix(i, 6) = Label13  'Programa
        
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Function CalculaHRS(ByVal HrsHabiles As String, _
                    ByVal HrsProg As String, _
                    ByRef HrsDif As String) As Double

    Dim minutosplan    As Double, minutosprogramados As Double, minutoshabiles As Double

    Dim CEntero        As Double, CDecimal As Double, sumamin As Double, MinTot As Double, HrsDiferencia As Double

    Dim cantidadentera As String, cantidaddecimal As String
                              
    If HrsProg <> 0 Then
        cantidadentera = Mid(HrsProg, 1, InStr(1, HrsProg, ".") - 1)

        If cantidadentera = "" Then
            cantidadentera = 0
        End If
        
        cantidaddecimal = Right(HrsProg, 2)
                                    
        cantidadentera = cantidadentera * 60
        
        If cantidaddecimal <> 0 Then
            cantidaddecimal = Format$(cantidaddecimal, "##")
        End If
        
        CEntero = cantidadentera
        CDecimal = cantidaddecimal
        
        minutosprogramados = CEntero + CDecimal
    Else
        minutosprogramados = 0
    End If
    
    '--------------------------------------------
    If HrsHabiles <> 0 Then
        cantidadentera = Mid(HrsHabiles, 1, InStr(1, HrsHabiles, ".") - 1)

        If cantidadentera = "" Then
            cantidadentera = 0
        End If
        
        cantidaddecimal = Right(HrsHabiles, 2)
                                    
        cantidadentera = cantidadentera * 60
        
        If cantidaddecimal <> 0 Then
            cantidaddecimal = Format$(cantidaddecimal, "##")
        End If
        
        CEntero = cantidadentera
        CDecimal = cantidaddecimal
        
        minutoshabiles = CEntero + CDecimal
    Else
        minutoshabiles = 0
    End If
    
    '--------------------------------------------
    
    'Empieza a sacar las horas diferencias
    MinTot = minutosprogramados - minutoshabiles
    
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
        HrsDiferencia = "-" & CEntero & "." & cantidaddecimal
        
        If HrsDiferencia <> 0 Then
            HrsDiferencia = Format(HrsDiferencia, "####.00")
        End If
        
    Else
        HrsDiferencia = CEntero & "." & cantidaddecimal
        
        If HrsDiferencia <> 0 Then
            HrsDiferencia = Format(HrsDiferencia, "####.00")
        End If
        
    End If
    
    HrsDif = HrsDiferencia
    
End Function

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

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub

