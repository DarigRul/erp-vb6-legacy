VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CAPTURAHRSCORTE 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Horas Hábiles X Cortador"
   ClientHeight    =   6495
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7005
   Icon            =   "frmcapturahrscorte.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6495
   ScaleWidth      =   7005
   StartUpPosition =   1  'CenterOwner
   Begin VB.TextBox Text4 
      Alignment       =   2  'Center
      BackColor       =   &H00C0C0C0&
      Height          =   285
      Left            =   1680
      TabIndex        =   50
      Top             =   0
      Visible         =   0   'False
      Width           =   255
   End
   Begin VB.ComboBox ComboCortador 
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
      ItemData        =   "frmcapturahrscorte.frx":9F8A
      Left            =   3360
      List            =   "frmcapturahrscorte.frx":9FB8
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   240
      Width           =   2295
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   5880
      MouseIcon       =   "frmcapturahrscorte.frx":A042
      MousePointer    =   99  'Custom
      Picture         =   "frmcapturahrscorte.frx":A34C
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Eliminar un Registro"
      Top             =   4200
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   5880
      MouseIcon       =   "frmcapturahrscorte.frx":A7B8
      MousePointer    =   99  'Custom
      Picture         =   "frmcapturahrscorte.frx":AAC2
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Agregar un Registro"
      Top             =   960
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   5880
      MouseIcon       =   "frmcapturahrscorte.frx":AF5C
      MousePointer    =   99  'Custom
      Picture         =   "frmcapturahrscorte.frx":B266
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Guardar un Registro"
      Top             =   2040
      Width           =   855
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   5880
      MouseIcon       =   "frmcapturahrscorte.frx":B72D
      MousePointer    =   99  'Custom
      Picture         =   "frmcapturahrscorte.frx":BA37
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Buscar un Registro"
      Top             =   3120
      Width           =   855
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   5880
      MouseIcon       =   "frmcapturahrscorte.frx":BF7A
      MousePointer    =   99  'Custom
      Picture         =   "frmcapturahrscorte.frx":C284
      Style           =   1  'Graphical
      TabIndex        =   29
      ToolTipText     =   "Salir de la Ventana"
      Top             =   5280
      Width           =   855
   End
   Begin MSComCtl2.DTPicker DTP2 
      Height          =   255
      Left            =   3960
      TabIndex        =   2
      Top             =   1080
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   174325761
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin MSComCtl2.DTPicker DTP1 
      Height          =   255
      Left            =   3960
      TabIndex        =   1
      Top             =   720
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   174325761
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4515
      Left            =   120
      TabIndex        =   3
      Top             =   1440
      Width           =   5595
      _ExtentX        =   9869
      _ExtentY        =   7964
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "frmcapturahrscorte.frx":C58E
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "FProceso"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Text1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Frame1"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).ControlCount=   5
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   3075
         Left            =   2280
         TabIndex        =   17
         Top             =   1080
         Visible         =   0   'False
         Width           =   2595
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   41
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   40
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   39
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   38
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   37
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   36
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   1920
            TabIndex        =   35
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   34
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   33
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   1200
            TabIndex        =   32
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   31
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   30
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   28
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   27
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   26
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   25
            Top             =   1440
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
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   23
            Top             =   240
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
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   21
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   20
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label1 
            Caption         =   "Label1"
            Height          =   255
            Left            =   360
            TabIndex        =   19
            Top             =   3360
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label3 
            Caption         =   "Label3"
            Height          =   255
            Left            =   360
            TabIndex        =   18
            Top             =   3720
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin VB.TextBox Text1 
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
         TabIndex        =   16
         Top             =   1320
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
         Left            =   1320
         TabIndex        =   4
         Top             =   720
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
            Picture         =   "frmcapturahrscorte.frx":C5AA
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
               TabIndex        =   10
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
            Picture         =   "frmcapturahrscorte.frx":E33C
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   5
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
               TabIndex        =   6
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "frmcapturahrscorte.frx":100CE
            TabIndex        =   13
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "frmcapturahrscorte.frx":1013A
            TabIndex        =   14
            Top             =   1080
            Width           =   2775
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   4515
         Left            =   0
         TabIndex        =   15
         Top             =   0
         Width           =   5595
         _ExtentX        =   9869
         _ExtentY        =   7964
         _Version        =   393216
         Rows            =   3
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
         MouseIcon       =   "frmcapturahrscorte.frx":101A0
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   4515
         Left            =   0
         Picture         =   "frmcapturahrscorte.frx":10302
         Stretch         =   -1  'True
         Top             =   0
         Width           =   5595
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmcapturahrscorte.frx":2AAC1
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   44
      Top             =   6225
      Width           =   7005
      _ExtentX        =   12356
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
            Object.Width           =   6694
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
      OleObjectBlob   =   "frmcapturahrscorte.frx":2ACF5
      TabIndex        =   45
      Top             =   1080
      Width           =   2175
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   6000
      Picture         =   "frmcapturahrscorte.frx":2AD53
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   42
      Top             =   3120
      Visible         =   0   'False
      Width           =   525
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   6000
      Picture         =   "frmcapturahrscorte.frx":2B296
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   43
      Top             =   2160
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   6120
      Picture         =   "frmcapturahrscorte.frx":2B5A0
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   48
      Top             =   1080
      Visible         =   0   'False
      Width           =   510
   End
   Begin MSComCtl2.DTPicker DTP3 
      Height          =   255
      Left            =   600
      TabIndex        =   51
      Top             =   0
      Visible         =   0   'False
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   174325761
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Cortador:"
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
      Left            =   2520
      TabIndex        =   49
      Top             =   240
      Width           =   855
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
      Left            =   2520
      TabIndex        =   47
      Top             =   1080
      Width           =   1215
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
      Left            =   2520
      TabIndex        =   46
      Top             =   720
      Width           =   1455
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   240
      Picture         =   "frmcapturahrscorte.frx":2BA3A
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2145
   End
End
Attribute VB_Name = "CAPTURAHRSCORTE"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA CAPTURA DE HRS *****************************'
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

'ist121009 Dim mi_conexion As Connection
'ist121009 Dim mi_recordset As Recordset
'ist121009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer, i As Integer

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
    'ist121009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist121009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'mi_conexion.Close
    ' Set mi_conexion = Nothing
    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Captura de horas hábiles X Cortador"
       
    'Grid2.Enabled = True
    'Grid2.Visible = True
    LlenaComboCortador
    Grid2.Enabled = False
    Grid2.Visible = False
    DTP1 = Date
    DTP2 = Date
    Text1.MaxLength = 9
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = False
    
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
    Set CAPTURAHRSCORTE = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 2                   ' Número de columnas, contando la cabecera
        .Rows = 3                   ' Número de filas, contando la cabecera
        
        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = "HORAS"
        
        .ColWidth(0) = 1800          ' El ancho de la columna 0
        .ColWidth(1) = 1800
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Fecha"
        .TextMatrix(1, 1) = "Habiles"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .Redraw = True
        
    End With

End Sub

Private Sub Grid2_DblClick()
    
    If Grid2.col = 1 Then
        MSFlexGridEdit Grid2, Text1, 32 ' Simula un espacio.
    End If
    
End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
   
    If Grid2.col = 1 Then
        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
        
        Else
            MSFlexGridEdit Grid2, Text1, KeyAscii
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
    Text1.Visible = False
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
        
            End If
    
    End Select

    ' Mostrar Edt en la posición correcta.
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
                    Text1 = Format(Text1, "####.00")
                        
                    If cuantos = 1 Then
                        cantidadentera = Mid(Text1, 1, InStr(1, Text1, ".") - 1)

                        If cantidadentera = "" Then
                            cantidadentera = 0
                        End If
                        
                        cantidaddecimal = Right(Text1, 2)
                        
                        If cantidaddecimal < 60 Then
                            Text1.Text = cantidadentera & "." & cantidaddecimal
                        Else
                            'Si la cantidad decimal es mayor a 59 entonces _
                             el usuario debe introducir un numero menor
                            
                            nohay2 = 1
                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"

                            If Text1.Visible = True Then
                                KeepFocus = True
                            End If
                        End If
                    End If

                Else
                    nohay2 = 0
                    Text1.Text = 0
                End If

            Else
                nohay2 = 0
                Text1.Text = 0
            End If

        Else
            nohay2 = 1
            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"

            If Text1.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        Text1 = 0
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
    Else

        If Text1.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()

    If Text1.Visible = True Then
        Grid2 = Text1
        Text1.Visible = False
    Else

        If Text1.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub cmdAgregar_Click()
               
    If Left(cmdAgregar.Caption, 8) <> "Cancelar" Then
        
        If Text4 = "" Then
            MsgBox "No se ha seleccionado nigún cortador del combo", vbCritical, "Uniformes Altima"
            ComboCortador.SetFocus

            Exit Sub
                        
        End If
        
        stringfecha1 = Format$(DTP1, "dd/mm/yyyy")
        stringfecha2 = Format$(DTP2, "dd/mm/yyyy")
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist121009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT FechaC" & _
        '              " FROM TDiasCorte" & _
        '              " WHERE NumCortador=" & Text4 & "" & _
        '              " AND FechaC between #" & stringfecha1 & "# AND #" & stringfecha2 & "#" & _
        '              " ORDER BY FechaC"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta150 " & Text4 & ",'" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)
            
        'Si no hay datos
        If Not mi_recordset.EOF Then
            MsgBox "Ya existen registros con los criterios seleccionados, por favor haga una busqueda.", vbCritical, "Uniformes Altima"
            DTP1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            Dim m As Integer, i As Integer, diasemana As Integer, totaldias As Integer, registro As Integer

            'Dim fecha As Date
            'Dim mi_comando As ADODB.Command
            
            CabeceraGrid
            
            If DTP1 <= DTP2 Then
            
                totaldias = DateDiff("d", DTP1, DTP2)
                DTP3 = DateAdd("d", -1, DTP1)
                
            ElseIf DTP2 <= DTP1 Then
            
                totaldias = DateDiff("d", DTP2, DTP1)
                DTP3 = DateAdd("d", -1, DTP2)
                
            End If
            
            Grid2.Rows = Grid2.Rows + totaldias
            
            'If totaldias = 0 Then
            '    totaldias = 1
            ' End If
            
            'Aparece la Pantalla de Proceso
            FProceso.Visible = True
            LbProceso.Caption = " Espere un momento por favor."
            LbCaso.Caption = "Generando los días..."
            'Entra al procedimiento
            Set_Barra
            
            m = 2

            For i = 0 To totaldias
                
                DTP3 = DateAdd("d", 1, DTP3)
                Grid2.TextMatrix(m, 0) = DTP3
                     
                Select Case Weekday(DTP3)

                    Case vbSunday '   1   Domingo

                    Case vbMonday '   2   Lunes

                    Case vbTuesday '  3   Martes

                    Case vbWednesday  '4   Miércoles

                    Case vbThursday ' 5   Jueves

                    Case vbFriday '   6   Viernes

                    Case vbSaturday ' 7   Sábado
                End Select
                
                If Format$(DTP3, "dddd") = "Sábado" Then
                    Grid2.TextMatrix(m, 1) = "0"
                    
                ElseIf Format$(DTP3, "dddd") = "Domingo" Then
                    Grid2.TextMatrix(m, 1) = "0"
                    
                Else
                    Grid2.TextMatrix(m, 1) = "9.00"
                End If
                            
                m = m + 1
                
            Next
            
            FProceso.Visible = False
            
            'Cambiar el nombre al Botón
            cmdAgregar.Caption = "Cancelar"
            cmdAgregar.Picture = Picture3.Picture
            cmdAgregar.ToolTipText = "Cancelar"
        
            Grid2.Enabled = True
            Grid2.Visible = True
            DTP1.Enabled = False
            DTP2.Enabled = False
            ComboCortador.Locked = True
            cmdGuardar.Enabled = True
            cmdBuscar.Enabled = False
            cmdEliminar.Enabled = False
            
            Grid2.ROW = Grid2.ROW
            Grid2.col = Grid2.col
            Grid2.SetFocus
        End If
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambia de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        Text4 = ""
        Grid2.Enabled = False
        Grid2.Visible = False
        ComboCortador.Locked = False
        LlenaComboCortador
        DTP1 = Date
        DTP2 = Date
        DTP3 = Date
        DTP1.Enabled = True
        DTP2.Enabled = True
        Grid2.Clear
        CabeceraGrid
        OcultarControles
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = False
        ComboCortador.SetFocus
        
    End If
    
End Sub

Private Sub cmdGuardar_Click()
    
    If Text1.Visible = True Then
        If Text1.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "0"
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text1.Text
        End If
    End If
    
    OcultarControles
    
    'Si el botón de agregar esta editable
    If cmdAgregar.Enabled = True Then
        
        'Aoarece la pantalla de proceso
        FProceso.Visible = True
        Set_Barra
        LbProceso.Caption = " Espere un momento mientra se agregan los registros."
        LbCaso.Caption = "Guardando..."
        RegTot = Grid2.Rows

        'Procedimiento que actualiza registros
        For i = 2 To Grid2.Rows - 1

            'Barra de Estado del porcentaje que se & _
             va recorriendo de acuerdo al guardado

            If i <= Grid2.Rows Then
                DibujaBarra (i / RegTot)
            End If
                
            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 1) = "0" Then
                Grid2.TextMatrix(i, 1) = 0
            ElseIf Not IsNumeric(Grid2.TextMatrix(i, 1)) Then
                Grid2.TextMatrix(i, 1) = 0
            End If
                
            'Cambiar formato de la fecha para que se pueda guardar
            stringfecha1 = Format$(Grid2.TextMatrix(i, 0), "dd/mm/yyyy")
          
            'Comando que actualiza un registro
            'ist121009
            '            Query = "INSERT INTO TDiasCorte(NumCortador, FechaC, HorasHabilesC)" & _
            '                " VALUES(" & Text4.Text & ",#" & stringfecha1 & "#," & Grid2.TextMatrix(i, 1) & ")"
               
            Query = "Execute Agregar23 "
            Query = "" & Text4.Text & ","
            Query = "'" & Format(stringfecha1, "yyyymmdd") & "',"
            Query = "" & Grid2.TextMatrix(i, 1) & ""
            
            Set mi_comando = New ADODB.Command
            '            With mi_comando
            '                .ActiveConnection = mi_conexion
            '                .CommandText = Query
            '                .CommandType = adCmdText
            '            End With
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            Set mi_comando = Nothing
                
        Next i

        'Oculta la pantalla de proceso
        FProceso.Visible = False

        If registro > 0 Then
            MsgBox "Los registros han sido agregados", vbInformation + vbOKOnly
            cmdAgregar.Caption = "&Agregar"
            cmdAgregar.Picture = Picture2.Picture
            cmdAgregar.ToolTipText = "Agregar un Registro"
        End If
        
    Else
    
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
                
            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 1) = "0" Then
                Grid2.TextMatrix(i, 1) = 0
            ElseIf Not IsNumeric(Grid2.TextMatrix(i, 1)) Then
                Grid2.TextMatrix(i, 1) = 0
            End If
                
            'Cambiar formato de la fecha para que se pueda guardar
            stringfecha1 = Format$(Grid2.TextMatrix(i, 0), "dd/mm/yyyy")
          
            'Comando que actualiza un registro
            'ist121009
            '           Query = "UPDATE TDiasCorte" & _
            '                " SET HorasHabilesC=" & Grid2.TextMatrix(i, 1) & "" & _
            '                " WHERE FechaC=#" & stringfecha1 & "#" & _
            '                " AND NumCortador=" & Text4 & ""
               
            Query = "Execute Actualizar35 "
            Query = "'" & Format(stringfecha1, "yyyymmdd") & "',"
            Query = "" & Text4 & ","
            Query = "" & Grid2.TextMatrix(i, 1) & ""
            
            Set mi_comando = New ADODB.Command
            '            With mi_comando
            '                .ActiveConnection = mi_conexion
            '                .CommandText = Query
            '                .CommandType = adCmdText
            '            End With
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            Set mi_comando = Nothing
                
        Next i

        'Oculta la pantalla de proceso
        FProceso.Visible = False

        If registro > 0 Then
            MsgBox "Los registros han sido modificados", vbInformation + vbOKOnly
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
        End If
        
    End If

    Text4 = ""
    Grid2.Enabled = False
    Grid2.Visible = False
    ComboCortador.Locked = False
    LlenaComboCortador
    DTP1 = Date
    DTP2 = Date
    DTP3 = Date
    DTP1.Enabled = True
    DTP2.Enabled = True
    Grid2.Clear
    CabeceraGrid
    OcultarControles
    cmdAgregar.Enabled = True
    cmdBuscar.Enabled = True
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = False
    ComboCortador.SetFocus

End Sub

Private Sub cmdBuscar_Click()
    'Dim Filas As Double
       
    If DTP1.value = "" Or DTP2.value = "" Then
        MsgBox "Seleccione un rango de fechas a visualizar", vbInformation, "Uniformes Altima"
        DTP1.SetFocus
    
    ElseIf Text4 = "" Then
        MsgBox "No se ha seleccionado nigún cortador del combo", vbCritical, "Uniformes Altima"
        ComboCortador.SetFocus
        
    Else
        stringfecha1 = Format$(DTP1, "dd/mm/yyyy")
        stringfecha2 = Format$(DTP2, "dd/mm/yyyy")
        
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set mi_recordset = New ADODB.Recordset

        'ist121009
        '        With mi_recordset
        '              .ActiveConnection = mi_conexion
        '              .CursorLocation = adUseClient
        '              .CursorType = adOpenForwardOnly
        '              .LockType = adLockReadOnly
        '              .Source = "SELECT FechaC" & _
        '              " FROM TDiasCorte" & _
        '              " WHERE FechaC between #" & stringfecha1 & "# AND #" & stringfecha2 & "#" & _
        '              " AND NumCortador=" & Text4 & "" & _
        '              " ORDER BY FechaC"
        '              .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta152 '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'," & Text4, mi_conexion, mi_recordset, False, False)

        'Si no hay datos
        If mi_recordset.BOF Then
            MsgBox "No hay registros con ese rango que busca", vbCritical, "Uniformes Altima"
            DTP1.SetFocus
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
               
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If cmdBuscar.Caption <> "Cancelar" Then
                'Si hay datos
                CabeceraGrid
                CargaGridHoras
                
                'Se cambia de nombre este botón y la imagen
                cmdBuscar.Caption = "Cancelar"
                cmdBuscar.Picture = Picture3.Picture
                cmdBuscar.ToolTipText = "Cancelar"
                'El proceso y programa existe
                DTP1.Enabled = False
                DTP2.Enabled = False
                'cmdCerrar.Enabled = False
                cmdGuardar.Enabled = True
                cmdEliminar.Enabled = True
                cmdAgregar.Enabled = False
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
                Text4 = ""
                Grid2.Enabled = False
                Grid2.Visible = False
                ComboCortador.Locked = False
                LlenaComboCortador
                DTP1 = Date
                DTP2 = Date
                DTP3 = Date
                DTP1.Enabled = True
                DTP2.Enabled = True
                Grid2.Clear
                CabeceraGrid
                OcultarControles
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = True
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = False
                ComboCortador.SetFocus
            End If
        End If
    End If

End Sub

Public Sub CargaGridHoras()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist121009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT FechaC, HorasHabilesC" & _
    '              " FROM TDiasCorte" & _
    '              " WHERE FechaC between #" & stringfecha1 & "# AND #" & stringfecha2 & "#" & _
    '              " ORDER BY FechaC"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta153 '" & Format(stringfecha1, "yyyymmdd") & "','" & Format(stringfecha2, "yyyymmdd") & "'", mi_conexion, mi_recordset, False, False)

    Set Label2.DataSource = mi_recordset
    Label2.DataField = "FechaC"
    '    Set Label4.DataSource = mi_recordset
    '    Label4.DataField = "HorasHombre"
    '    Set Label5.DataSource = mi_recordset
    '    Label5.DataField = "HorasAdeudo"
    '    Set Label14.DataSource = mi_recordset
    '    Label14.DataField = "HorasMuestra"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "HorasHabilesC"
    '    Set Label16.DataSource = mi_recordset
    '    Label16.DataField = "Comentarios"
    Grid2.Rows = mi_recordset.RecordCount + 2

    i = 2

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'fecha
        
        '        If Label4 = 0 Then
        '            Grid2.TextMatrix(i, 1) = Label4  'horas hombre
        '        Else
        '            Grid2.TextMatrix(i, 1) = Label4  'horas hombre
        '            Grid2.TextMatrix(i, 1) = Format(Grid2.TextMatrix(i, 1), "####.00")
        '        End If
        '
        '        If Label5 = 0 Then
        '            Grid2.TextMatrix(i, 2) = Label5  'horas Adeudo
        '        Else
        '            Grid2.TextMatrix(i, 2) = Label5  'horas Adeudo
        '            Grid2.TextMatrix(i, 2) = Format(Grid2.TextMatrix(i, 2), "####.00")
        '        End If
        '
        '        If Label14 = 0 Then
        '            Grid2.TextMatrix(i, 3) = Label14  'horas muestra
        '        Else
        '            Grid2.TextMatrix(i, 3) = Label14  'horas muestra
        '            Grid2.TextMatrix(i, 3) = Format(Grid2.TextMatrix(i, 3), "####.00")
        '        End If
        
        If Label15 = 0 Then
            Grid2.TextMatrix(i, 1) = Label15  'horas habiles
        Else
            Grid2.TextMatrix(i, 1) = Label15  'horas habiles
            Grid2.TextMatrix(i, 1) = Format(Grid2.TextMatrix(i, 1), "####.00")
        End If
        
        '        Grid2.TextMatrix(i, 5) = Label16  'Comentarios
        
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

Private Sub cmdEliminar_Click()

    If Text1.Visible = True Then
        If Text1.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "0"
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text1.Text
        End If
    End If
    
    OcultarControles
    
    If MsgBox("¿Esta seguro que desea eliminar el(los) registro(s)?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
        'Procedimiento que actualiza registros
        For i = 2 To Grid2.Rows - 1

            'Barra de Estado del porcentaje que se & _
             va recorriendo de acuerdo al guardado

            If i <= Grid2.Rows Then
                DibujaBarra (i / Grid2.Rows)
            End If
                
            'Cambiar formato de la fecha para que se pueda guardar
            stringfecha1 = Format$(Grid2.TextMatrix(i, 0), "dd/mm/yyyy")
          
            'ist121009
            '            Query = "DELETE FROM TDiasCorte" & _
            '                    " WHERE NumCortador=" & Text4.Text & "" & _
            '                    " AND FechaC=#" & stringfecha1 & "#"
               
            Query = "Execute Eliminar13 "
            Query = Query & "" & Text4.Text & ","
            Query = Query & "'" & Format(stringfecha1, "yyyymmdd") & "'"
            
            'Comando que actualiza un registro
            '            mi_conexion.Execute Query, registro, adCmdText
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            ' Grid2.RemoveItem i
                
        Next i

        'Oculta la pantalla de proceso
        FProceso.Visible = False

        If registro > 0 Then
            MsgBox "Los registros han sido eliminados", vbInformation + vbOKOnly
            'Se cambia de nombre este botón y la imagen
            cmdBuscar.Caption = "&Buscar"
            cmdBuscar.Picture = Picture2.Picture
            cmdBuscar.ToolTipText = "Buscar un Registro"
            'Cambiar las propiedades de los controles
            Text4 = ""
            Grid2.Enabled = False
            Grid2.Visible = False
            ComboCortador.Locked = False
            LlenaComboCortador
            DTP1 = Date
            DTP2 = Date
            DTP3 = Date
            DTP1.Enabled = True
            DTP2.Enabled = True
            Grid2.Clear
            CabeceraGrid
            OcultarControles
            cmdAgregar.Enabled = True
            cmdBuscar.Enabled = True
            cmdGuardar.Enabled = False
            cmdEliminar.Enabled = False
            ComboCortador.SetFocus
        End If
        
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

Public Sub Cargar(ByVal vsUsuario As String)
    'Variable que trae al usuario con el que & _
     se va a trabajar y abre la ventana del menu
    oUsuario.Usuario = vsUsuario
    LabelUsu.Caption = oUsuario.Usuario
    Me.Show 'vbModal
End Sub

Sub LlenaComboCortador()
            
    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist121009
    '    With mi_recordset   'Abrir un Recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT NombreCortador" & _
    '        " FROM TCortadores" & _
    '        " ORDER BY NombreCortador;"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta154", mi_conexion, mi_recordset, False, False)
    
    ComboCortador.Clear

    While Not mi_recordset.EOF

        ComboCortador.AddItem mi_recordset("NombreCortador").value
        mi_recordset.MoveNext

    Wend
            
    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing
        
End Sub

Private Sub ComboCortador_Validate(Cancel As Boolean)
    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist121009
    '    With mi_recordset   'Abrir un Recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT NumCortador" & _
    '        " FROM TCortadores" & _
    '        " WHERE NombreCortador='" & ComboCortador.Text & "';"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta155 '" & ComboCortador.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If Not mi_recordset.EOF Then
        Text4.Text = mi_recordset("NumCortador").value
    End If
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

