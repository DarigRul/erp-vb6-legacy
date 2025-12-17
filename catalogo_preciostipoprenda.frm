VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_PRECIOSTIPOPRENDA 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Form1"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11880
   Icon            =   "catalogo_preciostipoprenda.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8490
   ScaleWidth      =   11880
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   6360
      MouseIcon       =   "catalogo_preciostipoprenda.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_preciostipoprenda.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Salir de la Ventana"
      Top             =   960
      Width           =   855
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   5160
      MouseIcon       =   "catalogo_preciostipoprenda.frx":091E
      MousePointer    =   99  'Custom
      Picture         =   "catalogo_preciostipoprenda.frx":0C28
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Modificar el Registro"
      Top             =   960
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6000
      Left            =   120
      TabIndex        =   2
      Top             =   1920
      Width           =   11715
      _ExtentX        =   20664
      _ExtentY        =   10583
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "catalogo_preciostipoprenda.frx":107D
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Frame1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).ControlCount=   1
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   6000
         Left            =   0
         TabIndex        =   3
         Top             =   0
         Width           =   11715
         Begin VB.TextBox TPrenda 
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
            Left            =   240
            TabIndex        =   47
            Top             =   3840
            Width           =   855
         End
         Begin VB.TextBox Text3 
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
            Left            =   240
            TabIndex        =   17
            Top             =   3000
            Width           =   855
         End
         Begin VB.TextBox Text1 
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
            Left            =   240
            TabIndex        =   16
            Top             =   2520
            Width           =   855
         End
         Begin VB.Frame FProceso 
            BackColor       =   &H00808080&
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
            TabIndex        =   9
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
               Picture         =   "catalogo_preciostipoprenda.frx":1099
               ScaleHeight     =   210
               ScaleWidth      =   2670
               TabIndex        =   12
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
                  TabIndex        =   13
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
               Picture         =   "catalogo_preciostipoprenda.frx":2E2B
               ScaleHeight     =   210
               ScaleWidth      =   2670
               TabIndex        =   10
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
                  TabIndex        =   11
                  Top             =   0
                  Width           =   735
               End
            End
            Begin VB.Label LbCaso 
               BackStyle       =   0  'Transparent
               Caption         =   "Caso"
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
               Height          =   255
               Left            =   240
               TabIndex        =   15
               Top             =   1080
               Width           =   1935
            End
            Begin VB.Label LbProceso 
               BackStyle       =   0  'Transparent
               Caption         =   "Proceso"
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
               Height          =   495
               Left            =   240
               TabIndex        =   14
               Top             =   360
               Width           =   2655
            End
         End
         Begin VB.TextBox Text4 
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
            Left            =   240
            TabIndex        =   8
            Top             =   3240
            Width           =   855
         End
         Begin VB.TextBox Text5 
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
            Left            =   240
            TabIndex        =   7
            Top             =   3480
            Width           =   855
         End
         Begin VB.TextBox Text2 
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
            Left            =   240
            TabIndex        =   6
            Top             =   2760
            Width           =   855
         End
         Begin VB.ComboBox CboPrenda 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            ItemData        =   "catalogo_preciostipoprenda.frx":4BBD
            Left            =   240
            List            =   "catalogo_preciostipoprenda.frx":4BBF
            Style           =   2  'Dropdown List
            TabIndex        =   5
            Top             =   1680
            Width           =   1455
         End
         Begin VB.ComboBox CboComposicion 
            BackColor       =   &H80000000&
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   6.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            ItemData        =   "catalogo_preciostipoprenda.frx":4BC1
            Left            =   240
            List            =   "catalogo_preciostipoprenda.frx":4BC3
            Style           =   2  'Dropdown List
            TabIndex        =   4
            Top             =   1320
            Width           =   1455
         End
         Begin MSFlexGridLib.MSFlexGrid Grid4 
            Height          =   975
            Left            =   1320
            TabIndex        =   18
            Top             =   3120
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
            TabIndex        =   19
            Top             =   0
            Width           =   11715
            _ExtentX        =   20664
            _ExtentY        =   10583
            _Version        =   393216
            Rows            =   3
            Cols            =   10
            FixedRows       =   2
            FixedCols       =   0
            BackColor       =   12632256
            ForeColor       =   6974058
            BackColorFixed  =   8421504
            ForeColorFixed  =   4210752
            BackColorSel    =   12355600
            ForeColorSel    =   -2147483635
            BackColorBkg    =   14737632
            GridColor       =   16777215
            GridColorFixed  =   16777215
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
            MouseIcon       =   "catalogo_preciostipoprenda.frx":4BC5
         End
         Begin VB.Image Image1 
            BorderStyle     =   1  'Fixed Single
            Height          =   6000
            Left            =   0
            Picture         =   "catalogo_preciostipoprenda.frx":4D27
            Stretch         =   -1  'True
            Top             =   0
            Width           =   11715
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   360
            TabIndex        =   40
            Top             =   2160
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   360
            TabIndex        =   39
            Top             =   1920
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   360
            TabIndex        =   38
            Top             =   1680
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   360
            TabIndex        =   37
            Top             =   240
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   1200
            TabIndex        =   36
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   360
            TabIndex        =   35
            Top             =   1440
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label18 
            Caption         =   "Label18"
            Height          =   255
            Left            =   360
            TabIndex        =   34
            Top             =   1200
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   360
            TabIndex        =   33
            Top             =   960
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   360
            TabIndex        =   32
            Top             =   720
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label15 
            Caption         =   "Label15"
            Height          =   255
            Left            =   360
            TabIndex        =   31
            Top             =   480
            Visible         =   0   'False
            Width           =   735
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   1200
            TabIndex        =   30
            Top             =   1200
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
         Begin VB.Label Label2 
            Caption         =   "Label2"
            Height          =   255
            Left            =   1200
            TabIndex        =   28
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   1200
            TabIndex        =   27
            Top             =   720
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
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   1920
            TabIndex        =   25
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   1920
            TabIndex        =   24
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   1920
            TabIndex        =   23
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   1920
            TabIndex        =   22
            Top             =   1200
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   1920
            TabIndex        =   21
            Top             =   1440
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   1920
            TabIndex        =   20
            Top             =   1680
            Visible         =   0   'False
            Width           =   615
         End
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "catalogo_preciostipoprenda.frx":FAEB
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   42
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
            TextSave        =   "07/09/2015"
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
            TextSave        =   "04:29 p.m."
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   5400
      Picture         =   "catalogo_preciostipoprenda.frx":FD1F
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   41
      Top             =   1080
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.Image Image7 
      Height          =   735
      Left            =   120
      Picture         =   "catalogo_preciostipoprenda.frx":10029
      Stretch         =   -1  'True
      Top             =   120
      Width           =   2265
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   255
      Left            =   120
      TabIndex        =   46
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   120
      TabIndex        =   45
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   840
      TabIndex        =   44
      Top             =   1080
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label23 
      Caption         =   "Label23"
      Height          =   255
      Left            =   840
      TabIndex        =   43
      Top             =   1320
      Visible         =   0   'False
      Width           =   615
   End
End
Attribute VB_Name = "CATALOGO_PRECIOSTIPOPRENDA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA CATALOGO DE PRECIOS ********************************'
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

'ist081009 Dim mi_conexion As Connection
'ist081009 Dim mi_recordset As Recordset
'ist081009 Dim rst As Recordset
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim rst          As ADODB.Recordset

Dim Query        As String

Dim registro     As Integer, filasdisponibles As Integer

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
    'ist081009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist081009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)

    'Establecer la Propiedad Inicial a cada Control
    Me.Caption = "Catálogo de Precios X Tipo de Prenda" & Space(10) & "La Fecha de Hoy es: " & Format(Date, "long Date")
    
    'realizar la consulta para buscar a algun proceso
    Set mi_recordset = New ADODB.Recordset

    'ist081009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT IdPrenda" & _
    '        " FROM TPreciosPrendas"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta27", mi_conexion, mi_recordset, False, False)

    If mi_recordset.RecordCount > 0 Then
        
        filasdisponibles = 3
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Entrar al procedimiento
        'llenaCboPrendas
        'Realiza la cabecera del grid
        Grid2.Clear

        CabeceraGrid
        'Llena los datos de grid
        CargaGrid
        
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        filasdisponibles = 3
        
        'Entrar al procedimiento
        'llenaCboPrendas
        'Realiza la cabecera del grid
        Grid2.Clear
        
        CabeceraGrid
        
        'Realiza la cabecera del grid
        Grid2.TextMatrix(2, 0) = 1  'Id
        Grid2.TextMatrix(2, 1) = "Saco"  'TipoPrenda
        Grid2.TextMatrix(2, 2) = "."  'Especificacion
        Grid2.TextMatrix(2, 3) = "Saco."  'Prenda
        Grid2.TextMatrix(2, 4) = "100% Poliéster"  'Composicion
        Grid2.TextMatrix(2, 5) = 0  'PLocal
        Grid2.TextMatrix(2, 6) = 0  'PForaneo
        Grid2.TextMatrix(2, 7) = 0  'PLocalN
        Grid2.TextMatrix(2, 8) = 0  'PForaneoN
               
        LastRow = Grid2.ROW - 1
        LastCol = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(LastRow + 1, 0) = LastRow
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
    
    End If
    
    Grid2.Enabled = True
    Grid2.Visible = True
    Grid4.Enabled = False
    Grid4.Visible = False
    'Grid2.SetFocus
    
    OcultarControles   'Instrucción de Procedimiento
    
End Sub

Private Sub Form_Resize()
    'Vuelve a reajustar cada control de acuerdo & _
     a las propiedades de la pantalla
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    ' Siempre es recomendable asignar Nothing al formulario...
    Set CATALOGO_PRECIOSTIPOPRENDA = Nothing
    
End Sub

'Sub llenaCboPrendas()
'
'    CboPrenda.Clear
'
'    With CboPrenda
'        .AddItem "Saco"
'        .AddItem "Pantalón"
'        .AddItem "Chaleco"
'        .AddItem "Falda"
'        .AddItem "Blusa"
'        .AddItem "Abrigo"
'        .AddItem "Corbata"
'        .AddItem "Camisa"
'        .AddItem "Jumper"
'    End With
'
'End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long, a As Integer
    
    With Grid2
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 9                  ' Número de columnas, contando la cabecera
        .Rows = filasdisponibles                   ' Número de filas, contando la cabecera
        '.Rows = 30
        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 2) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 3) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 4) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 5) = "PRECIOS ANTERIORES"
        .TextMatrix(0, 6) = "PRECIOS ANTERIORES"
        .TextMatrix(0, 7) = "PRECIOS NUEVOS"
        .TextMatrix(0, 8) = "PRECIOS NUEVOS"
        
        .ColWidth(0) = 500          ' El ancho de la columna 0
        .ColWidth(1) = 1200
        .ColWidth(2) = 1500
        .ColWidth(3) = 2000
        .ColWidth(4) = 1500
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1000
        .ColWidth(8) = 1000
                
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Id."
        .TextMatrix(1, 1) = "Prenda"
        .TextMatrix(1, 2) = "Especificación"
        .TextMatrix(1, 3) = "Descripción"
        .TextMatrix(1, 4) = "Composición"
        .TextMatrix(1, 5) = "Locales"
        .TextMatrix(1, 6) = "Foráneos"
        .TextMatrix(1, 7) = "Locales"
        .TextMatrix(1, 8) = "Foráneos"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .Redraw = True
        
        a = 2

        ' Mostrar los números en las filas
        For i = 1 To .Rows - 2
            .TextMatrix(a, 0) = i
            a = a + 1
        Next

        '
        '        ' Esto indicará que es una nueva fila
        '        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
        
    End With

End Sub

Public Sub CargaGrid()
    'Se cargan los datos de los precios & _
     que contenga la tabla TPreciosPrendas.

    Dim i As Integer, a As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist081009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT IdPrenda, TipoPrenda, Prenda" & _
    '            ", Especificacion, Composicion, PLocal, PForaneo" & _
    '            ", PLocalN, PForaneoN" & _
    '            " FROM TPreciosPrendas" & _
    '            " ORDER BY IdPrenda"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta28", mi_conexion, mi_recordset, False, False)
        
    Set Label2.DataSource = mi_recordset
    Label2.DataField = "IdPrenda"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "TipoPrenda"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Especificacion"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Prenda"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Composicion"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "PLocal"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "PForaneo"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "PLocalN"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "PForaneoN"
    
    Grid2.Rows = mi_recordset.RecordCount + 2
    
    i = 2
        
    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 0) = Label2  'Id
        Grid2.TextMatrix(i, 1) = Label4  'TipoPrenda
        Grid2.TextMatrix(i, 2) = Label5  'Especificacion
        Grid2.TextMatrix(i, 3) = Label14  'Prenda
        Grid2.TextMatrix(i, 4) = Label15  'Composicion
        Grid2.TextMatrix(i, 5) = Label16  'PLocal
        Grid2.TextMatrix(i, 6) = Label17  'PForaneo
        Grid2.TextMatrix(i, 7) = Label18  'PLocalN
        Grid2.TextMatrix(i, 8) = Label19  'PForaneoN
            
        mi_recordset.MoveNext
        i = i + 1

    Wend
               
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    ' Mostrar los números en las filas
    '        a = 2
    '        For i = 1 To Grid2.Rows - 2
    '            Grid2.TextMatrix(a, 0) = i
    '            a = a + 1
    '        Next
    
    LastRow = Grid2.Rows - 1
    LastCol = Grid2.col
    
    ' Si es una nueva celda
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(LastRow + 1, 0) = LastRow
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With
    
    'Grid2.Row = Grid2.Rows - 1
    
End Sub

Private Sub CabeceraGrid4()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long, a As Integer
    
    With Grid4
        .FixedRows = 2
        .FixedCols = 0
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 9                  ' Número de columnas, contando la cabecera
        .Rows = 3                  ' Número de filas, contando la cabecera
        
        .TextMatrix(0, 0) = " "     ' el número de filas se asignará dinámicamente
        .TextMatrix(0, 1) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 2) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 3) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 4) = Space(15) & "CARACTERISTICAS"
        .TextMatrix(0, 5) = "PRECIOS ANTERIORES"
        .TextMatrix(0, 6) = "PRECIOS ANTERIORES"
        .TextMatrix(0, 7) = "PRECIOS NUEVOS"
        .TextMatrix(0, 8) = "PRECIOS NUEVOS"
        
        .ColWidth(0) = 500          ' El ancho de la columna 0
        .ColWidth(1) = 1200
        .ColWidth(2) = 1500
        .ColWidth(3) = 2000
        .ColWidth(4) = 1500
        .ColWidth(5) = 1000
        .ColWidth(6) = 1000
        .ColWidth(7) = 1000
        .ColWidth(8) = 1000
                
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        ' el número de filas se asignará dinámicamente
        .TextMatrix(1, 0) = "Id."
        .TextMatrix(1, 1) = "Prenda"
        .TextMatrix(1, 2) = "Especificación"
        .TextMatrix(1, 3) = "Descripción"
        .TextMatrix(1, 4) = "Composición"
        .TextMatrix(1, 5) = "Locales"
        .TextMatrix(1, 6) = "Foráneos"
        .TextMatrix(1, 7) = "Locales"
        .TextMatrix(1, 8) = "Foráneos"
        .MergeCells = flexMergeFree
        .MergeRow(0) = True
        '.MergeRow(4) = True
                
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignLeftCenter
        .ColAlignment(2) = flexAlignLeftCenter
        .ColAlignment(3) = flexAlignLeftCenter
        .ColAlignment(4) = flexAlignLeftCenter
        .ColAlignment(5) = flexAlignCenterCenter
        .ColAlignment(6) = flexAlignCenterCenter
        .ColAlignment(7) = flexAlignCenterCenter
        .ColAlignment(8) = flexAlignCenterCenter
        .Redraw = True
        
        a = 2

        ' Mostrar los números en las filas
        For i = 1 To .Rows - 2
            .TextMatrix(a, 0) = i
            a = a + 1
        Next

    End With

End Sub

Private Sub Grid2_DblClick()
    
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        LastRow = Grid2.ROW - 1
        LastCol = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(LastRow + 1, 0) = LastRow
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
    
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, TPrenda, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text1, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            'MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, cboComposicion, 32 ' Simula un espacio.
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 6 Then
            MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        ElseIf Grid2.col = 7 Then
            MSFlexGridEdit Grid2, Text4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 8 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        End If
    
    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, TPrenda, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text1, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            'MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        ElseIf Grid2.col = 4 Then
            MSFlexGridEdit Grid2, cboComposicion, 32 ' Simula un espacio.
        ElseIf Grid2.col = 5 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 6 Then
            MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        ElseIf Grid2.col = 7 Then
            MSFlexGridEdit Grid2, Text4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 8 Then
            MSFlexGridEdit Grid2, Text5, 32 ' Simula un espacio.
        End If
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados en blanco?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas     'Instrucción de Procedimiento
        End If
    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        LastRow = Grid2.ROW - 1
        LastCol = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(LastRow + 1, 0) = LastRow
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, TPrenda, KeyAscii
            End If

        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text1, KeyAscii
            End If
            
            '    ElseIf Grid2.Col = 3 Then
            '        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            '
            '        Else
            '            MSFlexGridEdit Grid2, Text8, KeyAscii
            '        End If
            
        ElseIf Grid2.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, cboComposicion, KeyAscii
            End If
        
        ElseIf Grid2.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If

        ElseIf Grid2.col = 6 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text3, KeyAscii
            End If

        ElseIf Grid2.col = 7 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text4, KeyAscii
            End If

        ElseIf Grid2.col = 8 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
        End If
        
    Else
    
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, TPrenda, KeyAscii
            End If

        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text1, KeyAscii
            End If
            
            '    ElseIf Grid2.Col = 3 Then
            '        If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            '
            '        Else
            '            MSFlexGridEdit Grid2, Text8, KeyAscii
            '        End If
            
        ElseIf Grid2.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, cboComposicion, KeyAscii
            End If
        
        ElseIf Grid2.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text2, KeyAscii
            End If

        ElseIf Grid2.col = 6 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text3, KeyAscii
            End If

        ElseIf Grid2.col = 7 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text4, KeyAscii
            End If

        ElseIf Grid2.col = 8 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            ElseIf KeyAscii = 8 Then
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
            Else
                MSFlexGridEdit Grid2, Text5, KeyAscii
            End If
        End If
    End If

End Sub

'Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)
'    'copiar y pegar en un flexgrid
'    Dim s As String
'    Dim i As Integer, j As Integer
'    'Dim a As Integer, b As Integer
'
'    Select Case KeyCode
'      ' Copy
'      Case vbKeyC And Shift = 2 ' Control + C
'        s = ""
'        With Grid2
'            'almacenamos la region seleecionada a un string
'            'para que funcione en el formato del grid las colummas
'            'van separadas por tab's y los renglones por CrLf
'            For i = .Row To .RowSel
'                For j = .Col To .ColSel
'                    If j > .Col Then s = s & vbTab
'                    s = s & Grid2.TextMatrix(i, j)
'                Next j
'                s = s & vbCrLf
'            Next i
'        End With
'        Clipboard.Clear
'        Clipboard.SetText s
'        KeyCode = 0
'
'      ' Paste
'      Case vbKeyV And Shift = 2 'Control + V
'       s = Clipboard.GetText
'       s = Replace(s, vbCrLf, vbCr)
'       Grid2.Clip = s
'       KeyCode = 0
'
'      ' Cut
'      Case vbKeyX And Shift = 2 'Control + X
'        s = ""
'         With Grid2
'             'almacenamos la region seleecionada a un string
'             'para que funcione en el formato de excel las colummas
'             'van separadas por tab's y los renglones por CrLf
'             For i = .Row To .RowSel
'                 For j = .Col To .ColSel
'                     If j > .Col Then s = s & vbTab
'                     s = s & Grid2.TextMatrix(i, j)
'                     Grid2.TextMatrix(i, j) = ""
'                 Next j
'                 s = s & vbCrLf
'             Next i
'         End With
'
'        Clipboard.Clear
'        Clipboard.SetText s
'        KeyCode = 0
'    End Select
'End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text1.Visible = False
    Text2.Visible = False
    Text3.Visible = False
    Text4.Visible = False
    Text5.Visible = False
    CboPrenda.Visible = False
    cboComposicion.Visible = False
    TPrenda.Visible = False
End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
        
            If Grid2.col = 1 Then
                If MSFlexGrid = "" Then
                    Edt = "Saco"
                Else
                    Edt = MSFlexGrid
                End If

            ElseIf Grid2.col = 4 Then

                If Grid2.TextMatrix(Grid2.ROW, 1) <> "" Then
                    If Grid2.TextMatrix(Grid2.ROW, 1) = "Saco" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "100% Poliéster"
                            .AddItem "Polylana"
                        End With
                    
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Pantalón" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "100% Poliéster"
                            .AddItem "Polylana"
                        End With
                        
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Chaleco" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "100% Poliéster"
                            .AddItem "Polylana"
                        End With
                        
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Falda" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "100% Poliéster"
                            .AddItem "Polylana"
                        End With
                        
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Blusa" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "PolyAlgodón"
                        End With
                    
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Abrigo" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "Polylana"
                        End With
                    
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Camisa" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "PolyAlgodón"
                        End With
                    
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Saco" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "100% Poliéster"
                            .AddItem "Polylana"
                        End With
                    
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Jumper" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "100% Poliéster"
                            .AddItem "Polylana"
                        End With
                    
                    ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Corbata" Then
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "Poliéster"
                            .AddItem "PolyAlgodón"
                            
                        End With
                    
                    Else
                        cboComposicion.Clear

                        With cboComposicion
                            .AddItem "."
                            .AddItem "Poliéster"
                            .AddItem "PolyAlgodón"
                            
                        End With

                    End If

                Else
                    MsgBox "Primero selecciona un modelo en la columna de Prenda", vbCritical, "Uniformes Altima"
                    Grid2.TextMatrix(Grid2.ROW, 4) = ""

                    Exit Sub

                End If

            Else
                Edt = MSFlexGrid
                Edt.SelStart = 1000
            End If

            ' Otro carácter reemplaza el texto actual.
        Case Else
        
            If Grid2.col = 1 Then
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
                
            ElseIf Grid2.col = 2 Then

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

            ElseIf Grid2.col = 4 Then

                'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                If KeyAscii <> 39 Then
                    If Grid2.TextMatrix(Grid2.ROW, 1) <> "" Then
                        If Grid2.TextMatrix(Grid2.ROW, 1) = "Saco" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                    
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Pantalón" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                        
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Chaleco" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                        
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Falda" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                        
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Blusa" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "PolyAlgodón"
                            End With
                    
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Abrigo" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "Polylana"
                            End With
                    
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Camisa" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "PolyAlgodón"
                            End With
                    
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Saco" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                    
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Jumper" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                    
                        ElseIf Grid2.TextMatrix(Grid2.ROW, 1) = "Corbata" Then
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "PolyAlgodón"
                            End With
                    
                        Else
                    
                            cboComposicion.Clear

                            With cboComposicion
                                .AddItem "."
                                .AddItem "100% Poliéster"
                                .AddItem "Polylana"
                            End With
                        
                        End If

                    Else
                        MsgBox "Primero selecciona un modelo en la columna de Prenda", vbCritical, "Uniformes Altima"
                        Grid2.TextMatrix(Grid2.ROW, 4) = ""

                        Exit Sub

                    End If

                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 5 Then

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
            
            ElseIf Grid2.col = 6 Then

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
        
            ElseIf Grid2.col = 7 Then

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
            
            ElseIf Grid2.col = 8 Then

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
    '    If Grid2.Col = 1 Then
    '        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, _
    '        Grid2.CellTop - Screen.TwipsPerPixelY
    '        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    '    Else
    If Grid2.col = 4 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
    Else
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub BorrarFilas()

    If Text1.Visible = True Then
        If Text1.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text1
        End If
        
    ElseIf Text2.Visible = True Then

        If Text2.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2
        End If
    
    ElseIf Text3.Visible = True Then

        If Text3.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text3
        End If
    
    ElseIf Text4.Visible = True Then

        If Text4.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text4
        End If
    
    ElseIf Text5.Visible = True Then

        If Text5.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5
        End If
                
    ElseIf TPrenda.Visible = True Then

        If TPrenda = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = TPrenda
        End If
        
    ElseIf cboComposicion.Visible = True Then

        If cboComposicion = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = cboComposicion
        End If
            
    End If
    
    'Entra al procedimiento
    OcultarControles

    ' Borrar las filas seleccionadas
    Dim m As Integer

    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long

    Dim a As Integer
    
    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Or Grid2.ROW = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila", vbCritical, "Uniformes Altima"

        Exit Sub

    End If
    
    If Grid2.RowSel - Grid2.ROW = Grid2.Rows - 4 Or Grid2.ROW - Grid2.RowSel = Grid2.Rows - 4 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado", vbCritical, "Uniformes Altima"

        Exit Sub

    End If
    
    ' Borrar siempre desde la fila mayor a la menor
    i = Grid2.ROW
    J = Grid2.RowSel
    
    If i < J Then
        K = i
        i = J
        J = K
    End If
    
    For n = i To J Step -1
              
        Set mi_recordset = New ADODB.Recordset
    
        'ist081009
        '    Query = "SELECT IdPrenda" & _
        '    " FROM TPreciosPrendas" & _
        '    " WHERE IdPrenda=" & Grid2.TextMatrix(n, 0) & ""
        '    mi_recordset.ActiveConnection = mi_conexion
        '    mi_recordset.CursorLocation = adUseClient
        '    mi_recordset.CursorType = adOpenStatic
        '    mi_recordset.LockType = adLockReadOnly
        '    mi_recordset.Source = Query
        '    mi_recordset.Open Options:=adCmdText
    
        Call usersesion.Consulta("Execute Consulta29 " & Grid2.TextMatrix(n, 0), mi_conexion, mi_recordset, False, False)
    
        Set Label8.DataSource = mi_recordset
        Label8.DataField = "IdPrenda"
        Label8 = Label8
    
        mi_recordset.Close
        Set mi_recordset = Nothing

        If Label8 <> "" Then
    
            On Error Resume Next
        
            'ist081009
            '        Query = "DELETE FROM TPreciosPrendas" & _
            '        " WHERE IdPrenda=" & Grid2.TextMatrix(n, 0) & ""
        
            Query = "Execute Eliminar3 "
            Query = Query & "" & Grid2.TextMatrix(n, 0) & ""
            '        mi_conexion.Execute Query, , adCmdText
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
            Grid2.RemoveItem n
    
            Set mi_recordset = New ADODB.Recordset
    
            'ist081009
            '        Query = "SELECT IdPrenda" & _
            '        " FROM TPreciosPRendas" & _
            '        " Order By IdPrenda"
            '        mi_recordset.ActiveConnection = mi_conexion
            '        mi_recordset.CursorLocation = adUseClient
            '        mi_recordset.CursorType = adOpenStatic
            '        mi_recordset.LockType = adLockReadOnly
            '        mi_recordset.Source = Query
            '        mi_recordset.Open Options:=adCmdText
        
            Call usersesion.Consulta("Execute Consulta30", mi_conexion, mi_recordset, False, False)
        
            Set Label23.DataSource = mi_recordset
            Label23.DataField = "IdPrenda"
            Label23 = Label23
            
            m = 1
        
            While Not mi_recordset.EOF
            
                'Actualiza de nuevo los datos de la Tabla TPReciosPrendas
                Set mi_comando = New ADODB.Command
                'On Error Resume Next
            
                'ist081009
                '            Query = "Update TPreciosPrendas" & _
                '            " SET IdPrenda= " & m & "" & _
                '            " WHERE IdPrenda=" & Label23 & ""
            
                Query = "Execute Actualizar7 "
                Query = Query & "" & Label23 & ","
                Query = Query & "" & m & ""
            
                '            mi_comando.ActiveConnection = mi_conexion
                '            mi_comando.CommandText = Query
                '            mi_comando.CommandType = adCmdText
                '            mi_comando.Execute registro
            
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
    
                m = m + 1
                mi_recordset.MoveNext

            Wend
        
            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            Grid2.RemoveItem n
        End If
    
        'Actualizamos el grids1
        ' Mostrar los números en las filas
        a = 2

        For m = 1 To Grid2.Rows - 2

            If Grid2.TextMatrix(a, 0) <> cNuevaFila Then
                Grid2.TextMatrix(a, 0) = m
                a = a + 1
            End If

        Next
    Next
    
    LastRow = Grid2.Rows - 1
    LastCol = 1
    Grid2.col = LastCol
    Grid2.ROW = LastRow
    Grid2.RowSel = LastRow
    Grid2.ColSel = LastCol
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text4_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text1_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, Text1, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text1, KeyCode, Shift
    End If

End Sub

Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text2, KeyCode, Shift
End Sub

Sub Text3_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text3, KeyCode, Shift
End Sub

Sub Text4_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text4, KeyCode, Shift
End Sub

Sub Text5_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text5, KeyCode, Shift
End Sub

Private Sub TPrenda_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub TPrenda_Validate(KeepFocus As Boolean)
    nohay1 = 0

    If Trim(TPrenda) <> "" Then
        
        If Grid2.TextMatrix(Grid2.ROW, 2) <> "" Then
            Grid2.TextMatrix(Grid2.ROW, 3) = TPrenda & " " & Grid2.TextMatrix(Grid2.ROW, 2)
        Else
            Grid2.TextMatrix(Grid2.ROW, 3) = TPrenda
        End If
        
        nohay1 = 0
    End If

End Sub

Private Sub CboComposicion_Validate(KeepFocus As Boolean)
    
    nohay1 = 0

    If Trim(cboComposicion) <> "" Then
        'Grid2.TextMatrix(Grid2.Row, 3) = CboComposicion
        nohay1 = 0
    End If

End Sub

Private Sub Text1_Validate(KeepFocus As Boolean)
    nohay1 = 0

    If Trim(Text1) <> "" Then
        If Grid2.TextMatrix(Grid2.ROW, 1) <> "" Then
            Grid2.TextMatrix(Grid2.ROW, 3) = Grid2.TextMatrix(Grid2.ROW, 1) & " " & Text1
        Else
            Grid2.TextMatrix(Grid2.ROW, 3) = Text1
        End If

        nohay1 = 0
    Else

        If Grid2.TextMatrix(Grid2.ROW, 1) <> "" Then
            Grid2.TextMatrix(Grid2.ROW, 3) = Grid2.TextMatrix(Grid2.ROW, 1)
        Else
            Grid2.TextMatrix(Grid2.ROW, 3) = ""
        End If
    End If

End Sub

Sub TPrenda_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        TPrenda_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, TPrenda, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, TPrenda, KeyCode, Shift
    End If

End Sub

Sub cbocomposicion_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        TPrenda_Validate (False)

        If nohay1 = 0 Then
            EditKeyCode Grid2, cboComposicion, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, cboComposicion, KeyCode, Shift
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
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text3.Visible = True Then
        Grid2 = Text3
        Text3.Visible = False
    ElseIf Text4.Visible = True Then
        Grid2 = Text4
        Text4.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf TPrenda.Visible = True Then
        Grid2 = TPrenda
        TPrenda.Visible = False
    ElseIf cboComposicion.Visible = True Then
        Grid2 = cboComposicion
        cboComposicion.Visible = False
    Else

        If Text1.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text3.Visible = False Then

            Exit Sub

        ElseIf Text4.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf TPrenda.Visible = False Then

            Exit Sub

        ElseIf cboComposicion.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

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
    ElseIf Text4.Visible = True Then
        Grid2 = Text4
        Text4.Visible = False
    ElseIf Text5.Visible = True Then
        Grid2 = Text5
        Text5.Visible = False
    ElseIf TPrenda.Visible = True Then
        Grid2 = TPrenda
        TPrenda.Visible = False
    ElseIf cboComposicion.Visible = True Then
        Grid2 = cboComposicion
        cboComposicion.Visible = False
    Else

        If Text1.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text3.Visible = False Then

            Exit Sub

        ElseIf Text4.Visible = False Then

            Exit Sub

        ElseIf Text5.Visible = False Then

            Exit Sub

        ElseIf TPrenda.Visible = False Then

            Exit Sub

        ElseIf cboComposicion.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub cmdModificar_Click()

    Dim i As Integer

    Dim m As Integer, a As Integer
    
    If MsgBox("Esta opción modificara los precios en cada prenda," & vbCrLf & "generalizando por su tipo(Saco, falda, pantalón, etc.)," & vbCrLf & "posterior a este proceso se podrán modificar los precios por modelo," & vbCrLf & "en el catalogo de precios por modelo." & vbCrLf & vbCrLf & "                          ¿Esta seguro que desea continuar?", vbYesNo + vbExclamation, "Uniformes Altima") = vbYes Then
    
        'realizar la consulta para buscar a algun precio
        Set mi_recordset = New ADODB.Recordset
    
        'ist081009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT IdPrenda" & _
        '            " FROM TPreciosPrendas"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta31", mi_conexion, mi_recordset, False, False)
    
        If mi_recordset.RecordCount > 0 Then
    
            If Text1.Visible = True Then
                If Text1.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text1
                End If
                
            ElseIf Text2.Visible = True Then

                If Text2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2
                End If
            
            ElseIf Text3.Visible = True Then

                If Text3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text3
                End If
            
            ElseIf Text4.Visible = True Then

                If Text4.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text4
                End If
            
            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5
                End If
                        
            ElseIf TPrenda.Visible = True Then

                If TPrenda = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = TPrenda
                End If
                
            ElseIf cboComposicion.Visible = True Then

                If cboComposicion = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = cboComposicion
                End If
                    
            End If
            
            'Entra al procedimiento
            OcultarControles
            
            'Ciclo para detectar que no se hayan dejado & _
             registros incompletos en la seccion de Sucursales

            For i = 2 To Grid2.Rows - 2

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If Grid2.TextMatrix(i, 0) = "" Or Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 6) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 8) = "" Then
                        If MsgBox("La Fila " & Grid2.TextMatrix(i, 0) & " de la tabla no ha sido llenada adecuadamente," & vbCrLf & "       ¿Desea llenar los campos faltantes?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                            Exit Sub

                        Else
                            Eliminafilas i
                            
                            'Actualizamos el grid2
                            ' Mostrar los números en las filas
                            
                            a = 2

                            For m = 1 To Grid2.Rows - 2

                                If Grid2.TextMatrix(a, 0) <> cNuevaFila Then
                                    Grid2.TextMatrix(a, 0) = m
                                    a = a + 1
                                End If

                            Next
                            
                            LastRow = Grid2.Rows - 1
                            LastCol = 1
                            Grid2.col = LastCol
                            Grid2.ROW = LastRow
                            Grid2.RowSel = LastRow
                            Grid2.ColSel = LastCol
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                            Exit Sub

                        End If
                    End If
                End If

            Next i
            
            'si el botón Modificar esta editable
            'Entra al procedimiento
            CabeceraGrid4
            CargaGrid4
    
            Grid4.Rows = Grid4.Rows
    
            'Se abre el comando
            Set mi_comando = New ADODB.Command
    
            'Ciclo para actualizar registros
            For i = 2 To Grid2.Rows - 2

                If Grid4.Rows > i Then
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            
                        If Grid2.TextMatrix(i, 2) = "" Then
                            Grid2.TextMatrix(i, 2) = "."
                            Grid2.TextMatrix(i, 3) = Grid2.TextMatrix(i, 1)
                        ElseIf Grid2.TextMatrix(i, 2) = "." Then
                            Grid2.TextMatrix(i, 3) = Grid2.TextMatrix(i, 1)
                        Else
                            Grid2.TextMatrix(i, 3) = Grid2.TextMatrix(i, 1) & " " & Grid2.TextMatrix(i, 2)
                        End If
                            
                        'Comando para actualizar un registro
                        'On Error Resume Next
                            
                        'ist081009
                        '                            Query = "UPDATE TPreciosPrendas" & _
                        '                            " SET TipoPrenda='" & Grid2.TextMatrix(i, 1) & "'" & _
                        '                            ", Prenda='" & Grid2.TextMatrix(i, 3) & "'" & _
                        '                            ", Especificacion='" & Grid2.TextMatrix(i, 2) & "'" & _
                        '                            ", Composicion='" & Grid2.TextMatrix(i, 4) & "'" & _
                        '                            ", PLocal=" & Grid2.TextMatrix(i, 5) & "" & _
                        '                            ", PForaneo=" & Grid2.TextMatrix(i, 6) & "" & _
                        '                            ", PLocalN=" & Grid2.TextMatrix(i, 7) & "" & _
                        '                            ", PForaneoN=" & Grid2.TextMatrix(i, 8) & "" & _
                        '                            " WHERE IdPrenda =" & Grid4.TextMatrix(i, 0) & "" & _
                        '                            " AND TipoPrenda='" & Grid4.TextMatrix(i, 1) & "'" & _
                        '                            " AND Prenda='" & Grid4.TextMatrix(i, 3) & "'" & _
                        '                            " AND Especificacion='" & Grid4.TextMatrix(i, 2) & "'" & _
                        '                            " AND Composicion='" & Grid4.TextMatrix(i, 4) & "'" & _
                        '                            " AND PLocal=" & Grid4.TextMatrix(i, 5) & "" & _
                        '                            " AND PForaneo=" & Grid4.TextMatrix(i, 6) & "" & _
                        '                            " AND PLocalN=" & Grid4.TextMatrix(i, 7) & "" & _
                        '                            " AND PForaneoN=" & Grid4.TextMatrix(i, 8) & ""
                            
                        Query = "Execute Actualizar8 "
                        Query = Query & "" & Grid4.TextMatrix(i, 0) & ","
                        Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                        Query = Query & "'" & Grid4.TextMatrix(i, 3) & "',"
                        Query = Query & "'" & Grid4.TextMatrix(i, 2) & "',"
                        Query = Query & "'" & Grid4.TextMatrix(i, 4) & "',"
                        Query = Query & "" & Grid4.TextMatrix(i, 5) & ","
                        Query = Query & "" & Grid4.TextMatrix(i, 6) & ","
                        Query = Query & "" & Grid4.TextMatrix(i, 7) & ","
                        Query = Query & "" & Grid4.TextMatrix(i, 8) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                            
                        '                            With mi_comando
                        '                                .ActiveConnection = mi_conexion
                        '                                .CommandText = Query
                        '                                .CommandType = adCmdText
                        '                            End With
                        '                            mi_comando.Execute registro
                            
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                        'Se actualiza el TPrendas
                        If Grid2.TextMatrix(i, 4) = "100% Poliéster" Then
                            'ist081009
                            '                                Query = "UPDATE TPrendas" & _
                            '                                " SET PolLoc=" & Grid2.TextMatrix(i, 5) & "" & _
                            '                                ", PolFor=" & Grid2.TextMatrix(i, 6) & "" & _
                            '                                ", PolLocN=" & Grid2.TextMatrix(i, 7) & "" & _
                            '                                ", PolForN=" & Grid2.TextMatrix(i, 8) & "" & _
                            '                                " WHERE TipoPrenda='" & Grid4.TextMatrix(i, 1) & "'" & _
                            '                                " AND Especificacion='" & Grid2.TextMatrix(i, 2) & "'"
                                
                            Query = "Execute Actualizar9 "
                            Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                                
                            '                                With mi_comando
                            '                                    .ActiveConnection = mi_conexion
                            '                                    .CommandText = Query
                            '                                    .CommandType = adCmdText
                            '                                End With
                            '                                mi_comando.Execute registro
                                
                            'ist060410
                            'registro = 0
                            'Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                        Else
                            'IST081009
                            '                                Query = "UPDATE TPrendas" & _
                            '                                " SET OtraLoc=" & Grid2.TextMatrix(i, 5) & "" & _
                            '                                ", OtraFor=" & Grid2.TextMatrix(i, 6) & "" & _
                            '                                ", OtraLocN=" & Grid2.TextMatrix(i, 7) & "" & _
                            '                                ", OtraForN=" & Grid2.TextMatrix(i, 8) & "" & _
                            '                                " WHERE TipoPrenda='" & Grid4.TextMatrix(i, 1) & "'" & _
                            '                                " AND Especificacion='" & Grid2.TextMatrix(i, 2) & "'"
                                
                            Query = "Execute Actualizar10 "
                            Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                                
                            '                                With mi_comando
                            '                                    .ActiveConnection = mi_conexion
                            '                                    .CommandText = Query
                            '                                    .CommandType = adCmdText
                            '                                End With
                            '                                mi_comando.Execute registro
                                
                            'ist060410
                            'registro = 0
                            'Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                        End If
                    End If

                Else

                    'Comando para insertar un registro
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            
                        If Grid2.TextMatrix(i, 2) = "" Then
                            Grid2.TextMatrix(i, 2) = "."
                            Grid2.TextMatrix(i, 3) = Grid2.TextMatrix(i, 1) & " " & Grid2.TextMatrix(i, 2)
                        End If
                            
                        'On Error Resume Next
                        'ist081009
                        '                            Query = "INSERT INTO TPreciosPrendas(IdPrenda" & _
                        '                            ", TipoPrenda, Prenda, Especificacion, Composicion" & _
                        '                            ", PLocal, PForaneo, PLocalN, PForaneoN)" & _
                        '                            " VALUES(" & Grid2.TextMatrix(i, 0) & "" & _
                        '                            ",'" & Grid2.TextMatrix(i, 1) & "'" & _
                        '                            ",'" & Grid2.TextMatrix(i, 3) & "'" & _
                        '                            ",'" & Grid2.TextMatrix(i, 2) & "'" & _
                        '                            ",'" & Grid2.TextMatrix(i, 4) & "'" & _
                        '                            "," & Grid2.TextMatrix(i, 5) & "" & _
                        '                            "," & Grid2.TextMatrix(i, 6) & "" & _
                        '                            "," & Grid2.TextMatrix(i, 7) & "" & _
                        '                            "," & Grid2.TextMatrix(i, 8) & ")"
                            
                        Query = "Execute Agregar7 "
                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                            
                        '                            With mi_comando
                        '                                .ActiveConnection = mi_conexion
                        '                                .CommandText = Query
                        '                                .CommandType = adCmdText
                        '                            End With
                        '                            mi_comando.Execute registro
                            
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                            
                        'Se actualiza el TPrendas
                        If Grid2.TextMatrix(i, 4) = "100% Poliéster" Then
                            'ist081009
                            '                                Query = "UPDATE TPrendas" & _
                            '                                " SET PolLoc=" & Grid2.TextMatrix(i, 5) & "" & _
                            '                                ", PolFor=" & Grid2.TextMatrix(i, 6) & "" & _
                            '                                ", PolLocN=" & Grid2.TextMatrix(i, 7) & "" & _
                            '                                ", PolForN=" & Grid2.TextMatrix(i, 8) & "" & _
                            '                                " WHERE TipoPrenda='" & Grid2.TextMatrix(i, 1) & "'" & _
                            '                                " AND Especificacion='" & Grid2.TextMatrix(i, 2) & "'"
                                
                            Query = "Execute Actualizar11 "
                            Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                                
                            '                                With mi_comando
                            '                                    .ActiveConnection = mi_conexion
                            '                                    .CommandText = Query
                            '                                    .CommandType = adCmdText
                            '                                End With
                            '                                mi_comando.Execute registro
                                
                            'ist060410
                            'registro = 0
                            'Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                        Else
                            'isr081009
                            '                                Query = "UPDATE TPrendas" & _
                            '                                " SET OtraLoc=" & Grid2.TextMatrix(i, 5) & "" & _
                            '                                ", OtraFor=" & Grid2.TextMatrix(i, 6) & "" & _
                            '                                ", OtraLocN=" & Grid2.TextMatrix(i, 7) & "" & _
                            '                                ", OtraForN=" & Grid2.TextMatrix(i, 8) & "" & _
                            '                                " WHERE TipoPrenda='" & Grid2.TextMatrix(i, 1) & "'" & _
                            '                                " AND Especificacion='" & Grid2.TextMatrix(i, 2) & "'"
                                
                            Query = "Execute Actualizar12 "
                            Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                            Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                            Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                            Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                                
                            '                                With mi_comando
                            '                                    .ActiveConnection = mi_conexion
                            '                                    .CommandText = Query
                            '                                    .CommandType = adCmdText
                            '                                End With
                            '                                mi_comando.Execute registro
                                
                            'ist060410
                            'registro = 0
                            'Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                        End If
                            
                    End If
                End If

            Next i

            Set mi_comando = Nothing
            
            'If registro > 0 Then
            MsgBox "Los registros se han modificado correctamente", vbInformation, "Uniformes Altima"
            'End If
            
        Else
            
            If Text1.Visible = True Then
                If Text1.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text1
                End If
                
            ElseIf Text2.Visible = True Then

                If Text2.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2
                End If
            
            ElseIf Text3.Visible = True Then

                If Text3.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text3
                End If
            
            ElseIf Text4.Visible = True Then

                If Text4.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text4
                End If
            
            ElseIf Text5.Visible = True Then

                If Text5.Text = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text5
                End If
                        
            ElseIf TPrenda.Visible = True Then

                If TPrenda = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = TPrenda
                End If
                
            ElseIf cboComposicion.Visible = True Then

                If cboComposicion = "" Then
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                Else
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = cboComposicion
                End If
                    
            End If
            
            'Entra al procedimiento
            OcultarControles
            
            'Ciclo para detectar que no se hayan dejado & _
             registros incompletos en la seccion de Sucursales

            For i = 2 To Grid2.Rows - 2

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If Grid2.TextMatrix(i, 0) = "" Or Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 6) = "" Or Grid2.TextMatrix(i, 7) = "" Or Grid2.TextMatrix(i, 8) = "" Then
                        If MsgBox("La Fila " & Grid2.TextMatrix(i, 0) & " de la tabla no ha sido llenada adecuadamente," & vbCrLf & "       ¿Desea llenar los campos faltantes?", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                            Exit Sub

                        Else
                            Eliminafilas i
                            
                            'Actualizamos el grid2
                            ' Mostrar los números en las filas
                            a = 2

                            For m = 1 To Grid2.Rows - 2

                                If Grid2.TextMatrix(a, 0) <> cNuevaFila Then
                                    Grid2.TextMatrix(a, 0) = m
                                    a = a + 1
                                End If

                            Next
                            
                            LastRow = Grid2.Rows - 1
                            LastCol = 1
                            Grid2.col = LastCol
                            Grid2.ROW = LastRow
                            Grid2.RowSel = LastRow
                            Grid2.ColSel = LastCol
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                            Exit Sub

                        End If
                    End If
                End If

            Next i
            
            For i = 2 To Grid2.Rows - 2

                'Comando para insertar un registro
                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    
                    If Grid2.TextMatrix(i, 2) = "" Then
                        Grid2.TextMatrix(i, 2) = "."
                        Grid2.TextMatrix(i, 3) = Grid2.TextMatrix(i, 1) & " " & Grid2.TextMatrix(i, 2)
                    End If
                    
                    'On Error Resume Next
                    'ist081009
                    '                    Query = "INSERT INTO TPreciosPrendas(IdPrenda" & _
                    '                    ", TipoPrenda, Prenda, Especificacion, Composicion" & _
                    '                    ", PLocal, PForaneo, PLocalN, PForaneoN)" & _
                    '                    " VALUES(" & Grid2.TextMatrix(i, 0) & "" & _
                    '                    ",'" & Grid2.TextMatrix(i, 1) & "'" & _
                    '                    ",'" & Grid2.TextMatrix(i, 3) & "'" & _
                    '                    ",'" & Grid2.TextMatrix(i, 2) & "'" & _
                    '                    ",'" & Grid2.TextMatrix(i, 4) & "'" & _
                    '                    "," & Grid2.TextMatrix(i, 5) & "" & _
                    '                    "," & Grid2.TextMatrix(i, 6) & "" & _
                    '                    "," & Grid2.TextMatrix(i, 7) & "" & _
                    '                    "," & Grid2.TextMatrix(i, 8) & ")"
                            
                    Query = "Execute Agregar8 "
                    Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                    Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                    Query = Query & "'" & Grid2.TextMatrix(i, 3) & "',"
                    Query = Query & "'" & Grid2.TextMatrix(i, 2) & "',"
                    Query = Query & "'" & Grid2.TextMatrix(i, 4) & "',"
                    Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                    Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                    Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                    Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                    
                    '                    With mi_comando
                    '                        .ActiveConnection = mi_conexion
                    '                        .CommandText = Query
                    '                        .CommandType = adCmdText
                    '                    End With
                    '                    mi_comando.Execute registro
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    'Se actualiza el TPrendas
                    If Grid2.TextMatrix(i, 4) = "100% Poliéster" Then
                        'ist081009
                        '                        Query = "UPDATE TPrendas" & _
                        '                        " SET PolLoc=" & Grid2.TextMatrix(i, 5) & "" & _
                        '                        ", PolFor=" & Grid2.TextMatrix(i, 6) & "" & _
                        '                        ", PolLocN=" & Grid2.TextMatrix(i, 7) & "" & _
                        '                        ", PolForN=" & Grid2.TextMatrix(i, 8) & "" & _
                        '                        " WHERE TipoPrenda='" & Grid4.TextMatrix(i, 1) & "'"
                        
                        Query = "Execute Actualizar13 "
                        Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                        
                        '                        With mi_comando
                        '                            .ActiveConnection = mi_conexion
                        '                            .CommandText = Query
                        '                            .CommandType = adCmdText
                        '                        End With
                        '                        mi_comando.Execute registro

                        'ist060410
                        'registro = 0
                        'Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                    Else
                        'ist081009
                        '                        Query = "UPDATE TPrendas" & _
                        '                        " SET OtraLoc=" & Grid2.TextMatrix(i, 5) & "" & _
                        '                        ", OtraFor=" & Grid2.TextMatrix(i, 6) & "" & _
                        '                        ", OtraLocN=" & Grid2.TextMatrix(i, 7) & "" & _
                        '                        ", OtraForN=" & Grid2.TextMatrix(i, 8) & "" & _
                        '                        " WHERE TipoPrenda='" & Grid4.TextMatrix(i, 1) & "'"
                        
                        Query = "Execute Actualizar14 "
                        Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 5) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 6) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 7) & ","
                        Query = Query & "" & Grid2.TextMatrix(i, 8) & ""
                        
                        '                        With mi_comando
                        '                            .ActiveConnection = mi_conexion
                        '                            .CommandText = Query
                        '                            .CommandType = adCmdText
                        '                        End With
                        '                        mi_comando.Execute registro
                        
                        'ist060410
                        'registro = 0
                        'Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                        
                    End If
                End If

            Next i
            
            Set mi_comando = Nothing
            
            If registro > 0 Then
                MsgBox "Los registros se insertaron correctamente", vbInformation, "Uniformes Altima"
            End If
            
        End If

    Else
        MsgBox "Los precios no se modificaron", vbInformation, "Uniformes Altima"
    End If
    
End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m   As Integer

    Dim rst As ADODB.Recordset

    'Procedimiento para eliminar filas de la seccion Sucursales
    
    'Consulta para saber si existe el registro a eliminar
    Set rst = New ADODB.Recordset
    
    'ist081009
    '    Query = "SELECT IdPrenda" & _
    '    " FROM TPreciosPrendas" & _
    '    " WHERE IdPrenda = " & Grid2.TextMatrix(i, 0) & ""
    '    rst.ActiveConnection = mi_conexion
    '    rst.CursorLocation = adUseClient
    '    rst.CursorType = adOpenStatic
    '    rst.LockType = adLockReadOnly
    '    rst.Source = Query
    '    rst.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute Consulta32 " & Grid2.TextMatrix(i, 0), mi_conexion, rst, False, False)
    
    Set Label1.DataSource = rst
    Label1.DataField = "IdPrenda"
    Label1 = Label1
    
    rst.Close
    Set rst = Nothing
    
    'Si el registroexiste borrarlo de la bd
    If Label1 <> "" Then
        
        'Procedimiento de borrado
        On Error Resume Next

        'ist081009
        '        Query = "DELETE FROM TPreciosPrendas" & _
        '        " WHERE IdPrenda= " & Grid2.TextMatrix(i, 0) & ""
        
        Query = "Execute Eliminar4 "
        Query = Query & "" & Grid2.TextMatrix(i, 0) & ""
        '        mi_conexion.Execute Query, , adCmdText
        Set mi_comando = New ADODB.Command
        registro = 0
        Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
        'Remover de la tabla
        Grid2.RemoveItem i
    
        'Consulta para traer todas los ID de Prendas existentes
        Set rst = New ADODB.Recordset
    
        'ist081009
        '        Query = "SELECT IdPrenda" & _
        '        " FROM TPreciosPrendas" & _
        '        " Order By IdPrenda;"
        '        rst.ActiveConnection = mi_conexion
        '        rst.CursorLocation = adUseClient
        '        rst.CursorType = adOpenStatic
        '        rst.LockType = adLockReadOnly
        '        rst.Source = Query
        '        rst.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta33", mi_conexion, rst, False, False)
        
        Set Label3.DataSource = rst
        Label3.DataField = "IdPrenda"
        Label3 = Label3
            
        m = 1
        
        'si hay registros
        While Not rst.EOF
               
            'Actualiza de nuevo los datos de la Tabla TPedXMod
            Set mi_comando = New ADODB.Command
            'On Error Resume Next
            
            'ist081009
            '            Query = "Update TPreciosPrendas" & _
            '            " SET IdPrenda= " & m & "" & _
            '            " WHERE IdPrenda=" & Label3 & ""
            
            Query = "Execute Actualizar15 "
            Query = Query & "" & Label3 & ","
            Query = Query & "" & m & ""
            
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = Query
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
    
            m = m + 1
            rst.MoveNext

        Wend
        
        rst.Close
        Set rst = Nothing
    Else
        'no hay datos, nada mas elimina el registro de la tabla
        Grid2.RemoveItem i
    End If
    
End Sub

Public Sub CargaGrid4()
    
    'Se cargan los datos de los precios & _
     que contenga la tabla TPreciosPrendas.

    Dim i As Integer, a As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist081009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT IdPrenda, TipoPrenda, Prenda" & _
    '            ", Especificacion, Composicion, PLocal, PForaneo" & _
    '            ", PLocalN, PForaneoN" & _
    '            " FROM TPreciosPrendas" & _
    '            " ORDER BY IdPrenda"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta34", mi_conexion, mi_recordset, False, False)
        
    Set Label2.DataSource = mi_recordset
    Label2.DataField = "IdPrenda"
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "TipoPrenda"
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Especificacion"
    Set Label14.DataSource = mi_recordset
    Label14.DataField = "Prenda"
    Set Label15.DataSource = mi_recordset
    Label15.DataField = "Composicion"
    Set Label16.DataSource = mi_recordset
    Label16.DataField = "PLocal"
    Set Label17.DataSource = mi_recordset
    Label17.DataField = "PForaneo"
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "PLocalN"
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "PForaneoN"
    
    Grid4.Rows = mi_recordset.RecordCount + 2
    
    i = 2
        
    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 0) = Label2  'Id
        Grid4.TextMatrix(i, 1) = Label4  'TipoPrenda
        Grid4.TextMatrix(i, 2) = Label5  'Especificacion
        Grid4.TextMatrix(i, 3) = Label14  'Prenda
        Grid4.TextMatrix(i, 4) = Label15  'Composicion
        Grid4.TextMatrix(i, 5) = Label16  'PLocal
        Grid4.TextMatrix(i, 6) = Label17  'PForaneo
        Grid4.TextMatrix(i, 7) = Label18  'PLocalN
        Grid4.TextMatrix(i, 8) = Label19  'PForaneoN
                        
        mi_recordset.MoveNext
        i = i + 1

    Wend
               
    mi_recordset.Close
    Set mi_recordset = Nothing
    
End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Set mi_conexion = Nothing
    Unload Me
End Sub

