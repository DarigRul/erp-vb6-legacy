VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MUESTRAS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Orden de Producción de Muestras"
   ClientHeight    =   7110
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6720
   Icon            =   "frmmuestras.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7110
   ScaleWidth      =   6720
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.MonthView MonthView_txt_StartDate_mmddyyyy 
      Height          =   2370
      Left            =   4080
      TabIndex        =   34
      Top             =   840
      Visible         =   0   'False
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   8421504
      Appearance      =   1
      MonthBackColor  =   12632256
      StartOfWeek     =   177471489
      TitleBackColor  =   14737632
      TitleForeColor  =   8421504
      TrailingForeColor=   16777215
      CurrentDate     =   39083
      MinDate         =   36526
   End
   Begin VB.TextBox TextFecha 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   4680
      TabIndex        =   33
      Top             =   600
      Width           =   1935
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   1
      Left            =   4920
      MouseIcon       =   "frmmuestras.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Ir al Registro Anterior"
      Top             =   1560
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   0
      Left            =   4320
      MouseIcon       =   "frmmuestras.frx":0A56
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":0D60
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Ir al Primer Registro"
      Top             =   1560
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   2
      Left            =   5520
      MouseIcon       =   "frmmuestras.frx":11A2
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":14AC
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Ir al Registro Siguiente"
      Top             =   1560
      Width           =   495
   End
   Begin VB.CommandButton cmdControles 
      BackColor       =   &H00DAC5AD&
      Height          =   495
      Index           =   3
      Left            =   6120
      MouseIcon       =   "frmmuestras.frx":18EE
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":1BF8
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Ir al Ultimo Registro"
      Top             =   1560
      Width           =   495
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Left            =   2280
      TabIndex        =   12
      Top             =   1680
      Width           =   1935
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmmuestras.frx":203A
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":2344
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Salir de la Ventana"
      Top             =   5880
      Width           =   735
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmmuestras.frx":264E
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":2958
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Eliminar un Registro"
      Top             =   5040
      Width           =   735
   End
   Begin VB.CommandButton cmdModificar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmmuestras.frx":2DC4
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":30CE
      Style           =   1  'Graphical
      TabIndex        =   3
      ToolTipText     =   "Modificar el Registro"
      Top             =   3360
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmmuestras.frx":3523
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":382D
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Guardar un Registro"
      Top             =   2520
      Width           =   735
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmmuestras.frx":3CF4
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":3FFE
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Buscar un Registro"
      Top             =   4200
      Width           =   735
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   120
      MouseIcon       =   "frmmuestras.frx":4541
      MousePointer    =   99  'Custom
      Picture         =   "frmmuestras.frx":484B
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Agregar un Registro"
      Top             =   1680
      Width           =   735
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00E0D3C5&
      Height          =   285
      Left            =   1560
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   600
      Width           =   1335
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   4455
      Left            =   960
      TabIndex        =   31
      Top             =   2160
      Width           =   5655
      _ExtentX        =   9975
      _ExtentY        =   7858
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "frmmuestras.frx":4CE5
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Grid2"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid4"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Text3"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Text2"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Combo2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).ControlCount=   6
      Begin VB.ComboBox Combo2 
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
         Left            =   120
         TabIndex        =   37
         Top             =   1320
         Width           =   1095
      End
      Begin VB.TextBox Text2 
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
         Left            =   120
         TabIndex        =   36
         Top             =   1680
         Width           =   855
      End
      Begin VB.TextBox Text3 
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
         Left            =   120
         TabIndex        =   35
         Top             =   2040
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   2535
         Left            =   3960
         TabIndex        =   32
         Top             =   1800
         Visible         =   0   'False
         Width           =   1695
         Begin VB.Label Label13 
            Caption         =   "Label13"
            Height          =   255
            Left            =   240
            TabIndex        =   27
            Top             =   2880
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label12 
            Caption         =   "Label12"
            Height          =   255
            Left            =   240
            TabIndex        =   26
            Top             =   960
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label11 
            Caption         =   "Label11"
            Height          =   255
            Left            =   240
            TabIndex        =   25
            Top             =   2400
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label10 
            Caption         =   "Label10"
            Height          =   255
            Left            =   840
            TabIndex        =   24
            Top             =   840
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label9 
            Caption         =   "Label9"
            Height          =   255
            Left            =   840
            TabIndex        =   23
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label8 
            Caption         =   "Label8"
            Height          =   255
            Left            =   840
            TabIndex        =   22
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label7 
            Caption         =   "Label7"
            Height          =   255
            Left            =   240
            TabIndex        =   18
            Top             =   720
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label6 
            Caption         =   "Label6"
            Height          =   255
            Left            =   240
            TabIndex        =   17
            Top             =   480
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label5 
            Caption         =   "Label5"
            Height          =   255
            Left            =   240
            TabIndex        =   16
            Top             =   240
            Visible         =   0   'False
            Width           =   615
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid4 
         Height          =   975
         Left            =   3000
         TabIndex        =   38
         Top             =   3240
         Visible         =   0   'False
         Width           =   2295
         _ExtentX        =   4048
         _ExtentY        =   1720
         _Version        =   393216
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
         Height          =   4455
         Left            =   0
         TabIndex        =   39
         Top             =   0
         Width           =   5655
         _ExtentX        =   9975
         _ExtentY        =   7858
         _Version        =   393216
         BackColor       =   14734277
         ForeColor       =   6974058
         BackColorFixed  =   13020290
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14734277
         GridColor       =   4868682
         GridColorFixed  =   4868682
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "frmmuestras.frx":4D01
      End
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   375
      Left            =   3360
      TabIndex        =   11
      Top             =   960
      Width           =   3255
      _ExtentX        =   5741
      _ExtentY        =   661
      _Version        =   393216
      CalendarBackColor=   13155752
      CalendarForeColor=   8619131
      CalendarTitleBackColor=   10718561
      CalendarTitleForeColor=   -2147483633
      CalendarTrailingForeColor=   -2147483633
      Format          =   177471488
      CurrentDate     =   38718
      MinDate         =   38718
   End
   Begin VB.PictureBox Picture2 
      AutoSize        =   -1  'True
      Height          =   435
      Left            =   120
      Picture         =   "frmmuestras.frx":4E63
      ScaleHeight     =   375
      ScaleWidth      =   480
      TabIndex        =   21
      Top             =   3600
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   240
      Picture         =   "frmmuestras.frx":52B9
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   20
      Top             =   2640
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   240
      Picture         =   "frmmuestras.frx":55C3
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   19
      Top             =   1800
      Visible         =   0   'False
      Width           =   510
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmmuestras.frx":5A5D
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   40
      Top             =   6840
      Width           =   6720
      _ExtentX        =   11853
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
            Object.Width           =   6191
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
   Begin VB.Label Label16 
      Caption         =   "Label16"
      Height          =   255
      Left            =   3120
      TabIndex        =   30
      Top             =   720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label15 
      Caption         =   "Label15"
      Height          =   255
      Left            =   3120
      TabIndex        =   29
      Top             =   720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      Height          =   255
      Left            =   3120
      TabIndex        =   28
      Top             =   720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "No. de Modelo:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H004A4A4A&
      Height          =   255
      Left            =   960
      TabIndex        =   15
      Top             =   1680
      Width           =   1335
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Entrega:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H004A4A4A&
      Height          =   255
      Left            =   3360
      TabIndex        =   14
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "No. de Muestra:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H004A4A4A&
      Height          =   255
      Left            =   120
      TabIndex        =   13
      Top             =   600
      Width           =   1335
   End
   Begin VB.Menu MnuIniciaTop 
      Caption         =   "Inicia"
      Visible         =   0   'False
      Begin VB.Menu MnuSeleccion 
         Caption         =   "Borrar Fila(s)"
         Index           =   0
      End
   End
End
Attribute VB_Name = "MUESTRAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************** PROGRAMA ORDEN DE PRODUCCION DE MUESTRAS ************************'
'********************************************************************************'
'Descripción: Programa que sirve para la realización de la captura del pedido
'             Seleccionando al Cliente, los modelos, telas y costos adicionales
'             que este contenga, asi como las fechas de Anticipo, Toma de Tallas y
'             fecha de entrega del pedido.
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
Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

'Dim rst As Recordset
Dim Query        As String

Dim registro     As Integer, seleccion As Integer

Dim objeto

Private NameConecction As String

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)
'Private Grid2.Row As Long             ' La última fila en que se editó en el grid2
'Private Grid2.Col As Long             ' La última columna en que se editó en el grid2

Private Sub Form_Load()
    
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist191009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist191009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Llenar combo con los Modelos de la bd
    With Combo1
        .Clear
        'Crear Recordset
        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        With mi_recordset   'Abrir Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT NoPrenda" & _
        '            " FROM TPrendas" & _
        '            " WHERE FechaBaja = '0'" & _
        '            " Order By NoPrenda;"
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta637", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.Combo1.AddItem mi_recordset("NoPrenda").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close   'Cerrar Recordset
        Set mi_recordset = Nothing
    End With
    
    'Llenar el combo con las Telas de la bd
    With Combo2
        .Clear
        'Crear Recordset
        Set mi_recordset = New ADODB.Recordset
        
        'ist191009
        '        With mi_recordset   'Abrir Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT CveTela FROM TTelas"
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta638", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.Combo2.AddItem mi_recordset("CveTela").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close   'Cerrar Recordset
        Set mi_recordset = Nothing
    End With
    
    OcultarControles    'Instrucción de Procedimiento
    CabeceraGrid4       'Instrucción de Procedimiento
    CabeceraGrid
    
    'realizar la consulta para buscar a alguna muestra
    Set mi_recordset = New ADODB.Recordset

    'ist191009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
    '        " FROM TMuestras" & _
    '        " ORDER BY NoMuestra"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta639", mi_conexion, mi_recordset, False, False)

    If mi_recordset.RecordCount > 0 Then
        'Entrar al procedimiento
        llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
        'Realiza la cabecera del grid
        Grid2.Clear
        CabeceraGrid
        'Llena los datos de grid
        CargaGrid2
        
        Grid4.Clear
        CabeceraGrid4
        'Cambiar las propiedades de los controles
        Text1.Locked = True
        dt1.Enabled = False
        Combo1.Locked = True
        Grid2.Enabled = False
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdModificar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = True
        cmdCerrar.Enabled = True
        Text1.MaxLength = 7
        Text2.MaxLength = 6
        'mueve el calendario debajo del text_fecharecibo
        MonthView_txt_StartDate_mmddyyyy.Left = TextFecha.Left - 650
        MonthView_txt_StartDate_mmddyyyy.Top = TextFecha.Top + 200
        MonthView_txt_StartDate_mmddyyyy.value = Date
        TextFecha.Enabled = False
        TextFecha = ""
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        'Realiza la cabecera del grid
        Grid2.Clear
        CabeceraGrid
        Grid4.Clear
        CabeceraGrid4
        'Cambiar las propiedades de los controles
        Text1.Locked = True
        dt1.Enabled = False
        Combo1.Locked = True
        Grid2.Enabled = False
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdModificar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = True
        cmdCerrar.Enabled = True
        Text1.MaxLength = 7
        Text2.MaxLength = 6
        Text1 = ""
        Text2 = ""
        Text3 = ""
        dt1 = Date
        Combo1 = ""
        Combo2 = ""
        'mueve el calendario debajo del text_fecharecibo
        MonthView_txt_StartDate_mmddyyyy.Left = TextFecha.Left - 650
        MonthView_txt_StartDate_mmddyyyy.Top = TextFecha.Top + 200
        MonthView_txt_StartDate_mmddyyyy.value = Date
        TextFecha.Enabled = False
        TextFecha = ""
    End If
    
End Sub

Private Sub Form_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MonthView_txt_StartDate_mmddyyyy.Visible = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Siempre es recomendable asignar Nothing al formulario...
    Set MUESTRAS = Nothing
End Sub

Public Sub llenadatos()
    'Llena los datos de la consulta en cada control
    Text1 = mi_recordset("NoMuestra").value
    Combo1 = mi_recordset("Modelo").value
    dt1 = mi_recordset("FechaEntrega").value
End Sub

Public Sub CargaGrid2()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT Tela" & _
    '            ", Cantidad, Tallas" & _
    '            " FROM TDetalleMuestras" & _
    '            " WHERE NoMuestra='" & Text1 & "'" & _
    '            " ORDER BY Consec"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta640 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)

    Set Label5.DataSource = mi_recordset
    Label5.DataField = "Tela"
    Set Label6.DataSource = mi_recordset
    Label6.DataField = "Cantidad"
    Set Label7.DataSource = mi_recordset
    Label7.DataField = "Tallas"
    
    Grid2.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 1) = Label5  'Tela
        Grid2.TextMatrix(i, 2) = Label6  'Cantidad
        Grid2.TextMatrix(i, 3) = Label7  'Tallas

        mi_recordset.MoveNext
        i = i + 1

    Wend
 
    mi_recordset.Close
    Set mi_recordset = Nothing

    ' Mostrar los números en las filas
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next

    Grid2.ROW = Grid2.ROW
    Grid2.col = Grid2.col

    ' Si es una nueva celda
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 4                   ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Cve. Tela"
        .ColWidth(1) = 1100
        .TextArray(2) = "Cantidad"
        .ColWidth(2) = 750
        .TextArray(3) = Space(22) & "Talla(s)"
        .ColWidth(3) = 2920
        
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignLeftCenter
              
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid4()

    ' Asignar las cabeceras del grid4 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid4
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 4                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Cve. Tela"
        .ColWidth(1) = 1100
        .TextArray(2) = "Cantidad"
        .ColWidth(2) = 750
        .TextArray(3) = Space(22) & "Talla(s)"
        .ColWidth(3) = 2920
            
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next
        
    End With

End Sub

Public Sub llenaGrid4()

    'Procedimiento para llenar el grid2 o tabla
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    
    'ist191009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT Consec, Tela" & _
    '            ", Cantidad, Tallas" & _
    '            " FROM TDetalleMuestras" & _
    '            " WHERE NoMuestra='" & Text1 & "'" & _
    '            " ORDER BY Consec"
    '            .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta641 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label12.DataSource = mi_recordset
    Label12.DataField = "Consec"
    Set Label8.DataSource = mi_recordset
    Label8.DataField = "Tela"
    Set Label9.DataSource = mi_recordset
    Label9.DataField = "Cantidad"
    Set Label10.DataSource = mi_recordset
    Label10.DataField = "Tallas"
    
    Grid4.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 0) = Label12  'Consec
        Grid4.TextMatrix(i, 1) = Label8  'Tela
        Grid4.TextMatrix(i, 2) = Label9  'Cantidad
        Grid4.TextMatrix(i, 3) = Label10  'Tallas

        mi_recordset.MoveNext
        i = i + 1

    Wend
 
    mi_recordset.Close
    Set mi_recordset = Nothing
    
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
            'If MSFlexGrid = "" Then
            MSFlexGrid.SetFocus
            'Else
            SiguienteCelda
            MSFlexGrid.SetFocus
            'End If
    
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
      
            If Grid2.col = 1 Then
               
            Else

                If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Then
            
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Grid2.TextMatrix(Grid2.ROW - 1, Grid2.col)
        
                End If
        
            End If

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If
   
            If Grid2.col = 1 Then
               
            Else

                If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Then
            
                    Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Grid2.TextMatrix(Grid2.ROW - 1, Grid2.col)
        
                End If
        
            End If
      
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

            If Grid2.col = 1 Then
                If KeyAscii <> 39 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    'Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            ElseIf Grid2.col = 2 Then
            
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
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
        
            End If

    End Select
    
    If Grid2.col = 1 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2
        
    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
   
End Sub

Private Sub Grid2_Click()

    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        seleccion = 0
        'Grid2.CellBackColor = &H93BE89
    Else
        seleccion = 1
        'Grid2.CellBackColor = &H93BE89
    End If
    
End Sub

Private Sub Grid2_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    If Button <> 2 Then Exit Sub

    'PopupMenu MnuSeleccion, , X * Screen.TwipsPerPixelX, Y * Screen.TwipsPerPixelY
    If seleccion <> 0 Then
        
        PopupMenu Me.MnuIniciaTop, , Grid2.CellLeft '- Screen.TwipsPerPixelX, Screen.Height / 2
    
    End If
      
End Sub

Private Sub Grid2_DblClick()

    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        End If
        
    Else
    
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Combo2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        ElseIf Grid2.col = 3 Then
            MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)
    
    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Combo2, KeyAscii
                         
                Combo2.SelText = Right$(Combo2, Len(Combo2))
                Combo2.SelStart = 1
                Combo2.SelLength = Len(Combo2)
                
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
            
        End If
    
    Else
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Combo2, KeyAscii
                                
                Combo2.SelText = Right$(Combo2, Len(Combo2))
                'Select unmatched characters
                Combo2.SelStart = 1
                Combo2.SelLength = Len(Combo2)
                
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

Sub grid2_GotFocus()

    If Combo2.Visible = True Then
        Grid2 = Combo2
        Combo2.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text3.Visible = True Then
        Grid2 = Text3
        Text3.Visible = False
    Else

        If Combo2.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text3.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()

    If Combo2.Visible = True Then
        Grid2 = Combo2
        Combo2.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    ElseIf Text3.Visible = True Then
        Grid2 = Text3
        Text3.Visible = False
    Else

        If Combo2.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        ElseIf Text3.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MonthView_txt_StartDate_mmddyyyy.Visible = False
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

Private Sub MnuSeleccion_Click(Index As Integer)
    
    If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        BorrarFilas     'Instrucción de Procedimiento
    End If
    
End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)
    '    Dim filaingresada As Integer
    '
    '    ' Editar si se pulsa F2
    '    If KeyCode = vbKeyF2 Then
    '        'MostrarCelda    'Instrucción de Procedimiento
    '    'ElseIf KeyCode = vbKeyDelete Then
    '    ElseIf KeyCode = vbKeyS And Shift = 2 Then
    '        ' Borrar las filas seleccionadas
    '        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    '        BorrarFilas     'Instrucción de Procedimiento
    '        End If
    '    'ElseIf KeyCode = vbKeyInsert Then
    '
    '    ElseIf KeyCode = vbKeyN And Shift = 2 Then
    '        Dim i As Integer
    '
    '        If Grid2.RowSel = Grid2.Rows - 2 Then
    '            MsgBox "Si quieres ingresar una fila despues del ultimo registro seleccionado, " & vbCrLf & _
    '            "solo da doble click o Enter en la fila que tiene este simbolo: >>*", vbInformation, "Uniformes Altima"
    '
    '        ElseIf Grid2.RowSel = Grid2.Rows - 1 Then
    '            MsgBox "Escogiste la ultima fila para insertar una fila, " & vbCrLf & _
    '            "solamente da doble click o Enter en la fila que tiene este simbolo: >>*", vbInformation, "Uniformes Altima"
    '
    '        Else
    '
    '            For i = 1 To Grid2.Rows - 1
    '                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
    '                    If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
    '                        If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    '                            Exit Sub
    '                        Else
    '                            'Eliminafilas (i)
    '                            Grid2.Row = Grid2.Rows - 1
    '                            Grid2.Col = 1
    '                            Grid2.Col = Grid2.Col
    '                            Grid2.Row = Grid2.Row
    '                            Grid2.RowSel = Grid2.Row
    '                            Grid2.ColSel = Grid2.Col
    '                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues puedes insertar una fila nueva", vbInformation
    '                            Exit Sub
    '                        End If
    '                    End If
    '                End If
    '            Next i
    '
    '            If MsgBox("¿Esta seguro que desea Agregar una fila nueva en la tabla.?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
    '
    '                Grid2.Row = Grid2.Row + 1
    '                Grid2.Col = Grid2.Col + 1
    '                Grid2.AddItem "", Grid2.RowSel + 1
    '
    '                'Fila que se ha ingresado
    '                filaingresada = Grid2.Row
    '
    '                'AsignarCelda    'Instrucción de Procedimiento
    '                    ' Mostrar los números en las filas
    '                For i = 1 To Grid2.Rows - 1
    '                    Grid2.TextMatrix(i, 0) = i
    '                Next
    '
    '                ' Esto indicará que es una nueva fila
    '                ' (asignarla a la primera columna de la última fila)
    '                Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    '
    '                'Si el boton de buscar esta editable
    '                If cmdBuscar.Enabled = True Then
    '
    '                'Evento que Actualiza los datos de las tablas
    '                'ActualizaDatos (filaingresada)
    '
    '                End If
    '
    '                'Grid2.Rows = Grid2.Rows + 1
    '            End If
    '        End If
    '    End If
End Sub

Private Sub SiguienteCelda()

    If Grid2.col < Grid2.Cols - 1 Then
        Grid2.col = Grid2.col + 1
        
        If Grid2.col = 1 Then
               
        Else

            If Grid2.TextMatrix(Grid2.ROW, Grid2.col) = "" Then
                
                Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Grid2.TextMatrix(Grid2.ROW - 1, Grid2.col)
            
            End If
            
        End If
        
    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()

    ' Borrar las filas seleccionadas
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long

    Dim m As Integer

    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If

    If Grid2.RowSel - Grid2.ROW = Grid2.Rows - 3 Or Grid2.ROW - Grid2.RowSel = Grid2.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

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

        'ist191009
        '        Query = "Select Consec" & _
        '                " FROM TDetalleMuestras" & _
        '                " WHERE NoMuestra = '" & Text1 & "'" & _
        '                " AND Consec= " & n & ""
        '        mi_recordset.ActiveConnection = mi_conexion
        '        mi_recordset.CursorLocation = adUseClient
        '        mi_recordset.CursorType = adOpenStatic
        '        mi_recordset.LockType = adLockReadOnly
        '        mi_recordset.Source = Query
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta642 '" & Text1 & "'," & n, mi_conexion, mi_recordset, False, False)

        Set Label14.DataSource = mi_recordset
        Label14.DataField = "Consec"

        mi_recordset.Close
        Set mi_recordset = Nothing

        If Label14 = "" Then
            
            Grid2.RemoveItem n

            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next
        
        Else
            'On Error Resume Next
            'ist191009
            '            Query = "DELETE FROM TDetalleMuestras" & _
            '            " WHERE NoMuestra ='" & Text1 & "'" & _
            '            " AND Consec= " & n & ""
            
            Query = "Execute Eliminar100 "
            Query = Query & "'" & Text1 & "',"
            Query = Query & "" & n & ""
            
            '            mi_conexion.Execute Query, , adCmdText
            
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            Grid2.RemoveItem n

            Set mi_recordset = New ADODB.Recordset
            
            'ist191009
            '            Query = "SELECT Consec" & _
            '                    " FROM TDetalleMuestras" & _
            '                    " WHERE NoMuestra ='" & Text1 & "'" & _
            '                    " ORDER BY Consec"
            '            mi_recordset.ActiveConnection = mi_conexion
            '            mi_recordset.CursorLocation = adUseClient
            '            mi_recordset.CursorType = adOpenStatic
            '            mi_recordset.LockType = adLockReadOnly
            '            mi_recordset.Source = Query
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta643 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)

            Set Label15.DataSource = mi_recordset
            Label15.DataField = "Consec"

            m = 1

            While Not mi_recordset.EOF

                'Actualiza de nuevo los datos de la Tabla TPedXMod
                Set mi_comando = New ADODB.Command
                'On Error Resume Next
                'ist191009
                '                Query = "Update TDetalleMuestras" & _
                '                        " SET Consec=" & m & "" & _
                '                        " WHERE NoMuestra ='" & Text1.Text & "'" & _
                '                        " AND Consec=" & Label15 & ""
                        
                Query = "Execute Actualizar138 "
                Query = Query & "'" & Text1.Text & "',"
                Query = Query & "" & Label15 & ","
                Query = Query & "" & m & ""
                
                '                mi_comando.ActiveConnection = mi_conexion
                '                mi_comando.CommandText = Query
                '                mi_comando.CommandType = adCmdText
                '                mi_comando.Execute registro
                
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)

                m = m + 1
                mi_recordset.MoveNext

            Wend

            mi_recordset.Close
            Set mi_recordset = Nothing

            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next
            
        End If
        
        Grid2.ROW = Grid2.Rows - 1
        Grid2.col = 1
        Grid2.col = Grid2.col
        Grid2.ROW = Grid2.ROW
        Grid2.RowSel = Grid2.ROW
        Grid2.ColSel = Grid2.col
        
    Next

End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text2.Visible = False
    Text3.Visible = False
    Combo2.Visible = False
End Sub

'Private Sub Combo1_Change()
''Procedimiento que sirve para que a la hora de ir escribiendo & _
'vaya buscando la informacion en el combo
'    Dim i As Long, j As Long
'    Dim strPartial As String, strTotal As String
'
'    'Prevent processing as a result of changes from code
'    If m_bEditFromCode Then
'        m_bEditFromCode = False
'        Exit Sub
'    End If
'    With Combo1
'        'Lookup list item matching text so far
'        strPartial = .Text
'        i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)
'        'If match found, append unmatched characters
'        If i <> CB_ERR Then
'            'Get full text of matching list item
'            strTotal = .List(i)
'            'Compute number of unmatched characters
'            j = Len(strTotal) - Len(strPartial)
'            '
'            If j <> 0 Then
'                'Append unmatched characters to string
'                m_bEditFromCode = True
'                .SelText = Right$(strTotal, j)
'                'Select unmatched characters
'                .SelStart = Len(strPartial)
'                .SelLength = j
'            End If
'        Else
''            If Combo1.Visible = True Then
''                If Len(Combo1) <> 0 Then
''                Combo1.SelLength = Len(Combo1)
''                Combo1.SetFocus
''                Else
''                Combo1.SetFocus
''                End If
''            End If
'        End If
'    End With
'End Sub

Private Sub Combo1_Change()

    Dim Var As Long

    'Busca cadbusca en el combo definido por combohwnd
        
    If Combo1.Visible = False Then
        
        Var = SendMessage(Combo1.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo1))

        If Var >= 0 Then
            Combo1.ListIndex = Var
            Combo1.SelStart = 1
        Else
            Combo1.Text = ""
        End If

    Else
        
        If Len(Combo1.Text) > 15 Then
            
            Combo1.Text = Left$(Combo1.Text, 15)
            Combo1.SelStart = Len(Combo1.Text)
        
        Else
        
            'Procedimiento que sirve para que a la hora de ir escribiendo & _
             vaya buscando la informacion en el combo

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
                    End If

                Else
                
                End If

            End With

        End If
    End If

End Sub

Private Sub Combo1_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 13 Then
        EditKeyCode Grid2, Combo1, KeyCode, Shift
    End If
    
End Sub

Private Sub combo1_KeyPress(KeyAscii As Integer)
    'Si se Oprime la tecla Enter
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    
    ElseIf KeyAscii = 13 Then
        Grid2.SetFocus
    
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        'CONVERTIR A MAYUSCULAS
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Combo2_Change()

    Dim Var As Long

    'Busca cadbusca en el combo definido por combohwnd
        
    If Combo2.Visible = False Then
        
        Var = SendMessage(Combo2.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo2))

        If Var >= 0 Then
            Combo2.ListIndex = Var
            Combo2.SelStart = 1
        Else
            'Combo2.Text = ""
        End If

    Else
        
        If Len(Combo2.Text) > 15 Then
            
            Combo2.Text = Left$(Combo2.Text, 15)
            Combo2.SelStart = Len(Combo2.Text)
        
        Else
        
            'Procedimiento que sirve para que a la hora de ir escribiendo & _
             vaya buscando la informacion en el combo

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
                    End If

                Else
                
                End If

            End With

        End If
    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else
        EditKeyCode Grid2, Combo2, KeyCode, Shift
    End If

End Sub

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text2, KeyCode, Shift
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub Text3_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode Grid2, Text3, KeyCode, Shift
End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else
        KeyAscii = Asc(UCase(Chr(KeyAscii)))

        If KeyAscii <> 39 Then
          
        Else
            KeyAscii = 0
        End If
    End If
    
End Sub

Private Sub cmdAgregar_Click()

    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

        Dim NombreMuestra As String

        Dim NumeroConsec  As Integer, i As Integer
    
        'Añadir nuevo registro
        'Consulta para traer el ultimo numero & _
         que esta dado de alta y sumar uno mas

        Set mi_recordset = New ADODB.Recordset
    
        'ist191009
        '        Query = "SELECT NoMuestra" & _
        '        " FROM TMuestras" & _
        '        " ORDER BY NoMuestra"
        '
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenForwardOnly
        '            .LockType = adLockReadOnly
        '            .Source = Query
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta644", mi_conexion, mi_recordset, False, False)
        
        'Si no se ha dado de alta ninguno entonces se & _
         comienza en M-0001
        
        If Not mi_recordset.EOF Then
            mi_recordset.MoveLast
            
            NombreMuestra = Mid(Trim(mi_recordset("NoMuestra").value), 3)
            NumeroConsec = NombreMuestra + 1
            NombreMuestra = "M-" & Format(NumeroConsec, "0000")
            Text1 = NombreMuestra
        Else
            Text1 = "M-0001"
        End If
        
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "Cancelar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Cancelar"
        'Cambiar las propiedades de los controles
        Text1.Locked = False
        'dt1.Enabled = True
        Combo1.Locked = False
        
        If TextFecha <> "" Then
            If Not IsDate(TextFecha) Then
                TextFecha = ""
                dt1 = Date
            Else
                TextFecha = Format(TextFecha, "DD/MM/YYYY")
                dt1 = Format(TextFecha, "DD/MM/YYYY")
            End If

        Else
            dt1 = Date
        End If
        
        Combo1 = ""
        Grid2.Enabled = True
        TextFecha.Enabled = True
        Grid2.Clear
        CabeceraGrid
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        ' Mostrar los números en las filas
        For i = 1 To Grid2.Rows - 1
            Grid2.TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
        
        cmdBuscar.Enabled = False
        cmdModificar.Enabled = False
        cmdGuardar.Enabled = True
        cmdEliminar.Enabled = False
        cmdCerrar.Enabled = False
        cmdControles(0).Enabled = False
        cmdControles(1).Enabled = False
        cmdControles(2).Enabled = False
        cmdControles(3).Enabled = False
        Combo1.SetFocus
        
        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Menús de Casa") = vbYes Then
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture1.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        'Cambiar las propiedades de los controles
        OcultarControles
        Text1.Locked = True
        dt1.Enabled = False
        Combo1.Locked = True
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdModificar.Enabled = True
        cmdGuardar.Enabled = True
        cmdEliminar.Enabled = True
        cmdCerrar.Enabled = True
        cmdControles(0).Enabled = True
        cmdControles(1).Enabled = True
        cmdControles(2).Enabled = True
        cmdControles(3).Enabled = True
        Text1.Text = ""
        Text2.Text = ""
        Text3.Text = ""
        Combo1.Text = ""
        Combo2.Text = ""
        TextFecha.Enabled = False
        Grid2.Clear
        Grid2.Enabled = False
        
        'realizar la consulta para buscar a alguna muestra
        Set mi_recordset = New ADODB.Recordset
    
        'ist191009
        '        With mi_recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
        '            " FROM TMuestras" & _
        '            " ORDER BY NoMuestra"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute Consulta645", mi_conexion, mi_recordset, False, False)
    
        If mi_recordset.RecordCount > 0 Then
            'Entrar al procedimiento
            llenadatos
            mi_recordset.Close
            Set mi_recordset = Nothing
            'Realiza la cabecera del grid
            Grid2.Clear
            CabeceraGrid
            'Llena los datos de grid
            CargaGrid2
            
            Grid4.Clear
            CabeceraGrid4
            'Cambiar las propiedades de los controles
            Text1.Locked = True
            dt1.Enabled = False
            Combo1.Locked = True
            Grid2.Enabled = False
            cmdAgregar.Enabled = True
            cmdBuscar.Enabled = True
            cmdModificar.Enabled = True
            cmdGuardar.Enabled = False
            cmdEliminar.Enabled = True
            cmdCerrar.Enabled = True
            TextFecha.Enabled = False
        Else
            mi_recordset.Close
            Set mi_recordset = Nothing
            'Realiza la cabecera del grid
            Grid2.Clear
            CabeceraGrid
            Grid4.Clear
            CabeceraGrid4
            'Cambiar las propiedades de los controles
            Text1.Locked = True
            dt1.Enabled = False
            Combo1.Locked = True
            Grid2.Enabled = False
            cmdAgregar.Enabled = True
            cmdBuscar.Enabled = True
            cmdModificar.Enabled = True
            cmdGuardar.Enabled = False
            cmdEliminar.Enabled = True
            cmdCerrar.Enabled = True
            Text1 = ""
            Text2 = ""
            Text3 = ""
            dt1 = Date
            Combo1 = ""
            Combo2 = ""
            TextFecha.Enabled = False
        End If
    End If

End Sub

Private Sub cmdModificar_Click()

    If Text1.Text <> "" Then

        'Si el boton de modificar no dice Cancelar
        If Left(cmdModificar.Caption, 10) = "&Modificar" Then
            'Se cambiar de nombre este botón y la imagen
            cmdModificar.Caption = "Cancelar"
            cmdModificar.Picture = Picture3.Picture
            cmdModificar.ToolTipText = "Cancelar"
            'Cambiar las propiedades de los controles
            Text1.Locked = False
            'dt1.Enabled = True
            Combo1.Locked = False
            Grid2.Enabled = True
            cmdAgregar.Enabled = False
            cmdBuscar.Enabled = False
            cmdGuardar.Enabled = True
            cmdEliminar.Enabled = False
            TextFecha.Enabled = True
            cmdCerrar.Enabled = False
            cmdControles(0).Enabled = False
            cmdControles(1).Enabled = False
            cmdControles(2).Enabled = False
            cmdControles(3).Enabled = False
            Combo1.SetFocus
    
            'Si se desea Cancelar se cambian las propiedades de los controles
        ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Uniformes Altima") = vbYes Then
            'Se cambiar de nombre este botón y la imagen
            cmdModificar.Caption = "&Modificar"
            cmdModificar.Picture = Picture2.Picture
            cmdModificar.ToolTipText = "Modificar un Registro"
            'Cambiar las propiedades de los controles
            Text1.Locked = True
            dt1.Enabled = False
            Combo1.Locked = True
            cmdAgregar.Enabled = True
            cmdBuscar.Enabled = True
            cmdModificar.Enabled = True
            cmdGuardar.Enabled = True
            cmdEliminar.Enabled = True
            cmdCerrar.Enabled = True
            TextFecha.Enabled = False
            cmdControles(0).Enabled = True
            cmdControles(1).Enabled = True
            cmdControles(2).Enabled = True
            cmdControles(3).Enabled = True
            OcultarControles
            Text1.Text = ""
            Text2.Text = ""
            Text3.Text = ""
            Combo1.Text = ""
            Combo2.Text = ""
            Grid2.Clear
            Grid2.Enabled = False
            
            'realizar la consulta para buscar a alguna muestra
            Set mi_recordset = New ADODB.Recordset
        
            'ist191009
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenStatic
            '                .LockType = adLockOptimistic
            '                .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
            '                " FROM TMuestras" & _
            '                " ORDER BY NoMuestra"
            '                .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Consulta646", mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.RecordCount > 0 Then
                'Entrar al procedimiento
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                'Realiza la cabecera del grid
                Grid2.Clear
                CabeceraGrid
                'Llena los datos de grid
                CargaGrid2
                
                Grid4.Clear
                CabeceraGrid4
                'Cambiar las propiedades de los controles
                Text1.Locked = True
                dt1.Enabled = False
                Combo1.Locked = True
                Grid2.Enabled = False
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = True
                cmdModificar.Enabled = True
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = True
                cmdCerrar.Enabled = True
                TextFecha.Enabled = False
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
                'Realiza la cabecera del grid
                Grid2.Clear
                CabeceraGrid
                Grid4.Clear
                CabeceraGrid4
                'Cambiar las propiedades de los controles
                Text1.Locked = True
                dt1.Enabled = False
                Combo1.Locked = True
                Grid2.Enabled = False
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = True
                cmdModificar.Enabled = True
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = True
                cmdCerrar.Enabled = True
                TextFecha.Enabled = False
                Text1 = ""
                Text2 = ""
                Text3 = ""
                dt1 = Date
                Combo1 = ""
                Combo2 = ""
            End If
        End If

    Else
        MsgBox "No hay registros para modificar", vbCritical, "Uniformes Altima"
    End If

End Sub

Private Sub cmdGuardar_Click()

    Dim registro As Integer, i As Integer
    
    If Combo2.Visible = True Then
        If Combo2.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo2.Text
        End If
    
    ElseIf Text2.Visible = True Then

        If Text2.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text2.Text
        End If
    
    ElseIf Text3.Visible = True Then

        If Text3.Text = "" Then
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
        Else
            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text3.Text
        End If
        
    End If
    
    'Entrar al evento
    OcultarControles
    
    If dt1 = "" Then
        MsgBox "Proporcione la Fecha de entrega", vbInformation + vbOKOnly, "Uniformes Altima"

        'dt1.SetFocus
        Exit Sub
       
    ElseIf Combo1.Text = "" Then
        MsgBox "Proporcione el Modelo", vbInformation + vbOKOnly, "Uniformes Altima"
        Combo1.SetFocus

        Exit Sub
    
    ElseIf Grid2.TextMatrix(1, 1) = "" Or Grid2.TextMatrix(1, 2) = "" Or Grid2.TextMatrix(1, 3) = "" Then
        MsgBox "La tabla de Muestras debe tener al menos un registro para guardar. " & vbCrLf & "Llena los campos de la fila 1 o si lo prefieres Cancela la captura de la muestra", vbInformation + vbOKOnly

        Exit Sub
    
    Else

        'Si el botón Agregar esta editable
        If cmdAgregar.Enabled = True Then
            
            If TextFecha.Text = "" Then
                MsgBox "Proporcione la fecha de entrega", vbInformation + vbOKOnly, "Uniformes Altima"
                TextFecha.SetFocus

                Exit Sub

            End If
            
            'Procedimiento para saber si las filas del grid2 & _
             han sido llenado correctamente

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                        If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                            Exit Sub

                        Else
                            Grid2.RemoveItem i

                            'Actualizamos el grid2
                            ' Mostrar los números en las filas
                            Dim m As Integer

                            For m = 1 To Grid2.Rows - 1

                                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                                    Grid2.TextMatrix(m, 0) = m
                                End If

                            Next

                            Grid2.ROW = Grid2.Rows - 1
                            Grid2.col = 1
                            Grid2.col = Grid2.col
                            Grid2.ROW = Grid2.ROW
                            Grid2.RowSel = Grid2.ROW
                            Grid2.ColSel = Grid2.col
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla CTRL + S, despues vuelve a guardar los datos", vbInformation

                            Exit Sub

                        End If
                    End If
                End If

            Next i
            
            'Consulta para saber si la muestra no ha sido & _
             dado de alta
            Set mi_recordset = New ADODB.Recordset

            'ist191009
            '            Query = "SELECT NoMuestra" & _
            '            " FROM TMuestras" & _
            '            " WHERE NoMuestra ='" & Text1.Text & "'"
            '
            '            mi_recordset.ActiveConnection = mi_conexion
            '            mi_recordset.CursorLocation = adUseClient
            '            mi_recordset.CursorType = adOpenForwardOnly
            '            mi_recordset.LockType = adLockReadOnly
            '            mi_recordset.Source = Query
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta647 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)

            Set Label11.DataSource = mi_recordset
            Label11.DataField = "NoMuestra"
            
            mi_recordset.Close
            Set mi_recordset = Nothing

            'Si no hay registro dado de alta
            If Label11 = "" Then
                'Comando para insertar
                Set mi_comando = New ADODB.Command
                'On Error Resume Next
                'ist191009
                '                Query = "INSERT INTO TMuestras(NoMuestra" & _
                '                ", Modelo, FechaEntrega)" & _
                '                " VALUES('" & Text1.Text & "'" & _
                '                ",'" & Combo1.Text & "'" & _
                '                ",'" & dt1.Value & "')"
                
                Query = "Execute Agregar101 "
                Query = Query & "'" & Text1.Text & "',"
                Query = Query & "'" & Combo1.Text & "',"
                Query = Query & "'" & Format(dt1.value, "yyyymmdd") & "'"
                
                '                mi_comando.ActiveConnection = mi_conexion
                '                mi_comando.CommandText = Query
                '                mi_comando.CommandType = adCmdText
                '                mi_comando.Execute registro
                
                registro = 0
                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                'Se cierra el Comando
                Set mi_comando = Nothing
                
                'Comando para insertar
                Set mi_comando = New ADODB.Command

                For i = 1 To Grid2.Rows - 1

                    'On Error Resume Next
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        'ist191009
                        '                    Query = "INSERT INTO TDetalleMuestras(NoMuestra" & _
                        '                    ", Consec, Tela, Cantidad, Tallas)" & _
                        '                    " VALUES('" & Text1.Text & "'" & _
                        '                    "," & Grid2.TextMatrix(i, 0) & "" & _
                        '                    ",'" & Grid2.TextMatrix(i, 1) & "'" & _
                        '                    "," & Grid2.TextMatrix(i, 2) & "" & _
                        '                    ",'" & Grid2.TextMatrix(i, 3) & "')"
                    
                        Query = "Execute Agregar102 "
                        Query = Query & "'" & Text1.Text & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "'"
                    
                        '                    mi_comando.ActiveConnection = mi_conexion
                        '                    mi_comando.CommandText = Query
                        '                    mi_comando.CommandType = adCmdText
                        '                    mi_comando.Execute registro
                    
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    End If

                Next
                
                'Se cierra el Comando
                Set mi_comando = Nothing
                
                If registro > 0 Then
                    MsgBox "El registro se ha insertado", vbInformation + vbOKOnly, "Uniformes Altima"
                    cmdAgregar.Caption = "&Agregar"
                    cmdAgregar.Picture = Picture1.Picture
                    cmdAgregar.ToolTipText = "Agregar un Registro"
                End If

            Else
                'La muestra ya esta dada de alta
                MsgBox "El registro ya existe, no se puede guardar", vbCritical, "Uniformes Altima"
            End If

        Else
            
            'Procedimiento para que la fila del & _
             grid2 este llenada correctamente

            For i = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Then
                        If MsgBox("La Fila " & i & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                            Exit Sub

                        Else
                            Eliminafilas (i)
                            Grid2.ROW = Grid2.Rows - 1
                            Grid2.col = 1
                            Grid2.col = Grid2.col
                            Grid2.ROW = Grid2.ROW
                            Grid2.RowSel = Grid2.ROW
                            Grid2.ColSel = Grid2.col
                            MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla CTRL + S, despues vuelve a guardar los datos", vbInformation

                            Exit Sub

                        End If
                    End If
                End If

            Next i
            
            'si el botón Modificar esta editable
            'Comando para actualizar
            Set mi_comando = New ADODB.Command
            'On Error Resume Next
            'ist191009
            '            Query = "UPDATE TMuestras" & _
            '            " SET Modelo ='" & Combo1.Text & "'" & _
            '            ", FechaEntrega='" & dt1 & "'" & _
            '            " WHERE NoMuestra ='" & Text1 & "'"
            
            Query = "Execute Actualizar139 "
            Query = Query & "'" & Text1 & "',"
            Query = Query & "'" & Combo1.Text & "',"
            Query = Query & "'" & Format(dt1, "yyyymmdd") & "'"
            
            '            mi_comando.ActiveConnection = mi_conexion
            '            mi_comando.CommandText = Query
            '            mi_comando.CommandType = adCmdText
            '            mi_comando.Execute registro
            
            registro = 0
            Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)

            Set mi_comando = Nothing
            
            'Entra al procedimiento
            llenaGrid4
            
            Grid4.Rows = Grid4.Rows
            
            'Se abre el comando
            Set mi_comando = New ADODB.Command
            
            'Ciclo para actualizar
            For i = 1 To Grid2.Rows - 1

                If Grid4.Rows > i Then

                    'Comando que actualiza un registro
                    'On Error Resume Next
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                        'ist191009
                        '                    Query = "UPDATE TDetalleMuestras" & _
                        '                    " SET Tela='" & Grid2.TextMatrix(i, 1) & "'" & _
                        '                    ", Cantidad=" & Grid2.TextMatrix(i, 2) & "" & _
                        '                    ", Tallas='" & Grid2.TextMatrix(i, 3) & "'" & _
                        '                    " WHERE NoMuestra ='" & Text1.Text & "'" & _
                        '                    " AND Consec=" & Grid4.TextMatrix(i, 0) & "" & _
                        '                    " AND Tela='" & Grid4.TextMatrix(i, 1) & "'" & _
                        '                    " AND Cantidad=" & Grid4.TextMatrix(i, 2) & "" & _
                        '                    " AND Tallas='" & Grid4.TextMatrix(i, 3) & "'"
                    
                        Query = "Execute Actualizar140 "
                        Query = Query & "'" & Text1.Text & "',"
                        Query = Query & "" & Grid4.TextMatrix(i, 0) & ","
                        Query = Query & "'" & Grid4.TextMatrix(i, 1) & "',"
                        Query = Query & "" & Grid4.TextMatrix(i, 2) & ","
                        'Query = Query & "'" & Grid4.TextMatrix(i, 3) & "',"
                        Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "'"
                    
                        '                    With mi_comando
                        '                        .ActiveConnection = mi_conexion
                        '                        .CommandText = Query
                        '                        .CommandType = adCmdText
                        '                    End With
                        '                    mi_comando.Execute registro
                    
                        registro = 0
                        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    End If

                Else

                    'Comando que inserta un registro
                    'On Error Resume Next
                    If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                    
                        'ist191009
                        '                    Query = "INSERT INTO TDetalleMuestras(NoMuestra" & _
                        '                    ", Consec, Tela, Cantidad, Tallas)" & _
                        '                    " VALUES('" & Text1.Text & "'" & _
                        '                    "," & Grid2.TextMatrix(i, 0) & "" & _
                        '                    ",'" & Grid2.TextMatrix(i, 1) & "'" & _
                        '                    "," & Grid2.TextMatrix(i, 2) & "" & _
                        '                    ",'" & Grid2.TextMatrix(i, 3) & "')"
                    
                        Query = "Execute Agregar103 "
                        Query = Query & "'" & Text1.Text & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 0) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 1) & "',"
                        Query = Query & "" & Grid2.TextMatrix(i, 2) & ","
                        Query = Query & "'" & Grid2.TextMatrix(i, 3) & "'"
                    
                        '                    With mi_comando
                        '                        .ActiveConnection = mi_conexion
                        '                        .CommandText = Query
                        '                        .CommandType = adCmdText
                        '                    End With
                        '                    mi_comando.Execute registro
                    
                        registro = 0
                        Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    End If
                End If

            Next i
            
            'Se cierra el comando
            Set mi_comando = Nothing
            
            If registro > 0 Then
                MsgBox "El registro se ha actualizado", vbInformation + vbOKOnly, "Menús de Casa"
                cmdModificar.Caption = "&Modificar"
                cmdModificar.Picture = Picture2.Picture
                cmdModificar.ToolTipText = "Modificar un Registro"
            End If
        End If
    End If

    'realizar la consulta para buscar a alguna muestra
    Set mi_recordset = New ADODB.Recordset

    'ist191009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
    '        " FROM TMuestras" & _
    '        " ORDER BY NoMuestra"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta648", mi_conexion, mi_recordset, False, False)

    'Busca el registro del text1
    mi_recordset.Find "NoMuestra='" & Trim(Text1.Text) & "'"

    'Entra al procedimiento
    llenadatos
    mi_recordset.Close
    Set mi_recordset = Nothing

    Grid2.Clear
    CabeceraGrid
    CargaGrid2
    Grid4.Clear
    CabeceraGrid4
    'se cambian las propiedades de los controles
    Text1.Locked = True
    dt1.Enabled = False
    Combo1.Locked = True
    TextFecha.Enabled = False
    Grid2.Enabled = False
    cmdAgregar.Enabled = True
    cmdBuscar.Enabled = True
    cmdModificar.Enabled = True
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = True
    cmdCerrar.Enabled = True
    cmdControles(0).Enabled = True
    cmdControles(1).Enabled = True
    cmdControles(2).Enabled = True
    cmdControles(3).Enabled = True
End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m   As Integer

    Dim rst As ADODB.Recordset

    'Elimina el registro de la tabla TPedXMod
    On Error Resume Next
    
    'ist191009
    '    Query = "DELETE FROM TDetalleMuestras" & _
    '            " WHERE NoMuestra ='" & Text1 & "'" & _
    '            " AND Consec=" & Grid2.TextMatrix(i, 0) & ""
    
    Query = "Execute Eliminar101 "
    Query = Query & "'" & Text1 & "',"
    Query = Query & "" & Grid2.TextMatrix(i, 0) & ""
    
    '    mi_conexion.Execute Query, , adCmdText
    
    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
        
    'Se borra el registro del grid2
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    
    'Consulta para actualizar los consecutivos de TDetalleMuestras
    Set rst = New ADODB.Recordset

    'ist191009
    '    Query = "SELECT Consec" & _
    '            " FROM TDetalleMuestras" & _
    '            " WHERE NoMuestra ='" & Text1 & "'" & _
    '            " ORDER BY Consec"
    '    rst.ActiveConnection = mi_conexion
    '    rst.CursorLocation = adUseClient
    '    rst.CursorType = adOpenStatic
    '    rst.LockType = adLockReadOnly
    '    rst.Source = Query
    '    rst.Open Options:=adCmdText
    
    Call usersesion.Consulta("Execute Consulta649 '" & Text1 & "'", mi_conexion, rst, False, False)
    
    Set Label16.DataSource = rst
    Label16.DataField = "Consec"
        
    m = 1
    
    While Not rst.EOF
        
        'Actualiza de nuevo los datos de la Tabla TdetalleMuestras
        Set mi_comando = New ADODB.Command
        'On Error Resume Next
        'ist191009
        '        Query = "Update TDetalleMuestras" & _
        '                " SET Consec=" & m & "" & _
        '                " WHERE NoMuestra ='" & Text1.Text & "'" & _
        '                " AND Consec=" & Label16 & ""
        
        Query = "Execute Actualizar141 "
        Query = Query & "'" & Text1.Text & "',"
        Query = Query & "" & Label16 & ","
        Query = Query & "" & m & ""
        
        '        mi_comando.ActiveConnection = mi_conexion
        '        mi_comando.CommandText = Query
        '        mi_comando.CommandType = adCmdText
        '        mi_comando.Execute registro
        
        registro = 0
        Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
        
        m = m + 1
        rst.MoveNext

    Wend
    
    rst.Close
    Set rst = Nothing
    
    'Actualizamos el grid2
    ' Mostrar los números en las filas
    For m = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
            Grid2.TextMatrix(m, 0) = m
        End If

    Next
    
End Sub

Private Sub cmdControles_Click(Index As Integer)
    'De acuerdo al control que se este seleccionando
    'Entra al procedimiento
    MoverRegistro (Index)

    If mi_recordset.RecordCount > 0 Then
        'Entrar al procedimiento
        llenadatos
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        Grid2.Clear
        'Realiza la cabecera del grid
        CabeceraGrid
        'Llena los datos de grid
        CargaGrid2
        
        'Cambiar las propiedades de los controles
        Text1.Locked = True
        dt1.Enabled = False
        Combo1.Locked = True
        Grid2.Enabled = False
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdModificar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = True
        cmdCerrar.Enabled = True
        TextFecha.Enabled = False
        'Text2.SetFocus
    Else
        mi_recordset.Close
        Set mi_recordset = Nothing
        'Realiza la cabecera del grid
        Grid2.Clear
        CabeceraGrid
        'Cambiar las propiedades de los controles
        Text1.Locked = True
        dt1.Enabled = False
        Combo1.Locked = True
        TextFecha.Enabled = False
        Text1 = ""
        dt1 = Date
        Combo1 = ""
        cmdAgregar.Enabled = True
        cmdBuscar.Enabled = True
        cmdModificar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = True
        cmdCerrar.Enabled = True
    End If

End Sub

Public Sub MoverRegistro(ByVal Button As Integer)

    'realizar la consulta para buscar a alguna muestra
    Set mi_recordset = New ADODB.Recordset

    'ist191009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
    '        " FROM TMuestras" & _
    '        " ORDER BY NoMuestra"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta650", mi_conexion, mi_recordset, False, False)

    'Busca el registro del text1
    mi_recordset.Find "NoMuestra='" & Trim(Text1.Text) & "'"

    If mi_recordset.RecordCount = 0 Then Exit Sub 'si es 0 sale del procedimiento

    'De acuerdo al botón
    Select Case Button

        Case 0: mi_recordset.MoveFirst 'mueve al primer registro existente

        Case 1: mi_recordset.MovePrevious: If mi_recordset.BOF Then mi_recordset.MoveFirst 'mueve al anterior registro existente

        Case 2: mi_recordset.MoveNext: If mi_recordset.EOF Then mi_recordset.MoveLast 'mueve al siguiente registro existente

        Case 3: mi_recordset.MoveLast 'mueve al ultimo registro existente
    End Select

End Sub

Private Sub cmdEliminar_Click()
    
    If Text1 <> "" Then
        If MsgBox("¿Esta seguro que desea eliminar el registro?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        
            OcultarControles
        
            'Elimina primero los registros de la tabla TDetalleMuestras
            On Error Resume Next

            'ist191009
            '            Query = "DELETE FROM TDetalleMuestras" & _
            '                    " WHERE NoMuestra = '" & Text1 & "'"
            
            Query = "Execute Eliminar102 '" & Text1 & "'"
            
            '            mi_conexion.Execute Query, registro, adCmdText
            
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            'Elimina los registros de TPersonal
            On Error Resume Next

            'ist191009
            '            Query = "DELETE FROM TMuestras" & _
            '                    " WHERE NoMuestra = '" & Text1 & "'"
                    
            Query = "Execute Eliminar103 '" & Text1 & "'"
                    
            '            mi_conexion.Execute Query, registro, adCmdText
            
            Set mi_comando = New ADODB.Command
            registro = 0
            Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
            If registro > 0 Then
                MsgBox "El Registro ha sido borrado de la bd", vbInformation, "Uniformes Altima"
                
                'Cambiar las propiedades de los controles
                Text1.Locked = True
                dt1.Enabled = False
                Combo1.Locked = True
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = True
                cmdModificar.Enabled = True
                cmdGuardar.Enabled = True
                cmdEliminar.Enabled = True
                cmdCerrar.Enabled = True
                cmdControles(0).Enabled = True
                cmdControles(1).Enabled = True
                cmdControles(2).Enabled = True
                cmdControles(3).Enabled = True
                Text1.Text = ""
                Text2.Text = ""
                Text3.Text = ""
                Combo1.Text = ""
                Combo2.Text = ""
                Grid2.Clear
                Grid2.Enabled = False
                
                'realizar la consulta para buscar a alguna muestra
                Set mi_recordset = New ADODB.Recordset
            
                'ist191009
                '                With mi_recordset
                '                    .ActiveConnection = mi_conexion
                '                    .CursorLocation = adUseClient
                '                    .CursorType = adOpenStatic
                '                    .LockType = adLockOptimistic
                '                    .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
                '                    " FROM TMuestras" & _
                '                    " ORDER BY NoMuestra"
                '                    .Open Options:=adCmdText
                '                End With
                
                Call usersesion.Consulta("Execute Consulta651", mi_conexion, mi_recordset, False, False)
            
                If mi_recordset.RecordCount > 0 Then
                    'Entrar al procedimiento
                    llenadatos
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    'Realiza la cabecera del grid
                    Grid2.Clear
                    CabeceraGrid
                    'Llena los datos de grid
                    CargaGrid2
                    
                    Grid4.Clear
                    CabeceraGrid4
                    'Cambiar las propiedades de los controles
                    Text1.Locked = True
                    dt1.Enabled = False
                    Combo1.Locked = True
                    Grid2.Enabled = False
                    cmdAgregar.Enabled = True
                    cmdBuscar.Enabled = True
                    cmdModificar.Enabled = True
                    cmdGuardar.Enabled = False
                    cmdEliminar.Enabled = True
                    cmdCerrar.Enabled = True
                    TextFecha.Enabled = False
                Else
                    mi_recordset.Close
                    Set mi_recordset = Nothing
                    'Realiza la cabecera del grid
                    Grid2.Clear
                    CabeceraGrid
                    Grid4.Clear
                    CabeceraGrid4
                    'Cambiar las propiedades de los controles
                    Text1.Locked = True
                    dt1.Enabled = False
                    Combo1.Locked = True
                    Grid2.Enabled = False
                    cmdAgregar.Enabled = True
                    cmdBuscar.Enabled = True
                    cmdModificar.Enabled = True
                    cmdGuardar.Enabled = False
                    cmdEliminar.Enabled = True
                    cmdCerrar.Enabled = True
                    TextFecha.Enabled = False
                    Text1 = ""
                    Text2 = ""
                    Text3 = ""
                    dt1 = Date
                    Combo1 = ""
                    Combo2 = ""
                End If
            End If
        End If

    Else
        MsgBox "No hay Registros que eliminar", vbCritical, "Uniformes Altima"
    End If

End Sub

Private Sub cmdBuscar_Click()
        
    'realizar la consulta para buscar a alguna muestra
    Set mi_recordset = New ADODB.Recordset

    'ist191009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenStatic
    '        .LockType = adLockOptimistic
    '        .Source = "SELECT NoMuestra" & _
    '        " FROM TMuestras" & _
    '        " ORDER BY NoMuestra"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute Consulta652", mi_conexion, mi_recordset, False, False)

    If mi_recordset.RecordCount > 1 Then
        
        'Se hereda la conexion al formulario de busqueda avanzada
        'ist10909 NameConecction = "\\Unialtima\BASE\ALTIMA.mdb"
        NameConecction = Path_BD
            
        Dim fbamuestra As BAMuestras

        Set fbamuestra = New BAMuestras
        'llama la pantalla del busqueda avanzada
        Call fbamuestra.Cargar(NameConecction)
    
        Label13 = NameConecction
        Set fbamuestra = Nothing

        If Label13 = "1" Then
        
        ElseIf Label13 <> "" Then
        
            'realizar la consulta para buscar a alguna muestra
            Set mi_recordset = New ADODB.Recordset
        
            'ist191009
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenStatic
            '                .LockType = adLockOptimistic
            '                .Source = "SELECT NoMuestra, Modelo, Fechaentrega" & _
            '                " FROM TMuestras" & _
            '                " WHERE NoMuestra='" & Label13 & "'" & _
            '                " ORDER BY NoMuestra"
            '                .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute Consulta653 '" & Label13 & "'", mi_conexion, mi_recordset, False, False)
        
            If mi_recordset.RecordCount > 0 Then
                'Entrar al procedimiento
                llenadatos
                mi_recordset.Close
                Set mi_recordset = Nothing
                'Realiza la cabecera del grid
                Grid2.Clear
                CabeceraGrid
                'Llena los datos de grid
                CargaGrid2
                
                Grid4.Clear
                CabeceraGrid4
                'Cambiar las propiedades de los controles
                Text1.Locked = True
                dt1.Enabled = False
                Combo1.Locked = True
                Grid2.Enabled = False
                cmdAgregar.Enabled = True
                cmdBuscar.Enabled = True
                cmdModificar.Enabled = True
                cmdGuardar.Enabled = False
                TextFecha.Enabled = False
                cmdEliminar.Enabled = True
                cmdCerrar.Enabled = True
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
                MsgBox "No existe la muestra que deseas buscar.", vbCritical, "Uniformes Altima"
            End If

        Else
            MsgBox "No seleccionaste ningúna muestra de la busqueda ó No existe la muestra." & vbCrLf & vbCrLf & "Vuelve a buscar y selecciona el No. de muestra del combo.", vbInformation + vbOKOnly, "Uniformes Altima"
        End If

    Else
        MsgBox "No existen mas muestras para buscar.", vbCritical, "Uniformes Altima"
    End If

End Sub

Private Sub TextFecha_LostFocus()

    If TextFecha <> "" Then
        If Not IsDate(TextFecha) Then
            'MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            TextFecha.SetFocus
            'nohay = 1
            '            If TextFecha.Visible = True Then
            '                KeepFocus = True
            '            End If
            
        Else
            TextFecha = Format(TextFecha, "DD/MM/YYYY")
            dt1 = Format(TextFecha, "DD/MM/YYYY")
            'nohay = 0
        End If
    End If

End Sub

Private Sub textFecha_MouseDown(Button As Integer, _
                                Shift As Integer, _
                                x As Single, _
                                y As Single)
    MonthView_txt_StartDate_mmddyyyy.Visible = False
End Sub

Private Sub textFecha_MouseMove(Button As Integer, _
                                Shift As Integer, _
                                x As Single, _
                                y As Single)
    MonthView_txt_StartDate_mmddyyyy.Visible = True
End Sub

Private Sub MonthView_txt_StartDate_mmddyyyy_dblClick()
    TextFecha = MonthView_txt_StartDate_mmddyyyy.value
    MonthView_txt_StartDate_mmddyyyy.Visible = False
    TextFecha.SetFocus
End Sub

Private Sub textFecha_Validate(KeepFocus As Boolean)

    ' nohay = 0
    If TextFecha <> "" Then
        If Not IsDate(TextFecha) Then
            MsgBox "Debes ingresar una fecha en formato DD/MM/AAAA", vbCritical, "Uniformes Altima"
            TextFecha.SetFocus

            'nohay = 1
            If TextFecha.Visible = True Then
                KeepFocus = True
            End If
            
        Else
            TextFecha = Format(TextFecha, "DD/MM/YYYY")
            dt1 = Format(TextFecha, "DD/MM/YYYY")
            'nohay = 0
        End If
    End If

End Sub

Private Sub dt1_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    MonthView_txt_StartDate_mmddyyyy.Visible = False
End Sub

Private Sub MonthView_txt_StartDate_mmddyyyy_MouseMove(Button As Integer, _
                                                       Shift As Integer, _
                                                       x As Single, _
                                                       y As Single)
    'MonthView_txt_StartDate_mmddyyyy.SetFocus
End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    mi_conexion.Close
    Unload Me
End Sub
