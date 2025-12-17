VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form BUSQUEDA_AVANZADA 
   Appearance      =   0  'Flat
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Consulta de Modelos dados de baja "
   ClientHeight    =   5010
   ClientLeft      =   1185
   ClientTop       =   1605
   ClientWidth     =   9135
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   700
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   ForeColor       =   &H00C0C0C0&
   Icon            =   "frmbusquedamodXfecha.frx":0000
   LinkTopic       =   "Form3"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5010
   ScaleWidth      =   9135
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      BackColor       =   &H80000000&
      Height          =   285
      Left            =   5040
      TabIndex        =   0
      Top             =   960
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc Quno 
      Height          =   330
      Left            =   6720
      Top             =   960
      Visible         =   0   'False
      Width           =   1815
      _ExtentX        =   3201
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   $"frmbusquedamodXfecha.frx":030A
      OLEDBString     =   $"frmbusquedamodXfecha.frx":0394
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"frmbusquedamodXfecha.frx":041E
      Caption         =   "Quno"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin VB.Frame PnBotones 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   6480
      TabIndex        =   2
      Top             =   0
      Width           =   2295
      Begin VB.CommandButton CoSgtes 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Sgte"
         Height          =   735
         Left            =   120
         MouseIcon       =   "frmbusquedamodXfecha.frx":04D0
         MousePointer    =   99  'Custom
         Picture         =   "frmbusquedamodXfecha.frx":07DA
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   160
         Width           =   855
      End
      Begin VB.CommandButton CoCancelar 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Cancelar"
         Height          =   735
         Left            =   1200
         MouseIcon       =   "frmbusquedamodXfecha.frx":0AE4
         MousePointer    =   99  'Custom
         Picture         =   "frmbusquedamodXfecha.frx":0DEE
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   160
         Width           =   975
      End
   End
   Begin VB.Frame FrGrilla 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   3615
      Left            =   120
      TabIndex        =   1
      Top             =   1320
      Width           =   8895
      Begin MSDataGridLib.DataGrid GrQuery 
         Bindings        =   "frmbusquedamodXfecha.frx":10F8
         Height          =   3255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   5741
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
         BackColor       =   -2147483648
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   3
         BeginProperty Column00 
            DataField       =   "Modelo"
            Caption         =   "      Modelo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   13322
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Descripcion"
            Caption         =   "                          Descripción"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "Fecha_de_Baja"
            Caption         =   "      Fecha_de_Baja"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   3082
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            BeginProperty Column00 
               Alignment       =   2
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               ColumnWidth     =   4500.284
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               ColumnWidth     =   2234.835
            EndProperty
         EndProperty
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmbusquedamodXfecha.frx":110B
      Top             =   0
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "MODELOS DADOS DE BAJA"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2280
      TabIndex        =   10
      Top             =   120
      Width           =   3975
   End
   Begin VB.Label Label4 
      BackColor       =   &H80000000&
      DataField       =   "Fecha_de_Baja"
      DataSource      =   "Quno"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   960
      Width           =   1095
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Modelos que comienzan con:"
      Height          =   255
      Left            =   2400
      TabIndex        =   7
      Top             =   960
      Width           =   2535
   End
   Begin VB.Label Label2 
      BackColor       =   &H80000000&
      DataField       =   "Modelo"
      DataSource      =   "Quno"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      BackColor       =   &H80000000&
      DataField       =   "Descripcion"
      DataSource      =   "Quno"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   600
      Width           =   1815
   End
End
Attribute VB_Name = "BUSQUEDA_AVANZADA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************* PROGRAMA BUSQUEDA AVANZADA *******************************'
'********************************************************************************'
'Descripción: Programa para poder buscar todas aquellas prendas que ya esten
'             dadas de baja por la empresa, aunque no han sido borradas de la bd
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Dim CRITERIO As String

Dim Greg     As Integer

Private Sub CoCancelar_Click()
    'Descargar la ventana
    Unload Me
End Sub

Private Sub CoSgtes_Click()
    'Siguiente registro
    Quno.Recordset.MoveLast
    Text1 = Quno.Recordset(0)

    'Consulta para mover a los siguientes 12 registros
    'ist121009
    'CRITERIO = "SELECT  TOP 12 NoPrenda AS Modelo, DesPrenda AS Descripcion, FechaBaja AS Fecha_de_Baja " & _
    '                     "  FROM TPrendas " & _
    '                     " WHERE (NoPrenda >='" & Text1 & "') AND  (((TPrendas.FechaBaja) Not Like 0)) ORDER BY NoPrenda"
                     
    CRITERIO = "Execute Consulta148 '" & Text1 & "'"
    Quno.RecordSource = CRITERIO
    Quno.Refresh
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    'Provider=SQLOLEDB.1;Data Source=192.168.0.241\Altima;Network Library=DBMSSOCN;Initial Catalog=Altima;User ID=sa;Password=admin@sql123;
    Quno.ConnectionString = Cad_Conexion_DB 'ist141009
    Quno.RecordSource = "Execute Consulta258" 'ist141009
End Sub

Private Sub GrQuery_DblClick()
    Text1 = Quno.Recordset(0)
End Sub

Private Sub Text1_Change()

    Dim CRITERIO As String

    Dim mensaje  As String

    Greg = 12
    'Consulta para buscar en los siguientes 12 registros
    'ist121009
    'CRITERIO = "SELECT  TOP 12 NoPrenda AS Modelo, DesPrenda AS Descripcion, FechaBaja AS Fecha_de_Baja " & _
    '                     "  FROM TPrendas " & _
    '                     " WHERE (NoPrenda LIKE '" & Text1 & "%') AND  (((TPrendas.FechaBaja) Not Like 0)) ORDER BY NoPrenda"

    CRITERIO = "Execute Consulta149 '" & Text1 & "'"
    Quno.RecordSource = CRITERIO
    Quno.Refresh

End Sub
