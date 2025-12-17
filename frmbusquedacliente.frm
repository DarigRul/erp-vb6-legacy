VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form BUSQUEDA_CLIENTES 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Busqueda Avanzada de Clientes"
   ClientHeight    =   6195
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6420
   Icon            =   "frmbusquedacliente.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   6195
   ScaleWidth      =   6420
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox Text1 
      BackColor       =   &H80000004&
      Height          =   285
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   6135
   End
   Begin VB.Frame PnBotones 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   4320
      TabIndex        =   2
      Top             =   0
      Width           =   1935
      Begin VB.CommandButton CoSgtes 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Sgte"
         Height          =   735
         Left            =   120
         MouseIcon       =   "frmbusquedacliente.frx":030A
         MousePointer    =   99  'Custom
         Picture         =   "frmbusquedacliente.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   160
         Width           =   735
      End
      Begin VB.CommandButton CoCancelar 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Cancelar"
         Height          =   735
         Left            =   960
         MouseIcon       =   "frmbusquedacliente.frx":091E
         MousePointer    =   99  'Custom
         Picture         =   "frmbusquedacliente.frx":0C28
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   160
         Width           =   855
      End
   End
   Begin VB.Frame FrGrilla 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   4695
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   6375
      Begin MSDataGridLib.DataGrid GrQuery 
         Bindings        =   "frmbusquedacliente.frx":0F32
         Height          =   4335
         Left            =   120
         TabIndex        =   1
         Top             =   240
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   7646
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   0   'False
         BackColor       =   12632256
         ColumnHeaders   =   -1  'True
         ForeColor       =   4194304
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
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "Cliente"
            Caption         =   "Cliente"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "Nombre_del_Cliente"
            Caption         =   "                         Nombre del Cliente"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "calle"
            Caption         =   "                                       Dirección"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "Colonia"
            Caption         =   "                                       Colonia"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "Telefono"
            Caption         =   "                                       Teléfono"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "Contacto"
            Caption         =   "                             Persona en Contacto"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "Agente"
            Caption         =   "                            Agente de Ventas"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               ColumnWidth     =   854.929
            EndProperty
            BeginProperty Column01 
               ColumnWidth     =   5790.047
            EndProperty
            BeginProperty Column02 
               ColumnWidth     =   5790.047
            EndProperty
            BeginProperty Column03 
               ColumnWidth     =   5790.047
            EndProperty
            BeginProperty Column04 
               ColumnWidth     =   5790.047
            EndProperty
            BeginProperty Column05 
               ColumnWidth     =   5790.047
            EndProperty
            BeginProperty Column06 
               ColumnWidth     =   5790.047
            EndProperty
         EndProperty
      End
   End
   Begin MSAdodcLib.Adodc Quno 
      Height          =   330
      Left            =   1560
      Top             =   0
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
      Connect         =   $"frmbusquedacliente.frx":0F45
      OLEDBString     =   $"frmbusquedacliente.frx":0FCF
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"frmbusquedacliente.frx":1059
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
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmbusquedacliente.frx":1191
      Top             =   0
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "LISTADO DE CLIENTES"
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
      Left            =   240
      TabIndex        =   7
      Top             =   360
      Width           =   3975
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Clientes que comienzan con:"
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   840
      Width           =   2055
   End
End
Attribute VB_Name = "BUSQUEDA_CLIENTES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************* PROGRAMA BUSQUEDA DE CLIENTES ****************************'
'********************************************************************************'
'Descripción: Programa para poder buscar los clientes en forma general.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'
Option Explicit

Dim CRITERIO    As String

Dim Greg        As Integer

Dim regresaid   As Integer

Dim columnaSel  As Integer

Dim mi_conexion As ADODB.Connection

Dim rst         As ADODB.Recordset

'Dim dbclic As Integer

Private Sub CoCancelar_Click()
    'descargar ventana y no regresar nigun valor
    regresaid = 0
    Unload Me
End Sub

Private Sub CoSgtes_Click()
    'Mueve al siguiente registro
    Quno.Recordset.MoveLast
    Text1 = Quno.Recordset(1)

    'Consulta para mover a los siguientes 16 registros
    'ist121009
    'CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                     "  FROM TClientes As C, TAgentes AS A" & _
    '                     " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & Text1 & "%') ORDER BY NomCliente"

    CRITERIO = "Execute Consulta146 '" & Text1 & "'"

    Quno.RecordSource = CRITERIO
    Quno.Refresh

    ''Consulta para mover a los siguientes 16 registros
    'CRITERIO = "SELECT  TOP 16 NumCliente AS Cliente, NomCliente AS Nombre_del_Cliente" & _
    '                     "  FROM TClientes " & _
    '                     " WHERE (NomCliente >='" & Text1 & "') ORDER BY NomCliente"
    'Quno.RecordSource = CRITERIO
    'Quno.Refresh
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    'Provider=SQLOLEDB.1;Data Source=192.168.0.2\Altima;Network Library=DBMSSOCN;Initial Catalog=Altima;User ID=sa;Password=admin@sql123;
    Quno.ConnectionString = Cad_Conexion_DB 'ist141009
    Quno.RecordSource = "Execute Consulta257" 'ist141009
    
    '    'Abrir Conexion a la Base de datos
    '    Set mi_conexion = New ADODB.Connection
    '    mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    '    mi_conexion.Open
    '
    '    Set rst = New ADODB.Recordset
    '
    '    With rst
    '                      .ActiveConnection = mi_conexion
    '                      .CursorLocation = adUseClient
    '                      .CursorType = adOpenForwardOnly
    '                      .LockType = adLockOptimistic
    '                      .Source = "select * from TTelas"
    '                    '  mi_recordset.Close
    '                      .Open Options:=adCmdText
    '                End With
    
    'Set Adodc1.Recordset = rst
    'Set DataGrid1.DataSource = rst
    'DataGrid1.Refresh
    
    'rst.CursorLocation = adUseClient
    'rst.Open "select * from TTelas", mi_conexion, adOpenDynamic, adLockOptimistic
    'Set DataGrid1.DataSource = rst
    
    '    rst.Close
    '    Set rst = Nothing
    '    mi_conexion.Close
    '    Set mi_conexion = Nothing
End Sub

Private Sub GrQuery_Click()
    'GrQuery_Validate1 True
    columnaSel = GrQuery.SelStartCol
    'dbclic = 0
End Sub

Private Sub GrQuery_DblClick()
    GrQuery.col = 0
    regresaid = GrQuery
    'vsconecction = regresaid
    Unload Me
End Sub

Private Sub Text1_Change()

    Dim CRITERIO As String

    Dim mensaje  As String

    'Greg = 16
    ''Consulta para buscar en los siguientes 1 registros
    'CRITERIO = "SELECT  TOP 16 NumCliente AS Cliente, NomCliente AS Nombre_del_Cliente" & _
    '                     "  FROM TClientes " & _
    '                     " WHERE (NomCliente LIKE '" & Text1 & "%') ORDER BY NomCliente"
    'Quno.RecordSource = CRITERIO
    'Quno.Refresh

    'ist121009
    '    Select Case columnaSel
    '
    '
    '        Case 0
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & Text1 & "%') ORDER BY NomCliente"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '
    '        Case 1
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & Text1 & "%') ORDER BY NomCliente"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '
    '
    '        Case 2
    '
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (calle LIKE '%" & Text1 & "%') ORDER BY calle"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '
    '        Case 3
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (colonia LIKE '%" & Text1 & "%') ORDER BY colonia"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '        Case 4
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (telefono LIKE '%" & Text1 & "%') ORDER BY telefono"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '        Case 5
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (contacto LIKE '%" & Text1 & "%') ORDER BY contacto"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '
    '        Case 6
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (Nombreagente LIKE '%" & Text1 & "%') ORDER BY Nombreagente"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '
    '
    '
    '        Case Else
    '             Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            CRITERIO = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '" & Text1 & "%') ORDER BY NomCliente"
    '            Quno.RecordSource = CRITERIO
    '            Quno.Refresh
    '
    '
    '    End Select
    
    Select Case columnaSel

        Case 0 To 6
            Greg = 16
    
            CRITERIO = "Execute Consulta147 " & columnaSel & ",'" & Text1 & "'"
            Quno.RecordSource = CRITERIO
            Quno.Refresh

        Case Else
            Greg = 16
    
            CRITERIO = "Execute Consulta147 " & columnaSel & ",'" & Text1 & "'"
            Quno.RecordSource = CRITERIO
            Quno.Refresh
    End Select

End Sub

Public Sub Cargar(ByRef vsconecction As Integer)
    'Muestra la ventana y no se cierra hasta que el usuario _
     no realice ninguna operacion
    Me.Show 1
    
    'El usuario realiza una operacion, si el usuario selecciono un cliente _
     entonces regresa el id, si cancelo o cerro la ventana se cancela la busqueda
    vsconecction = regresaid
    
End Sub
