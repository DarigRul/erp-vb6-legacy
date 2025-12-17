VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form BClient 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "BUSQUEDA"
   ClientHeight    =   6450
   ClientLeft      =   3960
   ClientTop       =   2865
   ClientWidth     =   6660
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6450
   ScaleWidth      =   6660
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox txtClientes 
      BackColor       =   &H80000004&
      Height          =   285
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   6375
   End
   Begin VB.Frame FrGrilla 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   4695
      Left            =   120
      TabIndex        =   4
      Top             =   1560
      Width           =   6375
      Begin MSDataGridLib.DataGrid GrQuery 
         Bindings        =   "BusquedaCliente.frx":0000
         Height          =   4335
         Left            =   120
         TabIndex        =   5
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
   Begin VB.Frame PnBotones 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   975
      Left            =   4320
      TabIndex        =   1
      Top             =   120
      Width           =   1935
      Begin VB.CommandButton CoCancelar 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Cancelar"
         Height          =   735
         Left            =   960
         MouseIcon       =   "BusquedaCliente.frx":0013
         MousePointer    =   99  'Custom
         Picture         =   "BusquedaCliente.frx":031D
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   160
         Width           =   855
      End
      Begin VB.CommandButton CoSgtes 
         BackColor       =   &H00DAC5AD&
         Caption         =   "&Sgte"
         Height          =   735
         Left            =   120
         MouseIcon       =   "BusquedaCliente.frx":0627
         MousePointer    =   99  'Custom
         Picture         =   "BusquedaCliente.frx":0931
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   160
         Width           =   735
      End
   End
   Begin VB.TextBox Text1 
      Height          =   285
      Left            =   360
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   120
      Visible         =   0   'False
      Width           =   495
   End
   Begin MSAdodcLib.Adodc Quno 
      Height          =   330
      Left            =   1080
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
      Connect         =   $"BusquedaCliente.frx":0C3B
      OLEDBString     =   $"BusquedaCliente.frx":0CC5
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   $"BusquedaCliente.frx":0D4F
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
      OleObjectBlob   =   "BusquedaCliente.frx":0E87
      Top             =   0
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Clientes que comienzan con:"
      Height          =   255
      Left            =   120
      TabIndex        =   9
      Top             =   840
      Width           =   2055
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
      TabIndex        =   8
      Top             =   480
      Width           =   3975
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   375
      Left            =   3120
      TabIndex        =   7
      Top             =   0
      Visible         =   0   'False
      Width           =   855
   End
End
Attribute VB_Name = "BClient"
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

Dim Consulta        As String

Dim Greg            As Integer

Private NConecction As String

Dim regresaid       As String

Dim mi_comando      As Command

'ist021009 Dim mi_conexion As Connection
'ist021009 Dim mi_recordset As Recordset
Dim mi_conexion     As ADODB.Connection

Dim mi_recordset    As ADODB.Recordset

Dim valida, valida1 As String

Private NameConecction As String

Dim columnaSel         As Integer

Dim dbclic             As Integer

Dim Query              As String

Private Sub CoCancelar_Click()

    regresaid = "SI"
    Unload Me
    CATALOGO_CLIENTESMARKETING.cmdAgregar.Enabled = True
    regresaid = "NO"
    Unload Me
End Sub

Private Sub CoSgtes_Click()

    On Error Resume Next

    'Mueve al siguiente registro
    Quno.Recordset.MoveLast
    txtClientes = Quno.Recordset(1)

    'Consulta para mover a los siguientes 16 registros
    'ist021009
    'Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                     "  FROM TClientes As C, TAgentes AS A" & _
    '                     " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & txtClientes & "%') ORDER BY NomCliente"

    Consulta = "EXECUTE Buscar16Clientes2 '" & txtClientes & "'"
    Quno.RecordSource = Consulta
    Quno.Refresh

    'Consulta = "SELECT  TOP 16 NumCliente AS Cliente, NomCliente AS Nombre_del_Cliente" & _
    '                     "  FROM TClientes   " & _
    '                     " WHERE (NomCliente >='" & txtClientes & "') ORDER BY NomCliente"
    'Quno.RecordSource = Consulta
    'Quno.Refresh

End Sub

Public Sub Cargar(ByRef vsconecction As String) 'ByRef vsconecction As String
Me.Show 1
'   regresaid = "NO"
  vsconecction = regresaid
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    'Provider=SQLOLEDB.1;Data Source=192.168.0.2\Altima;Network Library=DBMSSOCN;Initial Catalog=Altima;User ID=sa;Password=admin@sql123;
    Quno.ConnectionString = Cad_Conexion_DB 'ist141009
    Quno.RecordSource = "Execute Consulta256" 'ist141009

    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist021009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist021009 mi_conexion.Open

    Call usersesion.conecta(mi_conexion, False)
End Sub

Private Sub GrQuery_Click()
    'GrQuery_Validate1 True
    columnaSel = GrQuery.SelStartCol
    dbclic = 0
End Sub

Private Sub GrQuery_DblClick()

    Dim Fila As String

    On Error Resume Next
   
    dbclic = 1

    If GrQuery <> "" Then
        GrQuery.col = 0

        If IsNumeric(GrQuery) Then
            Set mi_recordset = New ADODB.Recordset

            'ist021009
            '             With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenStatic
            '                .LockType = adLockOptimistic
            '                .Source = "SELECT  C.NumCliente, C.NomCliente, C.Calle, C.Interior" & _
            '                ", C.Colonia, C.CodigoPostal, C.DelMpio, C.Estado, C.Telefono" & _
            '                ", C.Contacto, C.CCompras, C.Fax, C.Email" & _
            '                ", C.ObCotizacion,  C.NumAgente" & _
            '                ", C.FAlta, C.FCotizacion, C.FCAnterior" & _
            '                ", C.Fcambios,  A.NombreAgente" & _
            '                " FROM TAgentes as A, TClientes as C " & _
            '                " WHERE C.NumCliente=" & GrQuery & ""
            '                .Open Options:=adCmdText
            '             End With
             
            Call usersesion.Consulta("Execute BuscarNumCliente " & GrQuery, mi_conexion, mi_recordset, False, False)

            GrQuery_Validate True

            'Si no esta el registro
            If mi_recordset.BOF Then
                MsgBox "El cliente que busca no existe", vbCritical, "Error al realizar la busqueda"
                mi_recordset.Close
            Else
                Unload Me
            End If

        Else
            'el usuario no introdujo un valor numerico
            MsgBox "Escriba correctamente el cliente  ", vbCritical, "Error al realizar la busqueda"
            txtClientes = ""
        End If
    End If

End Sub

Public Sub Cargar1(ByRef vsconecction As String)
    vsconecction = regresaid
End Sub

Private Sub GrQuery_Validate(Cancel As Boolean)

    If dbclic = 1 Then
        If GrQuery <> "" Then
            CATALOGO_CLIENTESMARKETING.txtNoCliente = GrQuery
            CATALOGO_CLIENTESMARKETING.MoverRegistro1
            CATALOGO_CLIENTESMARKETING.llenados
            CATALOGO_CLIENTESMARKETING.campo
        Else
            MsgBox (" No se encontro el cliente verifique "), vbCritical, "UNIFORMES ALTIMA"
            txtClientes = ""
        End If

    Else
    
    End If
 
End Sub

Private Sub txtClientes_Change()

    Dim Consulta As String

    Dim mensaje  As String

    'Greg = 16
    '
    ''Consulta para buscar en los siguientes 1 registros
    'Consulta = "SELECT  TOP 16 NumCliente AS Cliente, NomCliente AS Nombre_del_Cliente" & _
    '                     "  FROM TClientes " & _
    '                     " WHERE (NomCliente LIKE '" & txtClientes & "%') ORDER BY NomCliente"
    'Quno.RecordSource = Consulta
    'Quno.Refresh

    'IST021009
    '    Select Case columnaSel
    '
    '
    '        Case 0
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & txtClientes & "%') ORDER BY NomCliente"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '
    '        Case 1
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & txtClientes & "%') ORDER BY NomCliente"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '
    '
    '        Case 2
    '
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (calle LIKE '%" & txtClientes & "%') ORDER BY calle"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '
    '        Case 3
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (colonia LIKE '%" & txtClientes & "%') ORDER BY colonia"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '        Case 4
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (telefono LIKE '%" & txtClientes & "%') ORDER BY telefono"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '        Case 5
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (contacto LIKE '%" & txtClientes & "%') ORDER BY contacto"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '
    '        Case 6
    '            Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto, C.NumAgente, A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (Nombreagente LIKE '%" & txtClientes & "%') ORDER BY Nombreagente"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '
    '
    '
    '        Case Else
    '             Greg = 16
    '
    '            'Consulta para buscar en los siguientes 1 registros
    '            Consulta = "SELECT  TOP 16 C.NumCliente AS Cliente, C.NomCliente AS Nombre_del_Cliente, C.calle As calle, C.Colonia As Colonia, C.Telefono As Telefono, C.Contacto As Contacto,A.NombreAgente As Agente" & _
    '                                 "  FROM TClientes As C, TAgentes AS A" & _
    '                                 " WHERE C.NumAgente = A.NumAgente and (NomCliente LIKE '%" & txtClientes & "%') ORDER BY NomCliente"
    '            Quno.RecordSource = Consulta
    '            Quno.Refresh
    '           txtClientes.SetFocus
    '            dbclic = 0
    '
    '
    '    End Select
    
    Select Case columnaSel

        Case 0 To 6
            Greg = 16
    
            Consulta = "Execute BusquedaClientesPorCampo2 " & columnaSel & ",'" & txtClientes & "'"
            Quno.RecordSource = Consulta
            Quno.Refresh

        Case Else
            Greg = 16
    
            Consulta = "Execute BusquedaClientesPorCampo2 " & columnaSel & ",'" & txtClientes & "'"
            Quno.RecordSource = Consulta
            Quno.Refresh
    
            txtClientes.SetFocus
            dbclic = 0
    End Select

End Sub

Private Sub txtClientes_Click()
    txtClientes.SetFocus

End Sub
