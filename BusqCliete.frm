VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Busqueda 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   0  'None
   Caption         =   "Busqueda de Clientes Cotizados"
   ClientHeight    =   2940
   ClientLeft      =   5625
   ClientTop       =   6885
   ClientWidth     =   5535
   ClipControls    =   0   'False
   FontTransparent =   0   'False
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2940
   ScaleWidth      =   5535
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      BackColor       =   &H00DAC5AD&
      Height          =   735
      Left            =   4560
      Picture         =   "BusqCliete.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   120
      Width           =   735
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00FFFFFF&
      Height          =   315
      Left            =   240
      TabIndex        =   0
      Top             =   480
      Width           =   4095
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   1815
      Left            =   240
      TabIndex        =   2
      Top             =   960
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   3201
      _Version        =   393216
      BackColor       =   12632256
      BackColorFixed  =   8421504
      BackColorBkg    =   14737632
      GridColor       =   16777215
      GridColorFixed  =   16777215
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "BusqCliete.frx":030A
      Top             =   0
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "LISTADO DE COTIZACIONES X  CLIENTE"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   120
      Width           =   4095
   End
   Begin VB.Label Label4 
      Height          =   495
      Left            =   1920
      TabIndex        =   6
      Top             =   1800
      Width           =   1935
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   2520
      TabIndex        =   5
      Top             =   1920
      Width           =   855
   End
   Begin VB.Label Label2 
      Caption         =   "Label2"
      Height          =   255
      Left            =   2640
      TabIndex        =   4
      Top             =   1680
      Width           =   855
   End
   Begin VB.Label Label1 
      Caption         =   "Label1"
      Height          =   375
      Left            =   2880
      TabIndex        =   3
      Top             =   1800
      Width           =   855
   End
End
Attribute VB_Name = "Busqueda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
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

'Dim objAccess As Access.Application
Dim mi_comando          As Command

'ist021009 Dim mi_conexion As Connection
'ist021009 Dim mi_recordset As Recordset
'ist021009 Dim rst As Recordset
Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim rst                 As ADODB.Recordset

Private LastRow         As Long             ' La última fila en que se editó en el grid2

Private LastCol         As Long             ' La última columna en que se editó en el grid2

Const cNuevaFila        As String = ">>*"  ' Para indicar que es una nueva fila

Dim Query               As String

Dim registro            As Integer

Dim temp                As Integer

Dim IdCliente           As Integer

Dim i                   As Integer

'Dim regresaid           As Integer
Dim regresaid           As String

Dim regresavalor        As String

Private Sub Command1_Click()
    'descargar ventana y no regresar nigun valor
    regresaid = 0
    Unload Me
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
   
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist021009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist021009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
   
    'ist021009 Set mi_recordset = New Recordset
    Set mi_recordset = New ADODB.Recordset
    
    'ist021009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenForwardOnly
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT NomCliente" & _
    '        " FROM Tclientes ORDER BY NomCliente"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute MostrarClientes", mi_conexion, mi_recordset, False, False)
    
    While Not mi_recordset.EOF

        Combo1.AddItem mi_recordset("NomCliente").value
        mi_recordset.MoveNext

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub combo1_Click()
    'Dim temp As Integer

    'ist021009 Set mi_recordset = New Recordset
    Set mi_recordset = New ADODB.Recordset

    'ist021009
    '    With mi_recordset
    '        .ActiveConnection = mi_conexion
    '        .CursorLocation = adUseClient
    '        .CursorType = adOpenForwardOnly
    '        .LockType = adLockReadOnly
    '        .Source = "SELECT NumCliente From TClientes" & _
    '        " WHERE NomCliente='" & Combo1.Text & "'"
    '        .Open Options:=adCmdText
    '    End With
    
    Call usersesion.Consulta("Execute MostrarNumClientes '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    temp = mi_recordset("NumCliente").value
    IdCliente = temp
    mi_recordset.Close
         
    CabeceraGrid
    
    CargaGrid
      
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
            
            'Procedimiento que valida si el registro & _
             que selecciono existe
            
            'ist021009 Set mi_recordset = New Recordset
            Set mi_recordset = New ADODB.Recordset

            'ist021009
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenForwardOnly
            '                .LockType = adLockReadOnly
            '                .Source = "SELECT NumCliente From TClientes" & _
            '                " WHERE NomCliente='" & strTotal & "'"
            '                .Open Options:=adCmdText
            '            End With
            
            Call usersesion.Consulta("Execute BusquedaDeCliente '" & strTotal & "'", mi_conexion, mi_recordset, False, False)
            
            'If mi_recordset.RecordCount > 0 Then
            
            temp = mi_recordset("NumCliente").value
            IdCliente = temp
            mi_recordset.Close
            CabeceraGrid
            CargaGrid
            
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

        Else
            'MsgBox "no existe"
        End If
    End With

End Sub

Private Sub CargaGrid()
 
    Set mi_recordset = New ADODB.Recordset
    
    'ist021009
    '    With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = "SELECT IdCotizacion, FCotizacion, sd1" & _
    '             " FROM TCotizacion " & _
    '              " WHERE IdCliente=" & temp & "" & _
    '            " ORDER BY IdCotizacion, sd1"
    '            .Open Options:=adCmdText
    '
    '        '.Source = "SELECT ct.IdCotizacion, ct.FCotizacion, ct.sd1" & _
    '
    '    End With
    
    Call usersesion.Consulta("Execute BuscaCotizacionPorCliente " & temp & ",'" & vsTipoCotizacion & "'", mi_conexion, mi_recordset, False, False)

    Set Label1.DataSource = mi_recordset
    Label1.DataField = "Cotizacionid"
    Set Label2.DataSource = mi_recordset
    Label2.DataField = "FCotizacion"
    Set Label3.DataSource = mi_recordset
    Label3.DataField = "TipoCotizacion"
    '    Set Label4.DataSource = mi_recordset
    '    Label4.DataField = "Sin Detalle"
    
    MSFlexGrid1.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        MSFlexGrid1.TextMatrix(i, 1) = Label1  'Cantidad
        MSFlexGrid1.TextMatrix(i, 2) = Label2  'Cantidad
            
        If Label3 = "G" Then
            MSFlexGrid1.TextMatrix(i, 3) = "No"  'Prenda
        Else
            MSFlexGrid1.TextMatrix(i, 3) = "Si"  'Prenda
        End If

        '  MSFlexGrid1.TextMatrix(i, 4) = Label4  'Composicion
            
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing

    ' Mostrar los números en las filas
    For i = 1 To MSFlexGrid1.Rows - 1
        MSFlexGrid1.TextMatrix(i, 0) = i
    Next

    LastRow = MSFlexGrid1.Rows
    LastCol = MSFlexGrid1.col

    ' Si es una nueva celda
    With MSFlexGrid1
        .Rows = .Rows + 1
        .TextMatrix(LastRow, 0) = LastRow
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid()

    With MSFlexGrid1
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 4                 ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500          ' El ancho de la columna 0
    
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "CotizacionID"
        .ColWidth(1) = 1000
        .TextArray(2) = Space(8) & "Fecha"
        .ColWidth(2) = 1000
        .TextArray(3) = Space(5) & "Detalle"
        .ColWidth(3) = 1000
        '            .TextArray(4) = "Sin Detalle"
        '            .ColWidth(4) = 1000
    
        .ColAlignment(0) = flexAlignCenterCenter
        .ColAlignment(1) = flexAlignCenterCenter
        .ColAlignment(2) = flexAlignCenterCenter
        .ColAlignment(3) = flexAlignCenterCenter
        ' .ColAlignment(4) = flexAlignCenterCenter
    
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next
    
        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        '            .TextMatrix(Grid1.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub MSFlexGrid1_DblClick()
    
    If MSFlexGrid1.TextMatrix(MSFlexGrid1.ROW, 0) = cNuevaFila Or MSFlexGrid1.TextMatrix(MSFlexGrid1.ROW, 1) = "" Then
        regresaid = 0
        regresavalor = ""
        Unload Me
    Else
        regresaid = MSFlexGrid1.TextMatrix(MSFlexGrid1.ROW, 1)
        regresavalor = MSFlexGrid1.TextMatrix(MSFlexGrid1.ROW, 3)
        Unload Me
    End If
    
End Sub

Public Sub Cargar(ByRef vsconecction As String, ByRef Valor As String)
    'Muestra la ventana y no se cierra hasta que el usuario _
     no realice ninguna operacion
    Me.Show 1
    
    'El usuario realiza una operacion, si el usuario selecciono un cliente _
     entonces regresa el id, si cancelo o cerro la ventana se cancela la busqueda
    vsconecction = regresaid
    Valor = regresavalor
End Sub

