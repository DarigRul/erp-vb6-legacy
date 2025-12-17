VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form FrmConsumos 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Consumos de Telas"
   ClientHeight    =   5820
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6630
   Icon            =   "FrmConsumos.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5820
   ScaleWidth      =   6630
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      ForeColor       =   &H00000040&
      Height          =   285
      Left            =   3240
      TabIndex        =   16
      Top             =   840
      Width           =   1335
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
      ForeColor       =   &H00000040&
      Height          =   285
      Left            =   1800
      TabIndex        =   15
      Top             =   840
      Width           =   1335
   End
   Begin VB.CommandButton cmdCalcula 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Calcular"
      Height          =   735
      Left            =   5640
      MouseIcon       =   "FrmConsumos.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "FrmConsumos.frx":045C
      Style           =   1  'Graphical
      TabIndex        =   23
      Top             =   360
      Width           =   855
   End
   Begin VB.CommandButton cmdNuevo 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Nuevo"
      Height          =   735
      Left            =   4680
      MouseIcon       =   "FrmConsumos.frx":0766
      MousePointer    =   99  'Custom
      Picture         =   "FrmConsumos.frx":08B8
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   360
      Width           =   855
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   375
      Left            =   5160
      TabIndex        =   9
      Top             =   4080
      Width           =   1335
   End
   Begin VB.TextBox Text1 
      Alignment       =   2  'Center
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000006&
      Height          =   375
      Left            =   5160
      TabIndex        =   8
      Top             =   2640
      Width           =   1335
   End
   Begin VB.ComboBox Combo1 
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
      ForeColor       =   &H80000006&
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   1575
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   3735
      Left            =   120
      TabIndex        =   6
      Top             =   1560
      Width           =   4455
      _ExtentX        =   7858
      _ExtentY        =   6588
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "FrmConsumos.frx":0BCA
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Label13"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label11"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label10"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label5"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label4"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Grid2"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Combo4"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).ControlCount=   8
      Begin VB.TextBox Text2 
         Alignment       =   2  'Center
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000006&
         Height          =   285
         Left            =   1320
         TabIndex        =   5
         Top             =   1440
         Width           =   855
      End
      Begin VB.ComboBox Combo4 
         BackColor       =   &H00E0E0E0&
         ForeColor       =   &H80000006&
         Height          =   315
         Left            =   240
         TabIndex        =   4
         Top             =   1440
         Width           =   1095
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   3735
         Left            =   0
         TabIndex        =   3
         Top             =   0
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   6588
         _Version        =   393216
         BackColor       =   12632256
         ForeColor       =   6974058
         BackColorFixed  =   8421504
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   16777215
         GridColorFixed  =   16777215
         AllowUserResizing=   1
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.Label Label4 
         Caption         =   "Label4"
         Height          =   255
         Left            =   0
         TabIndex        =   22
         Top             =   0
         Width           =   1335
      End
      Begin VB.Label Label5 
         Caption         =   "Label5"
         Height          =   255
         Left            =   0
         TabIndex        =   21
         Top             =   360
         Width           =   1335
      End
      Begin VB.Label Label10 
         Caption         =   "Label10"
         Height          =   255
         Left            =   0
         TabIndex        =   20
         Top             =   720
         Width           =   855
      End
      Begin VB.Label Label11 
         Caption         =   "Label11"
         Height          =   255
         Left            =   0
         TabIndex        =   19
         Top             =   1080
         Width           =   1095
      End
      Begin VB.Label Label13 
         Caption         =   "Label13"
         Height          =   255
         Left            =   0
         TabIndex        =   18
         Top             =   2160
         Width           =   975
      End
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   17
      Top             =   5550
      Width           =   6630
      _ExtentX        =   11695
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
            Object.Width           =   6509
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
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "FrmConsumos.frx":0BE6
      Top             =   0
   End
   Begin VB.Label Label19 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Línea"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   1800
      TabIndex        =   14
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label18 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Ancho"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   3240
      TabIndex        =   13
      Top             =   600
      Width           =   1335
   End
   Begin VB.Label Label9 
      Caption         =   "Label9"
      Height          =   255
      Left            =   5520
      TabIndex        =   12
      Top             =   1320
      Visible         =   0   'False
      Width           =   975
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Consumo por Forro"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   735
      Left            =   4920
      TabIndex        =   11
      Top             =   3360
      Width           =   1575
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Consumo por Tela"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   615
      Left            =   4920
      TabIndex        =   10
      Top             =   2040
      Width           =   1575
   End
   Begin VB.Image Image7 
      Height          =   555
      Left            =   0
      Picture         =   "FrmConsumos.frx":0E1A
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1635
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Consumos X Prenda (Mts)"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   2520
      TabIndex        =   7
      Top             =   1320
      Width           =   1935
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de la Tela:"
      BeginProperty Font 
         Name            =   "Bookman Old Style"
         Size            =   8.25
         Charset         =   0
         Weight          =   600
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H0083633D&
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   600
      Width           =   1455
   End
End
Attribute VB_Name = "FrmConsumos"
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

Dim mi_comando          As Command

'ist131009 Dim mi_conexion As Connection
'ist131009 Dim mi_recordset As Recordset
Dim mi_conexion         As ADODB.Connection

Dim mi_recordset        As ADODB.Recordset

Dim Query               As String

Dim registro            As Integer

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim lineaCD, LineaP As String

Dim consumt        As Double

Dim consumf        As Double

Dim i              As Integer

Dim tott           As Double

Dim totf           As Double

Dim Diferencia     As Double

Dim ConsumoDif     As Double

Dim ConsumoTela    As Double

Dim ConsumoForro   As Double

Dim ConsumoXPrenda As Double

Dim NFila          As Integer, seleccion As Integer

Dim nohay          As Integer, nohay1 As Integer

'Private Sub Command1_Click()
'
'    Dim Frente As String, Espalda As String
'
'    'Crear Recordset
'    Set mi_recordset = New ADODB.Recordset
'   'With Combo2
'       ' .Clear
'        With mi_recordset   'Abrir Recordset
'            .ActiveConnection = mi_conexion
'            .CursorLocation = adUseClient
'            .CursorType = adOpenStatic
'            .LockType = adLockOptimistic
'            .Source = "SELECT NoPrenda FROM TPrendas Order by NoPrenda"
'        End With
'        mi_recordset.Open Options:=adCmdText
'
'        While Not mi_recordset.EOF
'            'Me.Combo4.AddItem mi_recordset("NoPrenda").Value
'
'            Frente = "\\Unialtima\BASE\Colección\" & mi_recordset("NoPrenda") & "-F.jpg"
'            Espalda = "\\Unialtima\BASE\Colección\" & mi_recordset("NoPrenda") & "-F.jpg"
'
'
'
'            'Comando para actualizar un registro
'                Set mi_comando = New ADODB.Command
'                'On Error Resume Next
'
'                mi_comando.ActiveConnection = mi_conexion
'                mi_comando.CommandText = "Update TPrendas" & _
'                " SET DibujoFrente='" & Frente & "'" & _
'                ", DibujoEspalda ='" & Espalda & "'" & _
'                " WHERE NoPrenda = '" & mi_recordset("NoPrenda") & "'"
'                mi_comando.CommandType = adCmdText
'                mi_comando.Execute Registro
'
'                Set mi_comando = Nothing
'
'
'            mi_recordset.MoveNext
'        Wend
'    mi_recordset.Close   'Cerrar Recordset
'    Set mi_recordset = Nothing
'   ' End With
'
'
'
'
'End Sub

Private Sub Form_Load()
    
    Aplicar_skin Me
    
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist131009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist131009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer la Propiedad Inicial a cada Control
    LlenaCombo1
    Text1.Text = ""
    Text3.Text = ""
    Text1.Enabled = False
    Text3.Enabled = False
    Text4.Enabled = False
    Text5.Enabled = False
    Grid2.Enabled = False
    cmdCalcula.Enabled = False
    Text2.MaxLength = 4
    
    'Crear Recordset
    Set mi_recordset = New ADODB.Recordset
    
    With Combo4
        .Clear
        
        'ist131009
        '        With mi_recordset   'Abrir Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockOptimistic
        '            .Source = "SELECT NoPrenda FROM TPrendas"
        '        End With
        '        mi_recordset.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute Consulta232", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.Combo4.AddItem mi_recordset("NoPrenda").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close   'Cerrar Recordset
        Set mi_recordset = Nothing
        
    End With
   
    OcultarControles    'Instrucción de Procedimiento
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    mi_conexion.Close
    Set mi_conexion = Nothing
    Set FrmConsumos = Nothing
End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 5                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = Space(5) & "Modelo"
        .ColWidth(1) = 900
        .TextArray(2) = Space(3) & "Cantidad"
        .ColWidth(2) = 900
        .TextArray(3) = Space(8) & "Tela"
        .ColWidth(3) = 900
        .TextArray(4) = Space(8) & "Forro"
        .ColWidth(4) = 900
              
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub Grid2_Click()

    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        seleccion = 0
        Grid2.CellBackColor = &H93BE89
    Else
        seleccion = 1
        Grid2.CellBackColor = &H93BE89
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
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
        End If

    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Combo4, 32 ' Simula un espacio.
        ElseIf Grid2.col = 2 Then
            MSFlexGridEdit Grid2, Text2, 32 ' Simula un espacio.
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
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
                
            End If
        
        ElseIf Grid2.col = 2 Then
            
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Text2, KeyAscii
                
            End If
            
        End If
    
    Else

        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Combo4, KeyAscii
                
                Combo4.SelText = Right$(Combo4, Len(Combo4))
                Combo4.SelStart = 1
                Combo4.SelLength = Len(Combo4)
            End If
        
        ElseIf Grid2.col = 2 Then
        
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'KeyAscii = 32
                MSFlexGridEdit Grid2, Text2, KeyAscii
                
            End If
            
        End If
    
    End If

End Sub

Sub grid2_GotFocus()
    
    If Combo4.Visible = True Then
        Grid2 = Combo4
        Combo4.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    Else

        If Combo4.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
    
    Grid2.CellBackColor = &HC0C0C0
        
    If Combo4.Visible = True Then
        Grid2 = Combo4
        Combo4.Visible = False
    ElseIf Text2.Visible = True Then
        Grid2 = Text2
        Text2.Visible = False
    Else

        If Combo4.Visible = False Then

            Exit Sub

        ElseIf Text2.Visible = False Then

            Exit Sub

        End If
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

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    'Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        
    ElseIf KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas     'Instrucción de Procedimiento
        End If
    End If

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &H93BE89
End Sub

Private Sub SiguienteCelda()

    If Grid2.col < Grid2.Cols - 3 Then

        'Grid2.Col = Grid2.Col + 1
        If Grid2.col = 1 Then
            Grid2.col = Grid2.col + 1
        End If

    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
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
            MSFlexGrid.CellBackColor = &H93BE89

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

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
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                End If
            
            ElseIf Grid2.col = 2 Then

                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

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

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text2.Visible = False
    Combo4.Visible = False
End Sub

Private Sub BorrarFilas()

    ' Borrar las filas seleccionadas
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long

    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If

    '    If Grid2.RowSel - Grid2.Row = Grid2.Rows - 3 Or Grid2.Row - Grid2.RowSel = Grid2.Rows - 3 Then
    '        Beep
    '        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"
    '        Exit Sub
    '    End If

    ' Borrar siempre desde la fila mayor a la menor
    i = Grid2.ROW
    J = Grid2.RowSel

    If i < J Then
        K = i
        i = J
        J = K
    End If

    For n = i To J Step -1
        Grid2.RemoveItem n
    Next
    
    Grid2.ROW = Grid2.Rows - 1
    Grid2.col = 1
    Grid2.col = Grid2.col
    Grid2.ROW = Grid2.ROW
    Grid2.RowSel = Grid2.ROW
    Grid2.ColSel = Grid2.col
End Sub

Private Sub Combo4_Change()

    If Combo4.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
    
        Var = SendMessage(Combo4.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo4))

        If Var >= 0 Then
            Combo4.ListIndex = Var
        Else
            Combo4.Text = ""
        End If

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

        With Combo4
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
                    Grid2.TextMatrix(Grid2.ROW, 3) = ""
                    Grid2.TextMatrix(Grid2.ROW, 4) = ""
                    nohay = 0
                End If

            Else

                If Combo4.Visible = True Then
                    If Combo4 <> "" Then
                        MsgBox "El Modelo que selecciono no existe, Seleccione uno del combo", vbCritical, "Modelo no Valido"
                    End If
                
                    Grid2.TextMatrix(Grid2.ROW, 3) = ""
                    Grid2.TextMatrix(Grid2.ROW, 4) = ""
                
                    If Len(Combo4) <> 0 Then
                        Combo4.SelLength = Len(Combo4)
                        Combo4.SetFocus
                        nohay = 1
                    Else
                        Combo4.SetFocus
                        nohay = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub Combo1_Change()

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
            Else
            End If

        Else

            If Combo1.Visible = True Then
                MsgBox "La Tela que selecciono no existe, Seleccione uno del combo", vbCritical, "Modelo no Valido"

                If Len(Combo1) <> 0 Then
                    Combo1.SelLength = Len(Combo1)
                    Combo1.SetFocus
                End If
            End If
        End If

    End With
    
    '    If Combo5.Visible Then
    '        Grid2.TextMatrix(grid2.Row, Grid2.Col) = Combo5.Text
    '        AsignarCelda
    '    End If
End Sub

Public Sub LlenaCombo1()

    With Combo1
        .Clear
        
        Set mi_recordset = New ADODB.Recordset
    
        'ist131009
        '    With mi_recordset   'Abrir un Recordset
        '            .ActiveConnection = mi_conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockReadOnly
        '            .Source = "SELECT CveTela FROM TTelas ORDER BY CveTela"
        '    End With
        '    mi_recordset.Open Options:=adCmdText
    
        Call usersesion.Consulta("Execute Consulta233", mi_conexion, mi_recordset, False, False)
        
        While Not mi_recordset.EOF

            Me.Combo1.AddItem mi_recordset("CveTela").value
            mi_recordset.MoveNext

        Wend

        mi_recordset.Close  'Cerrar el Recordset
        Set mi_recordset = Nothing
        
    End With

End Sub

Private Sub combo1_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)

    Set mi_recordset = New ADODB.Recordset
    'ist131009
    '    Query = "SELECT LinTela, Ancho FROM TTelas WHERE CveTela='" & Combo1.Text & "'"
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = Query
    '        End With
    '        mi_recordset.Open Options:=adCmdText
        
    Call usersesion.Consulta("Execute Consulta234 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If mi_recordset.BOF Then
        MsgBox " No hay Linea o Ancho para la tela que selecciono", vbCritical, "Tela sin Linea"
        mi_recordset.Close
        Set mi_recordset = Nothing

        Exit Sub

    Else
        Text4 = mi_recordset("LinTela").value
        Text5 = mi_recordset("Ancho").value
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
        
    If IsNull(Text4) Or IsNull(Text5) Then
        KeepFocus = True
        MsgBox "No hay línea o Ancho para la tela seleccionada.", , "Text1"
    End If
        
End Sub

Private Sub combo1_Click()

    Set mi_recordset = New ADODB.Recordset
    'ist131009
    '    Query = "SELECT LinTela, Ancho FROM TTelas WHERE CveTela='" & Combo1.Text & "'"
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = Query
    '        End With
    '        mi_recordset.Open Options:=adCmdText
        
    Call usersesion.Consulta("Execute Consulta235 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    If mi_recordset.BOF Then
        MsgBox " No hay Linea o Ancho para la tela que selecciono", vbCritical, "Tela sin Linea"
        mi_recordset.Close
        Set mi_recordset = Nothing

        Exit Sub

    Else
        Text4 = mi_recordset("LinTela").value
        Text5 = mi_recordset("Ancho").value
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
        
    If IsNull(Text4) Or IsNull(Text5) Then
        MsgBox "No hay línea o Ancho para la tela seleccionada.", , "Text1"
    End If
        
End Sub

Private Sub Combo4_Click()
    Set mi_recordset = New ADODB.Recordset
    
    'ist131009
    '    Query = "SELECT ConsTela, ConsForro FROM TPrendas WHERE NoPrenda='" & Combo4.Text & "'"
    '        With mi_recordset
    '            .ActiveConnection = mi_conexion
    '            .CursorLocation = adUseClient
    '            .CursorType = adOpenStatic
    '            .LockType = adLockOptimistic
    '            .Source = Query
    '        End With
    '        mi_recordset.Open Options:=adCmdText
        
    Call usersesion.Consulta("Execute Consulta236 '" & Combo4.Text & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label4.DataSource = mi_recordset
    Label4.DataField = "ConsTela"
    Label4 = Label4
    Set Label5.DataSource = mi_recordset
    Label5.DataField = "ConsForro"
    Label5 = Label5
        
    If Not mi_recordset.EOF Then
        Grid2.TextMatrix(Grid2.ROW, 3) = Label4
        Grid2.TextMatrix(Grid2.ROW, 4) = Label5
        nohay = 0
    Else
        nohay = 1
    End If
        
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub Combo4_KeyDown(KeyCode As Integer, Shift As Integer)
    
    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo4_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo4, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo4, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo4_KeyPress(KeyAscii As Integer)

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

Private Sub Combo4_Validate(KeepFocus As Boolean)
    'Combo para validar que lo que se haya seleccionado del combo & _
     sea correcto
    nohay = 0

    If Combo4 <> "" Then
        Set mi_recordset = New ADODB.Recordset
        
        'ist131009
        '            Query = "SELECT ConsTela, ConsForro" & _
        '                    " FROM TPrendas" & _
        '                    " WHERE NoPrenda='" & Combo4.Text & "'"
        '            With mi_recordset
        '                .ActiveConnection = mi_conexion
        '                .CursorLocation = adUseClient
        '                .CursorType = adOpenStatic
        '                .LockType = adLockOptimistic
        '                .Source = Query
        '            End With
        '            mi_recordset.Open Options:=adCmdText
            
        Call usersesion.Consulta("Execute Consulta237 '" & Combo4.Text & "'", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            Grid2.TextMatrix(Grid2.ROW, 3) = mi_recordset("Constela").value
            Grid2.TextMatrix(Grid2.ROW, 4) = mi_recordset("Consforro").value
            nohay = 0
        Else
            MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
            nohay = 1
            Grid2.TextMatrix(Grid2.ROW, 3) = ""
            Grid2.TextMatrix(Grid2.ROW, 4) = ""

            If Combo4.Visible = True Then
                KeepFocus = True
            End If
        End If
            
        mi_recordset.Close
        Set mi_recordset = Nothing
            
        '    Else
        '        MsgBox "El Modelo que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "Modelo no Valido"
        '        nohay = 1
        '
        '        If Combo4.Visible = True Then
        '            KeepFocus = True
        '        End If
    End If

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

Private Sub Text2_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 39 Then
        EditKeyCode Grid2, Text2, 13, Shift
    Else
        EditKeyCode Grid2, Text2, KeyCode, Shift
    End If

End Sub

Private Sub cmdNuevo_Click()

    If Left(cmdNuevo.Caption, 5) = "Nuevo" Then

        If Combo1.Text = "" Then
            MsgBox "Seleccione una Clave de Tela", vbExclamation, "Aviso"
            Combo1.SetFocus
        Else
            Set mi_recordset = New ADODB.Recordset
        
            'ist131009
            '        Query = "SELECT CveTela FROM TTelas WHERE CveTela='" & Combo1.Text & "'"
            '            With mi_recordset
            '                .ActiveConnection = mi_conexion
            '                .CursorLocation = adUseClient
            '                .CursorType = adOpenStatic
            '                .LockType = adLockOptimistic
            '                .Source = Query
            '            End With
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta238 '" & Combo1.Text & "'", mi_conexion, mi_recordset, False, False)
        
            Set Label9.DataSource = mi_recordset
            Label9.DataField = "CveTela"
            Label9 = Label9
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            If Label9 <> "" Then
           
                cmdNuevo.Caption = "Limpiar"
                cmdCalcula.Enabled = True
                Combo1.Enabled = False
                Grid2.Enabled = True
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
        
            Else
                MsgBox "La Clave de Tela no existe, selecciona una del combo", vbCritical, "Tela Invalida"
                Combo1.SetFocus
            End If
        End If

    Else
        cmdNuevo.Caption = "Nuevo"
        Combo1.Enabled = True
        Text1.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        OcultarControles
        
        i = 1

        For i = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Then
                Grid2.Clear
                Grid2.TextMatrix(0, 1) = Space(5) & "Modelo"
                Grid2.TextMatrix(0, 2) = Space(3) & "Cantidad"
                Grid2.TextMatrix(0, 3) = Space(8) & "Tela"
                Grid2.TextMatrix(0, 4) = Space(8) & "Forro"
            End If

        Next

        Grid2.Enabled = False
        cmdCalcula.Enabled = False
        LlenaCombo1
    End If

End Sub

Private Sub cmdCalcula_Click()

    'OcultarControles
    If Combo1.Text = "" Then
        MsgBox "Proporcione la Clave de la Tela", vbInformation + vbOKOnly
        Combo1.SetFocus

        Exit Sub
    
    ElseIf Combo4.Text = "" Then
        MsgBox "Seleccione un Modelo", vbInformation + vbOKOnly

        If Combo4.Visible = True Then
            Combo4.SetFocus
        End If

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Proporcione la Cantidad de Prendas X Modelo", vbInformation + vbOKOnly

        If Text2.Visible = True Then
            Text2.SetFocus
        End If

        Exit Sub
    
    Else
        CalculaTotal
        Text1.Text = ConsumoXPrenda
        Text3.Text = ConsumoForro
    End If

End Sub

Public Sub CalculaTotal()

    For i = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" Then
              
            Set mi_recordset = New ADODB.Recordset
            
            'ist131009
            '            Query = "SELECT ConsTela, ConsForro FROM TPrendas WHERE NoPrenda = '" & Grid2.TextMatrix(i, 1) & "'"
            '            mi_recordset.ActiveConnection = mi_conexion
            '            mi_recordset.CursorLocation = adUseClient
            '            mi_recordset.CursorType = adOpenStatic
            '            mi_recordset.LockType = adLockOptimistic
            '            mi_recordset.Source = Query
            '            mi_recordset.Open Options:=adCmdText
            
            Call usersesion.Consulta("Execute Consulta239 '" & Grid2.TextMatrix(i, 1) & "'", mi_conexion, mi_recordset, False, False)
            
            Set Label10.DataSource = mi_recordset
            Label10.DataField = "ConsTela"
            Set Label11.DataSource = mi_recordset
            Label11.DataField = "ConsForro"
            
            If IsNull(Label10) = True Or Label10 = "" Then
                Label10 = 0
            Else
                Label10 = Label10
            End If
            
            If IsNull(Label11) = True Or Label11 = "" Then
                Label11 = 0
            Else
                Label11 = Label11
            End If
            
            mi_recordset.Close
            Set mi_recordset = Nothing
            
            'Obtiene la linea de la tela,
            'y si es a cuadros le suma 10cm al consumo de la lista de materiales
            
            lineaCD = Right(Text4, 2)

            If lineaCD = "CD" Then
                consumt = Label10 + 0.1
                tott = consumt * Grid2.TextMatrix(i, 2)
            Else
                consumt = Label10
                tott = consumt * Grid2.TextMatrix(i, 2)
            End If
            
            'Obtiene el tipo de tela, de la linea, y si la tela es de poliéster y se trata de un pantalón,
            'le resta 40cm del forro
            consumf = Label11
            '            If Grid2.TextMatrix(i, 1) > 299 And Grid2.TextMatrix(i, 1) < 400 Then
            '                LineaP = Mid(Text4, 3, 1)
            '                If LineaP = "P" Then
            '                    consumf = Label11 - 0.4
            '                    totf = consumf * Grid2.TextMatrix(i, 2)
            '                End If
            '            End If
            totf = consumf * Grid2.TextMatrix(i, 2)
            
            Diferencia = 1.5 - Text5
            ConsumoDif = Diferencia * Grid2.TextMatrix(i, 2)
            ConsumoTela = tott + ConsumoDif
            
            If i = 1 Then
                ConsumoXPrenda = ConsumoTela
                ConsumoForro = totf
            ElseIf Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" Then
                ConsumoXPrenda = ConsumoXPrenda + ConsumoTela
                ConsumoForro = ConsumoForro + totf
            End If
        End If

    Next

End Sub

