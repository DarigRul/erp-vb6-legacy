VERSION 5.00
Begin VB.Form BAMuestras 
   BackColor       =   &H00C8BDA8&
   BorderStyle     =   5  'Sizable ToolWindow
   Caption         =   " Busqueda Avanzada de Muestras"
   ClientHeight    =   825
   ClientLeft      =   2565
   ClientTop       =   1035
   ClientWidth     =   5100
   ControlBox      =   0   'False
   LinkTopic       =   "Form5"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   825
   ScaleWidth      =   5100
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCerrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   4200
      Picture         =   "BAMuestras.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Aceptar"
      Top             =   120
      Width           =   615
   End
   Begin VB.ComboBox BACombo 
      BackColor       =   &H00C8BDA8&
      Height          =   315
      Left            =   960
      TabIndex        =   1
      Text            =   "BACombo"
      Top             =   360
      Width           =   3135
   End
   Begin VB.CommandButton cmdAceptar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Aceptar"
      BeginProperty Font 
         Name            =   "Book Antiqua"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   120
      Picture         =   "BAMuestras.frx":0342
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Aceptar"
      Top             =   120
      Width           =   615
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Seleccione la Muestra que desea buscar:"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H004A4A4A&
      Height          =   255
      Left            =   960
      TabIndex        =   3
      Top             =   120
      Width           =   3975
   End
   Begin VB.Label LID 
      Height          =   255
      Left            =   3600
      TabIndex        =   2
      Top             =   0
      Visible         =   0   'False
      Width           =   375
   End
End
Attribute VB_Name = "BAMuestras"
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

'ist011009 Dim rst As Recordset
'ist011009 Dim conexion As Connection
Dim rst                 As ADODB.Recordset

Dim conexion            As ADODB.Connection

Private NConecction     As String

Dim regresaid           As String

Private Sub BACombo_Change()

    Dim Var As Long

    'Busca cadbusca en el combo definido por combohwnd
        
    If BACombo.Visible = False Then
        
        Var = SendMessage(BACombo.hwnd, CB_FINDSTRING, -1, ByVal CStr(BACombo))

        If Var >= 0 Then
            BACombo.ListIndex = Var
            BACombo.SelStart = 1
        Else
            BACombo.Text = ""
        End If

    Else
        
        If Len(BACombo.Text) > 7 Then
            
            BACombo.Text = Left$(BACombo.Text, 7)
            BACombo.SelStart = Len(BACombo.Text)
        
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

            With BACombo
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

'Private Sub BACombo_KeyDown(KeyCode As Integer, _
'Shift As Integer)
'
'    If KeyCode = 13 Then
'        EditKeyCode Grid2, Combo1, KeyCode, Shift
'    End If
'End Sub

Private Sub BACombo_KeyPress(KeyAscii As Integer)
    'Si se Oprime la tecla Enter
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdAceptar_Click()

    If BACombo.Text <> "" Then
        'Consulta para traer los datos de acuerdo al No de Pedido
        Set rst = New ADODB.Recordset
        
        'ist011009
        '        With rst   'Abrir un Recordset
        '            .ActiveConnection = conexion
        '            .CursorLocation = adUseClient
        '            .CursorType = adOpenStatic
        '            .LockType = adLockReadOnly
        '            .Source = "SELECT NoMuestra" & _
        '            " FROM TMuestras" & _
        '            " WHERE NoMuestra='" & BACombo.Text & "';"
        '            .Open Options:=adCmdText
        '        End With
        
        Call usersesion.Consulta("Execute BuscarNumMuestra '" & BACombo.Text & "'", conexion, rst, False, False)
        
        If Not rst.EOF Then
            LID = rst("NoMuestra").value
        Else
            LID = ""
        End If
        
        rst.Close
        Set rst = Nothing
    Else
        LID = ""
    End If

    conexion.Close
    Set conexion = Nothing
    
    regresaid = LID
    
    Unload Me
End Sub

Public Sub Cargar(ByRef vsconecction As String)
    'Nueva Conexion
    NConecction = vsconecction
    
    cargacombo
    'Abre la ventana de busqueda avanzada de productos
    Me.Show 1
    
    vsconecction = regresaid
End Sub

Public Sub cargacombo()
    'Establece la conexion con la bd
    Set conexion = New ADODB.Connection
    conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source= " & NConecction & ";Persist Security Info=False"
    conexion.Open

    'Procedimiento que llena el combo con los productos de la bd
    With BACombo
        .Clear
        'Crear Recordset
        Set rst = New ADODB.Recordset
        
        'ist011009
        '        With rst   'Abrir un Recordset
        '                .ActiveConnection = conexion
        '                .CursorLocation = adUseClient
        '                .CursorType = adOpenStatic
        '                .LockType = adLockReadOnly
        '                .Source = "SELECT NoMuestra" & _
        '                " FROM TMuestras ORDER BY NoMuestra;"
        '        End With
        '        rst.Open Options:=adCmdText
        
        Call usersesion.Consulta("Execute BuscarMuestras", conexion, rst, False, False)
        
        While Not rst.EOF

            Me.BACombo.AddItem rst("NoMuestra").value
            rst.MoveNext

        Wend
    
        rst.Close  'Cerrar el Recordset
        Set rst = Nothing
    End With

End Sub

Private Sub cmdCerrar_Click()
        
    LID = 1
        
    regresaid = LID
    
    Unload Me
    
End Sub

