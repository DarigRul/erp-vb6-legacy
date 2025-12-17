VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form RepSdoClie 
   Caption         =   "Cartera de Cobraza"
   ClientHeight    =   2625
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5520
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   2625
   ScaleWidth      =   5520
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H00000000&
      Height          =   315
      Index           =   1
      Left            =   1275
      TabIndex        =   5
      Top             =   1260
      Width           =   4095
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Vista Previa"
      Default         =   -1  'True
      Height          =   495
      Index           =   0
      Left            =   1193
      TabIndex        =   3
      Top             =   1920
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   495
      Index           =   1
      Left            =   3113
      TabIndex        =   2
      Top             =   1920
      Width           =   1215
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H00000000&
      Height          =   315
      Index           =   0
      Left            =   1275
      TabIndex        =   1
      Top             =   720
      Width           =   4095
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   4425
      OleObjectBlob   =   "RepSdoClie.frx":0000
      Top             =   2040
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Mostrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   180
      TabIndex        =   6
      Top             =   1260
      Width           =   1035
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   180
      TabIndex        =   4
      Top             =   720
      Width           =   1035
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Seleccione el cliente a imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   5055
   End
End
Attribute VB_Name = "RepSdoClie"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Error        As Boolean

Dim ClienteId    As Integer

Dim TipoSaldoId  As Integer

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then
        'Clientes
        ClienteId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 1 Then
        'Tipos de saldo
        TipoSaldoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 1 Then
        KeyAscii = 0
    End If

End Sub

Private Sub Command1_Click(Index As Integer)

    Select Case Index

        Case 0

            If Len(Combo1(0).Text) <= 0 Then
                MsgBox "Debe de indicar el cliente a imprimir", Box_Informacion
                Combo1(0).Text = "Todos"
                Combo1(0).SetFocus

                Exit Sub

            ElseIf Len(Combo1(1).Text) <= 0 Then
                MsgBox "Debe de indicar el tipo de saldo a imprimir", Box_Informacion
                Combo1(1).Text = "Todos"
                Combo1(1).SetFocus

                Exit Sub

            End If
      
            'Inicia el proceso de impresión
      
            ImprimirDocumento Me, 5, "" & ClienteId & "," & TipoSaldoId & ""
      
            Unload Me

        Case 1
      
            Unload Me
    End Select

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    Me.Caption = "Cartera de Cobranza"
  
    'Establece la conexion con la bd
  
    Error = False
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, Error)
  
    If Error = True Then MsgBox "No hay conexion a la BD." & vbCrLf & vbCrLf & "¡Por favor cierra la ventana y avisale a tu administrador!", Box_Error, "Uniformes Altima": Exit Sub
  
    LlenaCombo1
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set RepSdoClie = Nothing
End Sub

Private Sub LlenaCombo1()
    'Clientes
  
    ClienteId = 0

    With Combo1(0)
        .Clear
    
        Set mi_recordset = New ADODB.Recordset

        Call usersesion.Consulta("Execute ObtenerClientesDeFacturas", mi_conexion, mi_recordset, False, False)

        If Not mi_recordset.EOF Then
            Combo1(0).Text = "Todos"

            Combo1(0).AddItem "Todos"
            Combo1(0).ItemData(Combo1(0).NewIndex) = 0

            Do While Not mi_recordset.EOF
                Combo1(0).AddItem Trim(Str(mi_recordset.Fields("NumCliente"))) & " - " & Trim(mi_recordset.Fields("NomCliente"))
                Combo1(0).ItemData(Combo1(0).NewIndex) = mi_recordset.Fields("NumCliente")
                mi_recordset.MoveNext
            Loop

        End If
    
        mi_recordset.Close
        Set mi_recordset = Nothing
    End With
  
    'Tipos de saldo
  
    TipoSaldoId = 0

    With Combo1(1)
        .Clear
        Combo1(1).Text = "Todos"
        Combo1(1).AddItem "Todos"
        Combo1(1).ItemData(Combo1(1).NewIndex) = 0
        Combo1(1).AddItem "Saldos en cero"
        Combo1(1).ItemData(Combo1(1).NewIndex) = 1
        Combo1(1).AddItem "Sin saldos en cero"
        Combo1(1).ItemData(Combo1(1).NewIndex) = 2
    End With

End Sub

