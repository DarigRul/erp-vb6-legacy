VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form RepRePrenFact 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Resumen de Prendas Facturadas"
   ClientHeight    =   2400
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3870
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2400
   ScaleWidth      =   3870
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      ForeColor       =   &H00000000&
      Height          =   315
      Left            =   1088
      TabIndex        =   3
      Top             =   720
      Width           =   1695
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   495
      Index           =   1
      Left            =   2288
      TabIndex        =   2
      Top             =   1440
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Vista Previa"
      Default         =   -1  'True
      Height          =   495
      Index           =   0
      Left            =   368
      TabIndex        =   1
      Top             =   1440
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   3240
      OleObjectBlob   =   "RepRePrenFact.frx":0000
      Top             =   720
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Indique el año a imprimir"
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
      Width           =   3375
   End
End
Attribute VB_Name = "RepRePrenFact"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Error        As Boolean

Private Sub combo1_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub Command1_Click(Index As Integer)

    Select Case Index

        Case 0

            If Len(Combo1.Text) <= 0 Then
                MsgBox "Debe de indicar el año a imprimir", Box_Informacion
                Combo1.SetFocus

                Exit Sub

            End If
      
            'Inicia el proceso de impresión
      
            ImprimirDocumento Me, 2, Trim(Combo1.Text)
      
            Unload Me

        Case 1
      
            Unload Me
    End Select

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    Me.Caption = "Resumen Prendas Facturadas"
  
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
  
    Set RepRePrenFact = Nothing
End Sub

Private Sub LlenaCombo1()

    With Combo1
        .Clear
        Set mi_recordset = New ADODB.Recordset
    
        Call usersesion.Consulta("Execute ObtenerAnosFact", mi_conexion, mi_recordset, False, False)

        If Not mi_recordset.EOF Then
            Me.Combo1.Text = mi_recordset.Fields("Ano")
      
            Do While Not mi_recordset.EOF
                Me.Combo1.AddItem mi_recordset.Fields("Ano")
                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

