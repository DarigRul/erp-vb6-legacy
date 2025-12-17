VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form AbrirImpresion 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Abrir Impresión"
   ClientHeight    =   3090
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3480
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "abreimpresion.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3090
   ScaleWidth      =   3480
   StartUpPosition =   1  'CenterOwner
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
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1800
      PasswordChar    =   "*"
      TabIndex        =   3
      Top             =   1560
      Width           =   1455
   End
   Begin VB.CommandButton cmdAbrir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Abrir"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   840
      Picture         =   "abreimpresion.frx":0442
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2160
      Width           =   735
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Parcialidad"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   1455
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Factura"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
   Begin VB.TextBox Text1 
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
      ForeColor       =   &H00000000&
      Height          =   285
      Left            =   1800
      TabIndex        =   2
      Top             =   1200
      Width           =   1455
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cerrar"
      Height          =   735
      Left            =   1920
      MouseIcon       =   "abreimpresion.frx":07A3
      MousePointer    =   99  'Custom
      Picture         =   "abreimpresion.frx":0AAD
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Salir de la Ventana"
      Top             =   2160
      Width           =   735
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "abreimpresion.frx":0DB7
      Top             =   0
   End
   Begin VB.Label Label12 
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   2280
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Contraseña:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   120
      TabIndex        =   7
      Top             =   1560
      Width           =   1335
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Documento:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1200
      Width           =   1575
   End
   Begin VB.Image Image7 
      Height          =   855
      Left            =   1680
      Picture         =   "abreimpresion.frx":0FEB
      Stretch         =   -1  'True
      Top             =   120
      Width           =   1665
   End
End
Attribute VB_Name = "AbrirImpresion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim mi_comando   As Command

Private Sub Check1_Click()

    If Check1.value = 1 Then
        Check2.value = 0
        Check2.Enabled = False
    Else
        Check2.value = 0
        Check2.Enabled = True
    End If

End Sub

Private Sub Check2_Click()

    If Check2.value = 1 Then
        Check1.value = 0
        Check1.Enabled = False
    Else
        Check1.value = 0
        Check1.Enabled = True
    End If

End Sub

Private Sub cmdAbrir_Click()
    
    If Check1.value = 0 And Check2.value = 0 Then
        MsgBox "Seleccione un tipo de documento: Factura o Parcialiadad", vbInformation, "Uniformes Altima"
        Check1.SetFocus

        Exit Sub
    
    ElseIf Text1.Text = "" Then
        MsgBox "Introduce un No. de documento", vbInformation, "Uniformes Altima"
        Text1.SetFocus

        Exit Sub
    
    ElseIf Text2.Text = "" Then
        MsgBox "Introduce la contraseña", vbInformation, "Uniformes Altima"
        Text2.SetFocus

        Exit Sub
    
    Else
        
        'Si el password no es correcto
        If Text2.Text <> "CHANGEDOC" Then
            MsgBox "La clave de Acceso no es valida, Introduce la clave correcta o pidesela a tu Administrador", vbCritical, "Acceso no Autorizado"
            Text2.Text = ""
            Text2.SetFocus
        Else
            'Consulta para saber si el password es correcto
            Set mi_recordset = New ADODB.Recordset
            
            If Check1.value = 1 Then
                Call usersesion.Consulta("Execute VerificaStatusImpresionFacPar " & "1," & Text1.Text, mi_conexion, mi_recordset, False, False)
            ElseIf Check2.value = 1 Then
                Call usersesion.Consulta("Execute VerificaStatusImpresionFacPar " & "2," & Text1.Text, mi_conexion, mi_recordset, False, False)
            End If
            
            Set Label12.DataSource = mi_recordset
            Label12.DataField = "Status"
            Label12 = Label12
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            'si el pedido existe y esta cerrado
            If Label12 <> "" Then
                
                'Cambiar el status
                Dim registro As Integer

                Set mi_recordset = New ADODB.Recordset 'ist011009
                Set mi_comando = New ADODB.Command
                registro = 0
                
                If Check1.value = 1 Then
                    Call usersesion.ActualizarDatos("Execute CambiarStatusImpresionFacPar " & "1," & Text1.Text, mi_conexion, mi_comando, registro, False)
                ElseIf Check2.value = 1 Then
                    Call usersesion.ActualizarDatos("Execute CambiarStatusImpresionFacPar " & "2," & Text1.Text, mi_conexion, mi_comando, registro, False)
                End If
                
                MsgBox "Ahora puede volver a realizar la reimpresión", vbInformation, "Acceso Autorizado"
                Text2.Text = ""
                Text1.Text = ""
                Check1.value = 0
                Check2.value = 0
                Text1.SetFocus
            Else
                MsgBox "El Documento no existe o su Status esta disponible para imprimir", vbCritical, "Uniformes Altima"
                Text2.Text = ""
                Text1.Text = ""
                Text2.SetFocus
            End If
        End If
    End If

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    'Establecer propiedades iniciales a los controles
    Text2.MaxLength = 9
    Text1.MaxLength = 15
End Sub

Private Sub Form_Unload(Cancel As Integer)
    ' Siempre es recomendable asignar Nothing al formulario...
    Set AbrirImpresion = Nothing
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub cmdCerrar_Click()
    'Cierra la conexion de la bd y la ventana
    
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Text2_KeyUp(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyF12 And Shift = 1 Then
        If Text2.SelLength = Len(Text2.Text) Then
            Text2.PasswordChar = ""
        Else
            Text2.PasswordChar = "*"
        End If

    Else
        Text2.PasswordChar = "*"
    End If

End Sub
