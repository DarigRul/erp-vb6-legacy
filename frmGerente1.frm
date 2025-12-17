VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmGerente1 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Gerente"
   ClientHeight    =   5730
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4620
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5730
   ScaleWidth      =   4620
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "frmGerente1.frx":0000
      Left            =   1860
      List            =   "frmGerente1.frx":0002
      TabIndex        =   16
      Top             =   4200
      Width           =   2415
   End
   Begin VB.TextBox txtClaveAutorizacion2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2430
      MaxLength       =   100
      PasswordChar    =   "#"
      TabIndex        =   14
      Top             =   3390
      Width           =   1875
   End
   Begin VB.TextBox txtClaveAutorizacion 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      IMEMode         =   3  'DISABLE
      Left            =   2430
      MaxLength       =   100
      PasswordChar    =   "#"
      TabIndex        =   12
      Top             =   2910
      Width           =   1875
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Cerrar"
      Height          =   795
      Left            =   2588
      MouseIcon       =   "frmGerente1.frx":0004
      MousePointer    =   99  'Custom
      Picture         =   "frmGerente1.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Salir de la Ventana"
      Top             =   4770
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Guardar"
      Height          =   795
      Left            =   1298
      MouseIcon       =   "frmGerente1.frx":0618
      MousePointer    =   99  'Custom
      Picture         =   "frmGerente1.frx":0922
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Guardar un Registro"
      Top             =   4770
      Width           =   735
   End
   Begin VB.CheckBox chkActivo 
      Caption         =   "Activo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   8
      Top             =   1020
      Width           =   975
   End
   Begin VB.TextBox txtNombre 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   990
      MaxLength       =   100
      TabIndex        =   7
      Top             =   2430
      Width           =   3345
   End
   Begin VB.TextBox txtPuesto 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   990
      MaxLength       =   50
      TabIndex        =   5
      Top             =   1950
      Width           =   3345
   End
   Begin VB.TextBox txtGrupo 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   990
      MaxLength       =   50
      TabIndex        =   3
      Top             =   1470
      Width           =   3345
   End
   Begin VB.TextBox txtClave 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   990
      MaxLength       =   5
      TabIndex        =   1
      Top             =   990
      Width           =   1575
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   4050
      Top             =   150
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4620
      DesignHeight    =   5730
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   3540
      OleObjectBlob   =   "frmGerente1.frx":0DE9
      Top             =   150
   End
   Begin VB.Label Label32 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario al que pertenece"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1860
      TabIndex        =   17
      Top             =   3900
      Width           =   2400
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Gerente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   1643
      TabIndex        =   15
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label Label6 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Confirma Clave:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   840
      TabIndex        =   13
      Top             =   3420
      Width           =   1530
   End
   Begin VB.Label Label5 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de Autorización:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   210
      TabIndex        =   11
      Top             =   2940
      Width           =   2160
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Nombre:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   150
      TabIndex        =   6
      Top             =   2460
      Width           =   810
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Puesto:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   240
      TabIndex        =   4
      Top             =   1980
      Width           =   705
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Grupo:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   210
      TabIndex        =   2
      Top             =   1500
      Width           =   735
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   300
      TabIndex        =   0
      Top             =   1020
      Width           =   660
   End
End
Attribute VB_Name = "frmGerente1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim vnGerenteID As Long

Dim vsAccion As String
Dim usersesion As New Procesos
Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim vsQuery As String
Dim mi_comando As Command
Dim Error As Boolean
Dim vRegistro As Integer

Dim vUsuarioId As Integer

Private Sub Combo1_Click(Index As Integer)
    vUsuarioId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
End Sub

Private Sub Combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdCerrar_Click()
  Unload Me
End Sub

Private Sub cmdGuardar_Click()
  
  If Not VerificaDatos Then Exit Sub
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  
  Error = False
  
  If vsAccion = "Nuevo" Then
  
    vsQuery = "Execute AgregarGerente "
    vsQuery = vsQuery & " '" & Trim(txtClave.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtGrupo.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtPuesto.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtNombre.Text) & "', "
    vsQuery = vsQuery & " '" & EncriptaCadena(Trim(txtClaveAutorizacion.Text)) & "', "
    If chkActivo.value = 1 Then
      vsQuery = vsQuery & " 'S', "
    Else
      vsQuery = vsQuery & " 'N', "
    End If
    vsQuery = vsQuery & " '" & oUsuario.Usuario & "', "
    vsQuery = vsQuery & " " & vUsuarioId & " "
    
    Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
  
  ElseIf vsAccion = "Editar" Then
    
    vsQuery = "Execute ActualizarGerente "
    vsQuery = vsQuery & vnGerenteID & ", "
    vsQuery = vsQuery & " '" & Trim(txtClave.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtGrupo.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtPuesto.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtNombre.Text) & "', "
    vsQuery = vsQuery & " '" & EncriptaCadena(Trim(txtClaveAutorizacion.Text)) & "', "
    If chkActivo.value = 1 Then
      vsQuery = vsQuery & " 'S', "
    Else
      vsQuery = vsQuery & " 'N', "
    End If
    vsQuery = vsQuery & " '" & oUsuario.Usuario & "', "
    vsQuery = vsQuery & " " & vUsuarioId & " "
    
    Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
  
  End If
  
  MsgBox "Gerente guardado exitosamente.", vbOKOnly + vbInformation, "Aviso"
  
  Unload Me
  
End Sub

Private Sub Form_Load()
    vsAccion = lstCatGerentes.vsAccion
    vUsuarioId = 0
    LlenaCombo1 0
    
    Select Case vsAccion

        Case "Nuevo"
            vnGerenteID = 0
            Combo1(0).Text = "Sin Definir"
            cmdGuardar.Visible = True
            lblTitulo.Caption = "Creación de " & lblTitulo.Caption

        Case "Editar"
            vnGerenteID = lstCatGerentes.Adodc(0).Recordset.Fields("GerenteID")
            Call TraeDatos(vnGerenteID)
            cmdGuardar.Visible = True
            lblTitulo.Caption = "Edición de " & lblTitulo.Caption

        Case "Consultar"
            vnGerenteID = lstCatGerentes.Adodc(0).Recordset.Fields("GerenteID")
            Call TraeDatos(vnGerenteID)
            cmdGuardar.Visible = False
            lblTitulo.Caption = "Consulta de " & lblTitulo.Caption
    End Select
  
    Aplicar_skin Me
  
End Sub

Private Sub TraeDatos(vnGerenteID As Long)
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  Call usersesion.Consulta("Execute BuscarGerente " & vnGerenteID, mi_conexion, mi_recordset, False, False)
  
  txtClave.Text = mi_recordset.Fields("CveGerente")
  txtGrupo.Text = mi_recordset.Fields("Grupo")
  txtPuesto.Text = mi_recordset.Fields("Puesto")
  txtNombre.Text = mi_recordset.Fields("NombreGerente")
  txtClaveAutorizacion.Text = DesencriptaCadena(mi_recordset.Fields("CveAutorizacion"))
  txtClaveAutorizacion2 = txtClaveAutorizacion.Text
  If mi_recordset.Fields("Activo") = "S" Then
    chkActivo.value = 1
  Else
    chkActivo.value = 0
  End If
  Combo1(0).Text = mi_recordset.Fields("Usuario")
  
End Sub

Private Function VerificaDatos() As Boolean
  
  VerificaDatos = True
  
  If Trim(txtClave.Text) = "" Then
    MsgBox "Falta capturar la clave", Box_Exclamacion, "Faltan Datos"
    txtClave.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtGrupo.Text) = "" Then
    MsgBox "Falta capturar el grupo", Box_Exclamacion, "Faltan Datos"
    txtGrupo.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtPuesto.Text) = "" Then
    MsgBox "Falta capturar el puesto", Box_Exclamacion, "Faltan Datos"
    txtPuesto.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtNombre.Text) = "" Then
    MsgBox "Falta capturar el nombre", Box_Exclamacion, "Faltan Datos"
    txtNombre.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtClaveAutorizacion.Text) = "" Then
    MsgBox "Falta capturar la clave de autorización", Box_Exclamacion, "Faltan Datos"
    txtClaveAutorizacion.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtClaveAutorizacion2.Text) = "" Then
    MsgBox "Falta capturar la confirmación de clave de autorización", Box_Exclamacion, "Faltan Datos"
    txtClaveAutorizacion2.SetFocus
    VerificaDatos = False
    Exit Function
  End If
  
  If Not VerificaExistencia Then
    VerificaDatos = False
  End If
  
  If Not VerificaClaveAutorizacion Then
    VerificaDatos = False
  End If
  
End Function

Private Function VerificaExistencia() As Boolean
  VerificaExistencia = True
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  
  vsQuery = "Execute VerificarExistenciaGerente "
  vsQuery = vsQuery & vnGerenteID & ", '" & Trim(txtClave.Text) & "'"
  
  Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, Error, True)
  
  If Not (mi_recordset.EOF And mi_recordset.BOF) Then
    VerificaExistencia = False
    MsgBox "Ya existe esa clave de gerente", Box_Exclamacion, "Aviso"
    txtClave.SetFocus
  End If
  
End Function

Private Function VerificaClaveAutorizacion() As Boolean
    Dim vsCadenaDesencriptada As String
    Dim vsClaveNueva          As String
  
    VerificaClaveAutorizacion = True
  
    If Trim(txtClaveAutorizacion.Text) <> Trim(txtClaveAutorizacion2.Text) Then
        MsgBox "Diferente clave de autorización y confirmación", Box_Exclamacion, "Error"
        txtClaveAutorizacion.SetFocus
        VerificaClaveAutorizacion = False
        Exit Function
    Else
        vsClaveNueva = Trim(txtClaveAutorizacion.Text)
    End If
  
    Call usersesion.conecta(mi_conexion, Error)
  
    Set mi_recordset = New ADODB.Recordset
  
    vsQuery = "Execute ListadoGerentes"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, Error, True)
  
    Do While mi_recordset.EOF <> True
        vsCadenaDesencriptada = DesencriptaCadena(mi_recordset.Fields("CveAutorizacion"))

        If vsCadenaDesencriptada = vsClaveNueva Then
            MsgBox "La Clave de Autorización ya existe" & vbCrLf & vbCrLf & "Escribe otra Clave de Autorización", Box_Exclamacion, "Aviso"
            txtClaveAutorizacion.Text = ""
            txtClaveAutorizacion2.Text = ""
            txtClaveAutorizacion.SetFocus
            VerificaClaveAutorizacion = False
            Exit Function
        End If

        mi_recordset.MoveNext
    Loop
  
End Function

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)
    vUsuarioId = 0
    xQuery = "Execute ComboUsuarios"
  
    Call usersesion.conecta(mi_conexion, Error)
    
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop
        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With
End Sub

