VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmFamiliaPrenda 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Familia de Prenda"
   ClientHeight    =   4185
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5700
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4185
   ScaleWidth      =   5700
   StartUpPosition =   2  'CenterScreen
   Begin ActiveResizer.SSResizer SSResizer1 
      Left            =   4530
      Top             =   1260
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5700
      DesignHeight    =   4185
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   1830
      MouseIcon       =   "frmFamiliaPrenda.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmFamiliaPrenda.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Guardar un Registro"
      Top             =   3300
      Width           =   735
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   3480
      MouseIcon       =   "frmFamiliaPrenda.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmFamiliaPrenda.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Salir de la Ventana"
      Top             =   3300
      Width           =   735
   End
   Begin VB.CheckBox chkActiva 
      Caption         =   "Activa"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   3240
      TabIndex        =   1
      Top             =   990
      Width           =   1155
   End
   Begin VB.TextBox txtDescripcionImpresa 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   420
      TabIndex        =   3
      Top             =   2850
      Width           =   4875
   End
   Begin VB.TextBox txtClave 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   390
      MaxLength       =   5
      TabIndex        =   0
      Top             =   1230
      Width           =   1065
   End
   Begin VB.TextBox txtDescripcion 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   390
      TabIndex        =   2
      Top             =   2040
      Width           =   4785
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   4440
      OleObjectBlob   =   "frmFamiliaPrenda.frx":1FA8
      Top             =   780
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkiClave 
      Height          =   285
      Left            =   390
      OleObjectBlob   =   "frmFamiliaPrenda.frx":21DC
      TabIndex        =   6
      Top             =   900
      Width           =   675
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkiDescripción 
      Height          =   285
      Left            =   390
      OleObjectBlob   =   "frmFamiliaPrenda.frx":2244
      TabIndex        =   7
      Top             =   1710
      Width           =   1305
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   285
      Left            =   420
      OleObjectBlob   =   "frmFamiliaPrenda.frx":22B8
      TabIndex        =   8
      Top             =   2520
      Width           =   2835
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Familia de Prenda"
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
      Left            =   1358
      TabIndex        =   9
      Top             =   240
      Width           =   2985
   End
End
Attribute VB_Name = "frmFamiliaPrenda"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim vnFamiliaPrendaID As Long

Dim vsAccion As String
Dim usersesion As New Procesos
Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim vsQuery As String
Dim mi_comando As Command
Dim Error As Boolean
Dim vRegistro As Integer

Private Sub cmdCerrar_Click()
  Unload Me
End Sub

Private Sub cmdGuardar_Click()
  
  If Not VerificaDatos Then Exit Sub
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  
  Error = False
  
  If vsAccion = "Nuevo" Then
  
    vsQuery = "Execute AgregaFamiliaPrenda "
    vsQuery = vsQuery & " '" & Trim(txtClave.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcion.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcionImpresa.Text) & "', "
    If chkActiva.value = 1 Then
      vsQuery = vsQuery & " 'S', "
    Else
      vsQuery = vsQuery & " 'N', "
    End If
    vsQuery = vsQuery & " 'S', "
    vsQuery = vsQuery & " '" & AUsuario & "' "
    
    Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
  
  ElseIf vsAccion = "Editar" Then
    
    vsQuery = "Execute ActualizarFamiliaPrenda "
    vsQuery = vsQuery & vnFamiliaPrendaID & ", "
    vsQuery = vsQuery & " '" & Trim(txtClave.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcion.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcionImpresa.Text) & "', "
    If chkActiva.value = 1 Then
      vsQuery = vsQuery & " 'S', "
    Else
      vsQuery = vsQuery & " 'N', "
    End If
    vsQuery = vsQuery & " '" & AUsuario & "' "
    
    Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
  
  End If
  
  MsgBox "Familia de prendas guardada exitosamente.", vbOKOnly + vbInformation, "Aviso"
  
  Unload Me
  
End Sub

Private Sub Form_Load()
  vsAccion = frmCatalogoFamiliasPrendas.vsAccion
  Select Case vsAccion
    Case "Nuevo"
      vnFamiliaPrendaID = 0
      cmdGuardar.Visible = True
      lblTitulo.Caption = "Creación de " & lblTitulo.Caption
    Case "Editar"
      vnFamiliaPrendaID = frmCatalogoFamiliasPrendas.mi_recordset.Fields("ID")
      Call TraeDatos(vnFamiliaPrendaID)
      cmdGuardar.Visible = True
      lblTitulo.Caption = "Edición de " & lblTitulo.Caption
    Case "Consultar"
      vnFamiliaPrendaID = frmCatalogoFamiliasPrendas.mi_recordset.Fields("ID")
      Call TraeDatos(vnFamiliaPrendaID)
      cmdGuardar.Visible = False
      lblTitulo.Caption = "Consulta de " & lblTitulo.Caption
  End Select
  
  Aplicar_skin Me
  
End Sub

Private Sub TraeDatos(vnFamiliaPrendaID As Long)
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  Call usersesion.Consulta("Execute BuscaFamiliasPrendas '', " & vnFamiliaPrendaID, mi_conexion, mi_recordset, False, False)
  
  txtClave.Text = mi_recordset.Fields("Clave")
  txtDescripcion.Text = mi_recordset.Fields("Descripcion")
  txtDescripcionImpresa.Text = mi_recordset.Fields("DescripcionImpresa")
  If mi_recordset.Fields("Activo") = "S" Then
    chkActiva.value = 1
  Else
    chkActiva.value = 0
  End If
  
End Sub

Private Function VerificaDatos() As Boolean
  
  VerificaDatos = True
  
  If Trim(txtClave.Text) = "" Then
    MsgBox "Falta capturar la clave", Box_Exclamacion, "Faltan Datos"
    txtClave.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtDescripcion.Text) = "" Then
    MsgBox "Falta capturar la descripción", Box_Exclamacion, "Faltan Datos"
    txtDescripcion.SetFocus
    VerificaDatos = False
    Exit Function
  ElseIf Trim(txtDescripcionImpresa.Text) = "" Then
    MsgBox "Falta capturar la descripción impresa", Box_Exclamacion, "Faltan Datos"
    txtDescripcionImpresa.SetFocus
    VerificaDatos = False
    Exit Function
  End If
  
  If Not VerificaExistencia Then
    VerificaDatos = False
  End If
  
  
End Function

Private Function VerificaExistencia() As Boolean
  VerificaExistencia = True
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  
  vsQuery = "Execute VerificarExistenciaFamiliaPrenda "
  vsQuery = vsQuery & vnFamiliaPrendaID & ", '" & Trim(txtClave.Text) & "'"
  
  Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, Error, True)
  
  If Not (mi_recordset.EOF And mi_recordset.BOF) Then
    VerificaExistencia = False
    MsgBox "Ya existe esa familia de prendas", Box_Exclamacion, "Aviso"
    txtClave.SetFocus
  End If
  
End Function
