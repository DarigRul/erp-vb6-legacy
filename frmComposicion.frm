VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmComposicion 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Composición de Tela"
   ClientHeight    =   3105
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6285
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
   ScaleHeight     =   3105
   ScaleWidth      =   6285
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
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
      Height          =   330
      Left            =   2220
      MaxLength       =   5
      TabIndex        =   1
      Top             =   840
      Width           =   2025
   End
   Begin VB.TextBox txtDescripcion 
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
      Left            =   2220
      MaxLength       =   50
      TabIndex        =   3
      Top             =   1320
      Width           =   3945
   End
   Begin VB.TextBox txtDescripcionImpresa 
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
      Left            =   2220
      MaxLength       =   50
      TabIndex        =   4
      Top             =   1770
      Width           =   3945
   End
   Begin VB.CheckBox chkActivo 
      Caption         =   "Activa"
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
      Left            =   180
      TabIndex        =   2
      Top             =   870
      Width           =   975
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Guardar"
      Height          =   735
      Left            =   3480
      MouseIcon       =   "frmComposicion.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmComposicion.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Guardar un Registro"
      Top             =   2250
      Width           =   735
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   5250
      MouseIcon       =   "frmComposicion.frx":07D1
      MousePointer    =   99  'Custom
      Picture         =   "frmComposicion.frx":0ADB
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir de la Ventana"
      Top             =   2280
      Width           =   735
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   1050
      Top             =   2250
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6285
      DesignHeight    =   3105
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   420
      OleObjectBlob   =   "frmComposicion.frx":0DE5
      Top             =   2250
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Composición de Tela"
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
      Left            =   1395
      TabIndex        =   9
      Top             =   150
      Width           =   3495
   End
   Begin VB.Label Label1 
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
      Left            =   1380
      TabIndex        =   8
      Top             =   900
      Width           =   660
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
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
      Left            =   180
      TabIndex        =   7
      Top             =   1350
      Width           =   1170
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción Impresa:"
      BeginProperty Font 
         Name            =   "Arial"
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
      Top             =   1800
      Width           =   2145
   End
End
Attribute VB_Name = "frmComposicion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim vnComposicionID As Long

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
  
    vsQuery = "Execute AgregarComposicion "
    vsQuery = vsQuery & " '" & Trim(txtClave.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcion.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcionImpresa.Text) & "', "
    If chkActivo.value = 1 Then
      vsQuery = vsQuery & " 'S', "
    Else
      vsQuery = vsQuery & " 'N', "
    End If
    vsQuery = vsQuery & " '" & AUsuario & "' "
    
    Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
  
  ElseIf vsAccion = "Editar" Then
    
    vsQuery = "Execute ActualizarComposicion "
    vsQuery = vsQuery & vnComposicionID & ", "
    vsQuery = vsQuery & " '" & Trim(txtClave.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcion.Text) & "', "
    vsQuery = vsQuery & " '" & Trim(txtDescripcionImpresa.Text) & "', "
    If chkActivo.value = 1 Then
      vsQuery = vsQuery & " 'S', "
    Else
      vsQuery = vsQuery & " 'N', "
    End If
    vsQuery = vsQuery & " '" & AUsuario & "' "
    
    Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
  
  End If
  
  MsgBox "Composición guardada exitosamente.", vbOKOnly + vbInformation, "Aviso"
  
  Unload Me
  
End Sub

Private Sub Form_Load()
  vsAccion = lstCatComposiciones.vsAccion
  Select Case vsAccion
    Case "Nuevo"
      vnComposicionID = 0
      cmdGuardar.Visible = True
      lblTitulo.Caption = "Creación de " & lblTitulo.Caption
    Case "Editar"
      vnComposicionID = lstCatComposiciones.Adodc(0).Recordset.Fields("FamComposicionID")
      Call TraeDatos(vnComposicionID)
      cmdGuardar.Visible = True
      lblTitulo.Caption = "Edición de " & lblTitulo.Caption
    Case "Consultar"
      vnComposicionID = lstCatComposiciones.Adodc(0).Recordset.Fields("FamComposicionID")
      Call TraeDatos(vnComposicionID)
      cmdGuardar.Visible = False
      lblTitulo.Caption = "Consulta de " & lblTitulo.Caption
  End Select
  
  Aplicar_skin Me
  
End Sub

Private Sub TraeDatos(vnComposicionID As Long)
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  Call usersesion.Consulta("Execute BuscarComposicion " & vnComposicionID, mi_conexion, mi_recordset, False, False)
  
  txtClave.Text = mi_recordset.Fields("CveFamComposicion")
  txtDescripcion.Text = mi_recordset.Fields("Descripcion")
  txtDescripcionImpresa.Text = mi_recordset.Fields("DescripcionImpresa")
  If mi_recordset.Fields("Activo") = "S" Then
    chkActivo.value = 1
  Else
    chkActivo.value = 0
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
  
  vsQuery = "Execute VerificarExistenciaComposicion "
  vsQuery = vsQuery & vnComposicionID & ", '" & Trim(txtClave.Text) & "'"
  
  Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, Error, True)
  
  If Not (mi_recordset.EOF And mi_recordset.BOF) Then
    VerificaExistencia = False
    MsgBox "Ya existe esa clave de composición", Box_Exclamacion, "Aviso"
    txtClave.SetFocus
  End If
  
End Function
