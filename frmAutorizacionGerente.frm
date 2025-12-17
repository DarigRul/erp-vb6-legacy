VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmAutorizacionGerente 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Autorización Gerente"
   ClientHeight    =   2235
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4920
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
   ScaleHeight     =   2235
   ScaleWidth      =   4920
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdAceptar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Aceptar"
      Default         =   -1  'True
      Height          =   735
      Left            =   1500
      MouseIcon       =   "frmAutorizacionGerente.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmAutorizacionGerente.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   1440
      Width           =   855
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Index           =   0
      Left            =   2580
      MouseIcon       =   "frmAutorizacionGerente.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmAutorizacionGerente.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1440
      Width           =   855
   End
   Begin VB.TextBox txtClaveAutorizacion 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   15.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   420
      IMEMode         =   3  'DISABLE
      Left            =   1440
      PasswordChar    =   "#"
      TabIndex        =   1
      Top             =   780
      Width           =   1935
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   600
      Top             =   750
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4920
      DesignHeight    =   2235
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   90
      OleObjectBlob   =   "frmAutorizacionGerente.frx":1FA8
      Top             =   750
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Digite la Clave de Autorización"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   14.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      Left            =   420
      TabIndex        =   0
      Top             =   240
      Width           =   4215
   End
End
Attribute VB_Name = "frmAutorizacionGerente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim vsQuery      As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim vRegistro    As Integer

Private Sub cmdAceptar_Click()

    Dim vsClaveOriginal As String

    Dim vsClaveDigitada As String
  
    If Trim(txtClaveAutorizacion.Text) = "" Then
        MsgBox "Digita la clave de autorización", Box_Exclamacion, "Aviso"

        Exit Sub

    End If
  
    vsClaveDigitada = Trim(txtClaveAutorizacion.Text)
  
    Call usersesion.conecta(mi_conexion, Error)
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ListadoGerentes ", mi_conexion, mi_recordset, False, False)
  
    Do While Not mi_recordset.EOF
        vsClaveOriginal = DesencriptaCadena(mi_recordset.Fields("CveAutorizacion"))

        If vsClaveOriginal = vsClaveDigitada Then
            oDatosAutorizacion.Autorizacion = True
            oDatosAutorizacion.GerenteId = mi_recordset.Fields("GerenteId")
            oDatosAutorizacion.Usuario = mi_recordset.Fields("NombreGerente")
            oDatosAutorizacion.Fecha = FechaHoraActual
            Unload Me

            Exit Sub

        End If

        mi_recordset.MoveNext
    Loop
  
    MsgBox "Clave de Autorización errónea", Box_Exclamacion, "Aviso"
    txtClaveAutorizacion.Text = ""
    txtClaveAutorizacion.SetFocus
End Sub

Private Sub cmdSalir_Click(Index As Integer)
    Unload Me
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
End Sub

