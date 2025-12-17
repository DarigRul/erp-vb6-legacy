VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form frmRegistro 
   Caption         =   "Actualización de Conexión"
   ClientHeight    =   4485
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6720
   ClipControls    =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   4485
   ScaleWidth      =   6720
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C8BDA8&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   3090
      MouseIcon       =   "frmRegistro.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmRegistro.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Guardar un Registro"
      Top             =   3570
      Width           =   735
   End
   Begin VB.TextBox txtServidor 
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
      Left            =   2040
      TabIndex        =   0
      Top             =   1110
      Width           =   2115
   End
   Begin VB.TextBox txtBase 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2040
      TabIndex        =   1
      Top             =   1440
      Width           =   2115
   End
   Begin VB.TextBox txtUsuario 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   2040
      PasswordChar    =   "#"
      TabIndex        =   2
      Top             =   1770
      Width           =   2115
   End
   Begin VB.TextBox txtPassword 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   2040
      PasswordChar    =   "#"
      TabIndex        =   3
      Top             =   2100
      Width           =   2115
   End
   Begin VB.TextBox txtRepAccess 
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
      Left            =   2040
      TabIndex        =   5
      Top             =   2760
      Width           =   4125
   End
   Begin VB.TextBox txtImagenes 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2040
      TabIndex        =   7
      Top             =   3090
      Width           =   4125
   End
   Begin VB.TextBox txtPuerto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   2040
      TabIndex        =   4
      Top             =   2430
      Width           =   2115
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   4530
      OleObjectBlob   =   "frmRegistro.frx":07D1
      Top             =   1710
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   0
      Left            =   960
      OleObjectBlob   =   "frmRegistro.frx":0A05
      TabIndex        =   6
      Top             =   1110
      Width           =   1035
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   1
      Left            =   960
      OleObjectBlob   =   "frmRegistro.frx":0A75
      TabIndex        =   8
      Top             =   1440
      Width           =   1035
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   2
      Left            =   960
      OleObjectBlob   =   "frmRegistro.frx":0ADD
      TabIndex        =   9
      Top             =   1770
      Width           =   1035
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   3
      Left            =   720
      OleObjectBlob   =   "frmRegistro.frx":0B4B
      TabIndex        =   10
      Top             =   2100
      Width           =   1275
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   4
      Left            =   960
      OleObjectBlob   =   "frmRegistro.frx":0BBF
      TabIndex        =   11
      Top             =   2430
      Width           =   1035
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   5
      Left            =   420
      OleObjectBlob   =   "frmRegistro.frx":0C2B
      TabIndex        =   12
      Top             =   2760
      Width           =   1575
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   6
      Left            =   630
      OleObjectBlob   =   "frmRegistro.frx":0CA1
      TabIndex        =   13
      Top             =   3090
      Width           =   1365
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   825
      Index           =   7
      Left            =   510
      OleObjectBlob   =   "frmRegistro.frx":0D11
      TabIndex        =   14
      Top             =   120
      Width           =   5505
   End
End
Attribute VB_Name = "frmRegistro"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim otQR           As cQueryReg

Dim vsLlaves()     As String

Dim viCont         As Integer

Dim viTotRegistros As Integer

Dim vsNombreValor  As String

Dim vsValor        As String

Dim vError         As eHKEYError

Dim vTipoValor     As eHKEYDataType

Dim vsResultados   As String

Dim viTotalExito   As Integer

Private Sub cmdGuardar_Click()
  
    'Inicializamos variables
    vsResultados = "Resultados: " & vbCrLf & vbCrLf
    vTipoValor = REG_SZ 'Tipo de dato texto
  
    'Asigna en el Registro el valor de "Servidor"
    vsNombreValor = "Servidor"
    vsValor = EncriptaCadena(Trim(txtServidor.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    viTotalExito = 0
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Servidor: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Servidor: Fallido" & vbCrLf
    End If
  
    'Asigna en el Registro el valor de "Base"
    vsNombreValor = "Base"
    vsValor = EncriptaCadena(Trim(txtBase.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Base: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Base: Fallido" & vbCrLf
    End If
    
    'Asigna en el Registro el valor de "Usuario"
    vsNombreValor = "Usuario"
    vsValor = EncriptaCadena(Trim(txtUsuario.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Usuario: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Usuario: Fallido" & vbCrLf
    End If
  
    'Asigna en el Registro el valor de "Password"
    vsNombreValor = "Password"
    vsValor = EncriptaCadena(Trim(txtPassword.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Password: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Password: Fallido" & vbCrLf
    End If
    
    'Asigna en el Registro el valor de "Puerto"
    vsNombreValor = "Puerto"
    vsValor = EncriptaCadena(Trim(txtPuerto.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Puerto: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Puerto: Fallido" & vbCrLf
    End If

    'Asigna en el Registro el valor de "RepAccess"
    vsNombreValor = "RepAccess"
    vsValor = EncriptaCadena(Trim(txtRepAccess.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Reportes Access: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Reportes Access: Fallido" & vbCrLf
    End If
  
    'Asigna en el Registro el valor de "Imagenes"
    vsNombreValor = "Imagenes"
    vsValor = EncriptaCadena(Trim(txtImagenes.Text))
    vError = otQR.SetReg(csRaiz, vsNombreValor, vsValor, , vTipoValor, True)
  
    If vError = ERROR_SUCCESS Then
        vsResultados = vsResultados & "Imagenes: Exitoso" & vbCrLf
        viTotalExito = viTotalExito + 1
    Else
        vsResultados = vsResultados & "Imagenes: Fallido" & vbCrLf
    End If
  
    '  MsgBox vsResultados, vbExclamation, "Registro"
  
    If viTotalExito = 7 Then
        Unload Me
    Else
        MsgBox "Error al guardar algunos datos.", vbCritical, "Error"
    End If

End Sub

Private Sub Form_Load()
    
    Aplicar_skin Me
  
    Set otQR = New cQueryReg
  
    'Traer todas las llaves contenidas en csRaiz y las guarda linealmente en vsllaves
    If otQR.EnumValues(vsLlaves(), csRaiz) Then

        'Ciclo que recore todos los valores de 2 en 2 porque
        'vsllaves tiene en vsllaves(1) el nombre de la llave1
        '             y en vsllaves(2) el valor de la llave 1 y asi sucesivamente
        For viCont = 1 To UBound(vsLlaves) Step 2

            If Trim(vsLlaves(viCont + 1)) <> "" Then

                Select Case Trim(vsLlaves(viCont))

                    Case "Servidor": txtServidor.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))

                    Case "Base": txtBase.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))

                    Case "Usuario": txtUsuario.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))

                    Case "Password": txtPassword.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))

                    Case "Puerto": txtPuerto.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))

                    Case "RepAccess": txtRepAccess.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))

                    Case "Imagenes": txtImagenes.Text = DesencriptaCadena(Trim(vsLlaves(viCont + 1)))
                End Select

            End If

        Next

    End If
  
    If Trim(txtServidor.Text) = "" Then
        txtServidor.BackColor = vbRed
        txtServidor.Text = "192.168.0.240"
    End If

    If Trim(txtBase.Text) = "" Then
        txtBase.BackColor = vbRed
        txtBase.Text = "Altima"
    End If

    If Trim(txtUsuario.Text) = "" Then
        txtUsuario.BackColor = vbRed
        txtUsuario.Text = "sa"
    End If

    If Trim(txtPassword.Text) = "" Then txtPassword.BackColor = vbRed
    If Trim(txtPuerto.Text) = "" Then
        txtPuerto.BackColor = vbRed
        txtPuerto.Text = "1433"
    End If

    If Trim(txtRepAccess.Text) = "" Then
        txtRepAccess.BackColor = vbRed
        txtRepAccess.Text = App.path & "\REPORTES.mdb"
    End If

    If Trim(txtImagenes.Text) = "" Then
        txtImagenes.BackColor = vbRed
        txtImagenes.Text = "\\192.168.0.242\base\Colección\"
    End If
  
End Sub
