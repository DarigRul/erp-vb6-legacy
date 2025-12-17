VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form VistaPreviaMargenes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Configuración de margenes"
   ClientHeight    =   2265
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   3105
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2265
   ScaleWidth      =   3105
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton btnAceptar 
      Caption         =   "Aceptar"
      Default         =   -1  'True
      Height          =   330
      Left            =   240
      TabIndex        =   5
      Top             =   1680
      Width           =   1140
   End
   Begin VB.CommandButton btnCancelar 
      Cancel          =   -1  'True
      Caption         =   "Cancelar"
      Height          =   330
      Left            =   1680
      TabIndex        =   4
      Top             =   1680
      Width           =   1140
   End
   Begin VB.TextBox txtTopMargin 
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   285
      Left            =   1590
      TabIndex        =   3
      Top             =   240
      Width           =   915
   End
   Begin VB.TextBox txtBottomMargin 
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   285
      Left            =   1590
      TabIndex        =   2
      Top             =   555
      Width           =   915
   End
   Begin VB.TextBox txtLeftMargin 
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   285
      Left            =   1590
      TabIndex        =   1
      Top             =   870
      Width           =   915
   End
   Begin VB.TextBox txtRightMargin 
      BackColor       =   &H00E0D3C5&
      BeginProperty DataFormat 
         Type            =   1
         Format          =   "0.00"
         HaveTrueFalseNull=   0
         FirstDayOfWeek  =   0
         FirstWeekOfYear =   0
         LCID            =   2058
         SubFormatType   =   1
      EndProperty
      Height          =   285
      Left            =   1590
      TabIndex        =   0
      Top             =   1185
      Width           =   915
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "VistaPreviaMargenes.frx":0000
      Top             =   0
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Margen Superior:"
      Height          =   240
      Index           =   0
      Left            =   240
      TabIndex        =   13
      Top             =   255
      Width           =   1320
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Margen Inferior:"
      Height          =   240
      Index           =   1
      Left            =   240
      TabIndex        =   12
      Top             =   570
      Width           =   1320
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Margen Izquierdo:"
      Height          =   240
      Index           =   2
      Left            =   240
      TabIndex        =   11
      Top             =   885
      Width           =   1320
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Margen Derecho:"
      Height          =   240
      Index           =   3
      Left            =   240
      TabIndex        =   10
      Top             =   1200
      Width           =   1320
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "cm."
      Height          =   240
      Index           =   4
      Left            =   2580
      TabIndex        =   9
      Top             =   255
      Width           =   465
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "cm."
      Height          =   240
      Index           =   5
      Left            =   2580
      TabIndex        =   8
      Top             =   570
      Width           =   465
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "cm."
      Height          =   240
      Index           =   6
      Left            =   2580
      TabIndex        =   7
      Top             =   885
      Width           =   465
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "cm."
      Height          =   240
      Index           =   7
      Left            =   2580
      TabIndex        =   6
      Top             =   1200
      Width           =   465
   End
End
Attribute VB_Name = "VistaPreviaMargenes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mResultado  As Boolean

Private mDirty      As Boolean

Private mflgLoading As Boolean

Public Property Get BottomMargin() As Long
    BottomMargin = Cms2Twips(ClearNumeric(txtBottomMargin))
End Property

Public Property Let BottomMargin(value As Long)
    mflgLoading = True
    txtBottomMargin.Text = FormatNumber(Twips2Cms(value), 2, vbTrue)
    mflgLoading = False
End Property

Public Property Get LeftMargin() As Long
    LeftMargin = Cms2Twips(ClearNumeric(txtLeftMargin))
End Property

Public Property Let LeftMargin(value As Long)
    mflgLoading = True
    txtLeftMargin.Text = FormatNumber(Twips2Cms(value), 2, vbTrue)
    mflgLoading = False
End Property

Public Property Get Resultado() As Boolean
    Resultado = mResultado
End Property

Public Property Get RightMargin() As Long
    RightMargin = Cms2Twips(ClearNumeric(txtRightMargin))
End Property

Public Property Let RightMargin(value As Long)
    mflgLoading = True
    txtRightMargin.Text = FormatNumber(Twips2Cms(value), 2, vbTrue)
    mflgLoading = False
End Property

Public Property Get TopMargin() As Long
    TopMargin = Cms2Twips(ClearNumeric(txtTopMargin))
End Property

Public Property Let TopMargin(value As Long)
    mflgLoading = True
    txtTopMargin.Text = FormatNumber(Twips2Cms(value), 2, vbTrue)
    mflgLoading = False
End Property

Private Sub btnAceptar_Click()

    If ValidaMargenes Then
        mResultado = True
        Hide
    End If

End Sub

Private Sub btnCancelar_Click()
    Hide
End Sub

Private Sub Form_Load()
    Ajusta Me
    Aplicar_skin Me

    mResultado = False
End Sub

Private Sub txtBottomMargin_Change()
    mDirty = True
End Sub

Private Sub txtBottomMargin_GotFocus()
    SeleccionarTexto txtBottomMargin
End Sub

Private Sub txtBottomMargin_KeyPress(KeyAscii As Integer)
    SoloNumeros txtBottomMargin, KeyAscii, True, False
End Sub

Private Sub txtBottomMargin_LostFocus()
    txtBottomMargin.Text = FormatNumber(ClearNumeric(txtBottomMargin), 2, vbTrue)
End Sub

Private Sub txtLeftMargin_Change()
    mDirty = True
End Sub

Private Sub txtLeftMargin_GotFocus()
    SeleccionarTexto txtLeftMargin
End Sub

Private Sub txtLeftMargin_KeyPress(KeyAscii As Integer)
    SoloNumeros txtLeftMargin, KeyAscii, True, False
End Sub

Private Sub txtLeftMargin_LostFocus()
    txtLeftMargin.Text = FormatNumber(ClearNumeric(txtLeftMargin), 2, vbTrue)
End Sub

Private Sub txtRightMargin_Change()
    mDirty = True
End Sub

Private Sub txtRightMargin_GotFocus()
    SeleccionarTexto txtRightMargin
End Sub

Private Sub txtRightMargin_KeyPress(KeyAscii As Integer)
    SoloNumeros txtRightMargin, KeyAscii, True, False
End Sub

Private Sub txtRightMargin_LostFocus()
    txtRightMargin.Text = FormatNumber(ClearNumeric(txtRightMargin), 2, vbTrue)
End Sub

Private Sub txtTopMargin_Change()
    mDirty = True
End Sub

Private Sub txtTopMargin_GotFocus()
    SeleccionarTexto txtTopMargin
End Sub

Private Sub txtTopMargin_KeyPress(KeyAscii As Integer)
    SoloNumeros txtTopMargin, KeyAscii, True, False
End Sub

Private Function ValidaMargenes() As Boolean
    ValidaMargenes = False

    Dim mMargen As Single
  
    mMargen = ClearNumeric(txtTopMargin)

    If Not (mMargen >= 0 And mMargen <= 10) Then
        MsgBox ("MARGEN_FUERA_DE_RANGO"), Box_Exclamacion
        EstablecerFoco txtTopMargin

        Exit Function

    End If

    mMargen = ClearNumeric(txtBottomMargin)

    If Not (mMargen >= 0 And mMargen <= 10) Then
        MsgBox ("MARGEN_FUERA_DE_RANGO"), Box_Exclamacion
        EstablecerFoco txtBottomMargin

        Exit Function

    End If

    mMargen = ClearNumeric(txtLeftMargin)

    If Not (mMargen >= 0 And mMargen <= 10) Then
        MsgBox ("MARGEN_FUERA_DE_RANGO"), Box_Exclamacion
        EstablecerFoco txtLeftMargin

        Exit Function

    End If

    mMargen = ClearNumeric(txtRightMargin)

    If Not (mMargen >= 0 And mMargen <= 10) Then
        MsgBox ("MARGEN_FUERA_DE_RANGO"), Box_Exclamacion
        EstablecerFoco txtRightMargin

        Exit Function

    End If

    ValidaMargenes = True
End Function

Private Sub txtTopMargin_LostFocus()
    txtTopMargin.Text = FormatNumber(ClearNumeric(txtTopMargin), 2, vbTrue)
End Sub

