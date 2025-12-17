VERSION 5.00
Begin VB.Form VistaPreviaCargando 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   600
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   5010
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   600
   ScaleWidth      =   5010
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      BackColor       =   &H00E0D3C5&
      BorderStyle     =   0  'None
      Height          =   600
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5010
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Generando Vista Previa ..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   0
         TabIndex        =   2
         Top             =   120
         Width           =   5025
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Generando Vista Previa ..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   330
         Left            =   0
         TabIndex        =   1
         Top             =   120
         Width           =   5025
      End
   End
End
Attribute VB_Name = "VistaPreviaCargando"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mMousePointer As Integer

Private Declare Function BringWindowToTop Lib "user32" (ByVal hwnd As Long) As Long

Private mformulario As Form

Private mTexto      As String

Private Sub Form_Load()
    BringWindowToTop mformulario.hwnd
    mMousePointer = Screen.MousePointer
    Screen.MousePointer = vbHourglass

    If mTexto = "" Then
        Label1.Caption = "Generando Vista Previa ... "
    Else
        Label1.Caption = mTexto
    End If

    Label2.Caption = Label1.Caption
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Screen.MousePointer = mMousePointer
End Sub

Public Sub CargarFormulario(ByRef xformulario As Form, Optional ByVal XTexto = "")
    Set mformulario = xformulario
    mTexto = XTexto
End Sub
