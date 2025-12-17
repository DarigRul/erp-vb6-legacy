VERSION 5.00
Begin VB.Form SPLASH 
   BackColor       =   &H8000000A&
   BorderStyle     =   0  'None
   Caption         =   "Splash"
   ClientHeight    =   7665
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   5925
   LinkTopic       =   "Form1"
   ScaleHeight     =   7665
   ScaleWidth      =   5925
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox lblfondo 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   210
      Left            =   1620
      Picture         =   "splash.frx":0000
      ScaleHeight     =   210
      ScaleWidth      =   2670
      TabIndex        =   0
      Top             =   5820
      Width           =   2670
      Begin VB.Label lblPercentDown 
         Alignment       =   2  'Center
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   315
         Left            =   1080
         TabIndex        =   1
         Top             =   120
         Width           =   735
      End
   End
   Begin VB.Timer Timer1 
      Interval        =   2000
      Left            =   4380
      Top             =   4440
   End
   Begin VB.PictureBox lblBarra 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00004080&
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   1620
      Picture         =   "splash.frx":1D92
      ScaleHeight     =   210
      ScaleWidth      =   2670
      TabIndex        =   2
      Top             =   5820
      Width           =   2700
      Begin VB.Label lblPercentUp 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Left            =   960
         TabIndex        =   3
         Top             =   180
         Width           =   735
      End
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Cargando..."
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   1620
      TabIndex        =   4
      Top             =   5280
      Width           =   1335
   End
   Begin VB.Image Image1 
      Height          =   7680
      Left            =   0
      Picture         =   "splash.frx":3B24
      Stretch         =   -1  'True
      Top             =   0
      Width           =   5925
   End
End
Attribute VB_Name = "SPLASH"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'************************** PROGRAMA SPLASH ********************************'
'********************************************************************************'
'Descripción: Programa que sirve para aparecer un splash de inicio a la hora de
'             acceder a la pantalla del Menú.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Sub Form_Load()
    'Entra al procedimiento
    Set_Barra
End Sub

Private Sub Timer1_Timer()

    'Tiempo para que carge la ventana del Menu
    Dim i As Long

    'Barra de Estado del porcentaje que se & _
     va recorriendo de acuerdo al tiempo adquirido

    For i = 0 To Timer1.Interval
        DibujaBarra (i / Timer1.Interval)
    Next

    Unload Me
End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento & _
     de porcentaje

    Dim strPorcentaje As String

    If Porcentaje < 0 Or Porcentaje > 100 Then

        Exit Sub

    End If

    strPorcentaje = Format(Porcentaje, "#0 %")
    lblBarra.Width = Porcentaje * lblfondo.Width

    DoEvents
    lblPercentUp.Caption = strPorcentaje

    DoEvents
    lblPercentDown.Caption = strPorcentaje

    DoEvents
End Sub

Private Sub Set_Barra()

    'Procedimiento que va llenando las barras
    With lblPercentDown
        .Top = 0
        .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
        .ForeColor = lblBarra.BackColor
        .Height = lblfondo.Height
    End With
    
    With lblPercentUp
        .Top = lblPercentDown.Top
        .Left = lblPercentDown.Left
        .Height = lblPercentDown.Height
        .Width = lblPercentDown.Width
        .ForeColor = lblfondo.BackColor
    End With

    With lblBarra
        .Top = lblfondo.Top
        .Left = lblfondo.Left
        .Width = 0
        .Height = lblfondo.Height
        .ZOrder 0
    End With

    DibujaBarra 0
End Sub
