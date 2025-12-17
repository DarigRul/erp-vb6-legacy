VERSION 5.00
Begin VB.Form CARGANDO 
   BackColor       =   &H00C0C0C0&
   BorderStyle     =   0  'None
   Caption         =   "Form1"
   ClientHeight    =   4515
   ClientLeft      =   0
   ClientTop       =   0
   ClientWidth     =   4845
   ForeColor       =   &H8000000C&
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   Picture         =   "frmcalculando.frx":0000
   ScaleHeight     =   4515
   ScaleWidth      =   4845
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox lblBarra 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H00C00000&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   210
      Left            =   2040
      Picture         =   "frmcalculando.frx":47AEA
      ScaleHeight     =   210
      ScaleWidth      =   2670
      TabIndex        =   2
      Top             =   3120
      Width           =   2670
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
         Top             =   0
         Width           =   735
      End
   End
   Begin VB.PictureBox lblfondo 
      Appearance      =   0  'Flat
      AutoSize        =   -1  'True
      BackColor       =   &H80000005&
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   210
      Left            =   2040
      Picture         =   "frmcalculando.frx":4987C
      ScaleHeight     =   210
      ScaleWidth      =   2670
      TabIndex        =   0
      Top             =   3120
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
         ForeColor       =   &H00800000&
         Height          =   255
         Left            =   960
         TabIndex        =   1
         Top             =   0
         Width           =   735
      End
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Espere un momento mientras se cumple el procedimiento de los calculos totales..."
      BeginProperty Font 
         Name            =   "@Arial Unicode MS"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   735
      Left            =   1560
      TabIndex        =   6
      Top             =   1200
      Width           =   3255
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Uniformes Altima S.A. de C.V"
      BeginProperty Font 
         Name            =   "@Arial Unicode MS"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00C0C0C0&
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   0
      Width           =   4695
   End
   Begin VB.Label Label2 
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
      ForeColor       =   &H8000000C&
      Height          =   255
      Left            =   2040
      TabIndex        =   4
      Top             =   2880
      Width           =   1335
   End
End
Attribute VB_Name = "CARGANDO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************'
'********** PROGRAMA CARGANDO *******************'
'***************************************************'
'Descripción: Rutina que sirve para ir visualizando
'             lo que esta sucediendo en la pantalla
'             de Totales X R. Social.
'Observaciones:
'Autor: J. Pablo Castillo Sánchez
'***************************************************'
'***************************************************'

Option Explicit

Private inicia   As Double

Private TotalReg As Double

Private Sub Form_Load()
    'Carga la barra de porcentaje
    Set_Barra
End Sub

Public Sub CARGANDO(ByVal inicia As Double, ByVal TotalReg As Double)

    'Dim i As Long
    'Proceso para iniciar la carga del menu
    If inicia < TotalReg Then
        DibujaBarra (inicia / TotalReg)
    End If

    'Unload Me
End Sub

Private Sub DibujaBarra(ByVal Porcentaje As Double)

    'Formato para visualizar el porcentaje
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

    'Propiedades de cada una de las barras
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

