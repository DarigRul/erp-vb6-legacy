VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form DoctoImprimir2 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresión de Documento"
   ClientHeight    =   1680
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4425
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1680
   ScaleWidth      =   4425
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   495
      Index           =   1
      Left            =   2565
      TabIndex        =   3
      Top             =   1080
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   495
      Index           =   0
      Left            =   645
      TabIndex        =   2
      Top             =   1080
      Width           =   1215
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Sin Formato"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   1
      Left            =   2385
      TabIndex        =   1
      Top             =   480
      Width           =   1815
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Con Formato"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Index           =   0
      Left            =   225
      TabIndex        =   0
      Top             =   480
      Value           =   -1  'True
      Width           =   1815
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "DoctoImprimir2.frx":0000
      Top             =   480
   End
End
Attribute VB_Name = "DoctoImprimir2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim regresaTipoImpresion As Integer

Private Sub Command1_Click(Index As Integer)

    Select Case Index

        Case 0
            regresaTipoImpresion = IIf(Option1(0).value, 0, 1)
            Unload Me

        Case 1
            regresaTipoImpresion = 2
            Unload Me
    End Select

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
  
    Option1(0).value = True
End Sub

Public Sub Cargar(ByRef TipoImpresion As Integer)
    Me.Show 1
    
    TipoImpresion = regresaTipoImpresion '0=Con Formato = 1=Sin Formato
End Sub
