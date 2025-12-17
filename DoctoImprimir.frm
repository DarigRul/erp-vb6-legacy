VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form DoctoImprimir 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Impresión de Documento"
   ClientHeight    =   2460
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4425
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2460
   ScaleWidth      =   4425
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   495
      Index           =   1
      Left            =   2565
      TabIndex        =   4
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   495
      Index           =   0
      Left            =   645
      TabIndex        =   3
      Top             =   1800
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
      TabIndex        =   2
      Top             =   1200
      Width           =   1815
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   1365
      MaxLength       =   10
      TabIndex        =   0
      Text            =   "1234567891"
      Top             =   600
      Width           =   1695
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
      TabIndex        =   1
      Top             =   1200
      Value           =   -1  'True
      Width           =   1815
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "DoctoImprimir.frx":0000
      Top             =   480
   End
   Begin VB.Label TituloTipoDocto 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Ingresa el No. de Factura"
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
      Left            =   120
      TabIndex        =   5
      Top             =   120
      Width           =   4095
   End
End
Attribute VB_Name = "DoctoImprimir"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim regresaNumDocto      As String

Dim regresaTipoImpresion As Integer

Dim TitReporte           As Integer

Private Sub Command1_Click(Index As Integer)

    Select Case Index

        Case 0
            regresaNumDocto = Trim(Text1.Text)
            regresaTipoImpresion = IIf(Option1(0).value, 0, 1)
            Unload Me

        Case 1
            regresaNumDocto = ""
            regresaTipoImpresion = 0
            Unload Me
    End Select

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
  
    Select Case TitReporte

        Case 0, 1
            TituloTipoDocto.Caption = "Ingresa el No. de Factura"

        Case 2
            TituloTipoDocto.Caption = "Ingresa el No. de Parcialidad"

        Case 3, 4
            TituloTipoDocto.Caption = "Ingresa el No. de Nota de Crédito"

        Case Else
            TituloTipoDocto.Caption = ""
    End Select
  
    Option1(0).value = True
    Text1.Text = ""
End Sub

Public Sub Cargar(ByRef NumDocumento As String, _
                  ByRef TipoImpresion As Integer, _
                  ByVal IndiceReporte As Integer)
    TitReporte = IndiceReporte
    Me.Show 1
    
    NumDocumento = regresaNumDocto
    TipoImpresion = regresaTipoImpresion '0=Con Formato = 1=Sin Formato
End Sub

