VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form CapturaMod 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   2220
   ClientLeft      =   15
   ClientTop       =   15
   ClientWidth     =   3585
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2220
   ScaleWidth      =   3585
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cancelar"
      Height          =   735
      Index           =   1
      Left            =   1905
      Picture         =   "CapturaMod.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1260
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Aceptar"
      Height          =   735
      Index           =   0
      Left            =   825
      Picture         =   "CapturaMod.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   1260
      Width           =   855
   End
   Begin VB.TextBox T1 
      BackColor       =   &H00FFFFFF&
      ForeColor       =   &H00000000&
      Height          =   285
      Index           =   0
      Left            =   840
      MaxLength       =   20
      TabIndex        =   0
      Top             =   660
      Width           =   1965
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   180
      OleObjectBlob   =   "CapturaMod.frx":1994
      Top             =   600
   End
   Begin VB.Label Titulo 
      BackStyle       =   0  'Transparent
      Caption         =   "Captura"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   240
      Left            =   60
      TabIndex        =   3
      Top             =   180
      Width           =   3435
   End
End
Attribute VB_Name = "CapturaMod"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim vTexto As String

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0 'Aceptar
            oCapMod.Texto = T1(0).Text

        Case 1 'Cancelar
            oCapMod.Texto = vTexto
    End Select
    
    Unload Me
End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    Me.Caption = oCapMod.TituloVentana
    Titulo.Caption = oCapMod.Titulo
    vTexto = oCapMod.Texto
    T1(0).Text = oCapMod.Texto
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    Set CapturaMod = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

