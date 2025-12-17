VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form FrmImprimirCatTelas 
   ClientHeight    =   3285
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4545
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
   LockControls    =   -1  'True
   ScaleHeight     =   3285
   ScaleWidth      =   4545
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame1 
      Caption         =   "Escribe el rango de telas"
      Height          =   1185
      Left            =   795
      TabIndex        =   4
      Top             =   870
      Width           =   2955
      Begin ACTIVESKINLibCtl.SkinLabel SkiPrendaInicial 
         Height          =   255
         Left            =   360
         OleObjectBlob   =   "FrmImprimirCatTelas.frx":0000
         TabIndex        =   6
         Top             =   330
         Width           =   885
      End
      Begin VB.TextBox T1 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   1
         Left            =   1620
         MaxLength       =   10
         TabIndex        =   1
         Top             =   600
         Width           =   1095
      End
      Begin VB.TextBox T1 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Index           =   0
         Left            =   240
         MaxLength       =   10
         TabIndex        =   0
         Top             =   600
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiPrendaFinal 
         Height          =   255
         Left            =   1710
         OleObjectBlob   =   "FrmImprimirCatTelas.frx":006C
         TabIndex        =   7
         Top             =   330
         Width           =   885
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Height          =   735
      Left            =   1350
      MouseIcon       =   "FrmImprimirCatTelas.frx":00D4
      MousePointer    =   99  'Custom
      Picture         =   "FrmImprimirCatTelas.frx":03DE
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2340
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2550
      MouseIcon       =   "FrmImprimirCatTelas.frx":10A8
      MousePointer    =   99  'Custom
      Picture         =   "FrmImprimirCatTelas.frx":13B2
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2340
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   150
      Top             =   1890
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4545
      DesignHeight    =   3285
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   180
      OleObjectBlob   =   "FrmImprimirCatTelas.frx":207C
      Top             =   1170
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Catálogo de Telas"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   13.5
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   750
      Left            =   150
      TabIndex        =   5
      Top             =   150
      Width           =   4275
   End
End
Attribute VB_Name = "FrmImprimirCatTelas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub cmdImprimir_Click()

    Dim vsparametros As String
  
    If Len(Trim(T1(0).Text)) <= 0 Then
        MsgBox "Se requiere rango inicial", Box_Exclamacion, "Validación de rangos a imprimir"
        T1(0).SetFocus

        Exit Sub

    End If
  
    If Len(Trim(T1(1).Text)) <= 0 Then
        MsgBox "Se requiere rango final", Box_Exclamacion, "Validación de rangos a imprimir"
        T1(1).SetFocus

        Exit Sub

    End If
  
    vsparametros = vsparametros & "'" & Trim$(T1(0).Text) & "', '" & Trim$(T1(1).Text) & "'"
  
    Call ImprimirDocumento(Me, 35, vsparametros)
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()
    Aplicar_skin Me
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
    End With

    T1(Index).Text = Trim(T1(Index).Text)
End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0
                    T1(Index + 1).SetFocus

                Case 1
                    T1(0).SetFocus
            End Select

        Case Else

            Select Case Index

                Case 0 To 1

                    If (InStr("0123456789", Chr(KeyAscii)) <> 0) Or (KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or (KeyAscii = 209) Or (KeyAscii = 241) Or KeyAscii = 8 Then
                        KeyAscii = Asc(UCase(Chr(KeyAscii)))
                    Else
                        KeyAscii = 0
                    End If

            End Select
    End Select

End Sub

