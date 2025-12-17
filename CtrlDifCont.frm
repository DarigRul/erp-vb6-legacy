VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CtrlDifCont 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   5160
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5610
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
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5160
   ScaleWidth      =   5610
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame2 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Left            =   518
      TabIndex        =   8
      Top             =   2400
      Width           =   4575
      Begin VB.OptionButton Option1 
         Caption         =   "Control conteos inventario físico para auditoria"
         Height          =   255
         Index           =   2
         Left            =   180
         TabIndex        =   12
         Top             =   1080
         Width           =   4035
      End
      Begin VB.CheckBox Check1 
         Caption         =   "Incluir Conteo 2 en ceros"
         Height          =   195
         Left            =   2220
         TabIndex        =   11
         Top             =   300
         Width           =   2235
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Diferencias de conteo"
         Height          =   255
         Index           =   0
         Left            =   165
         TabIndex        =   10
         Top             =   300
         Value           =   -1  'True
         Width           =   2055
      End
      Begin VB.OptionButton Option1 
         Caption         =   "Conteos en cero"
         Height          =   255
         Index           =   1
         Left            =   165
         TabIndex        =   9
         Top             =   660
         Width           =   2055
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Height          =   735
      Left            =   1575
      MouseIcon       =   "CtrlDifCont.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CtrlDifCont.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4230
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   3180
      MouseIcon       =   "CtrlDifCont.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CtrlDifCont.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   4230
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Caption         =   "Rango de Folios de Marbete"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1395
      Left            =   525
      TabIndex        =   1
      Top             =   1020
      Width           =   4575
      Begin VB.TextBox txtFinal 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   2430
         MaxLength       =   5
         TabIndex        =   5
         Top             =   780
         Width           =   1245
      End
      Begin VB.TextBox txtInicial 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1080
         MaxLength       =   5
         TabIndex        =   4
         Top             =   780
         Width           =   1245
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiInicial 
         Height          =   255
         Left            =   1410
         OleObjectBlob   =   "CtrlDifCont.frx":1FA8
         TabIndex        =   2
         Top             =   480
         Width           =   645
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   2760
         OleObjectBlob   =   "CtrlDifCont.frx":2014
         TabIndex        =   3
         Top             =   480
         Width           =   555
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   750
      Top             =   4020
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5610
      DesignHeight    =   5160
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   780
      OleObjectBlob   =   "CtrlDifCont.frx":207C
      Top             =   4560
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Control diferencias de conteos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   90
      TabIndex        =   0
      Top             =   120
      Width           =   5415
   End
End
Attribute VB_Name = "CtrlDifCont"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Private Sub cmdImprimir_Click()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vsparametros As String
  
    If Trim$(txtInicial.Text) = "" Then
        MsgBox "Es necesario escribir el rango inicial", Box_Informacion
    ElseIf Trim$(txtFinal.Text) = "" Then
        MsgBox "Es necesario escribir el rango final", Box_Informacion
    Else
        vsparametros = "" & Trim$(txtInicial.Text) & "," & Trim$(txtFinal.Text) & ""
        
        If Option1(0).value Then 'Diferencias de conteo
            vsparametros = vsparametros & ",'" & IIf(Check1.value = 0, "N", "S") & "'"
            Call ImprimirDocumento(Me, 48, vsparametros)
        ElseIf Option1(1).value Then 'Conteos en cero
            Call ImprimirDocumento(Me, 50, vsparametros)
        ElseIf Option1(2).value Then 'Control conteos inventario físico
            Call ImprimirDocumento(Me, 53, vsparametros)
        End If
    End If
  
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Vista Previa"
    Err.Clear
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    Option1(0).value = True
    Check1.Enabled = True
    Check1.value = 1
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set CtrlDifCont = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

Private Sub Option1_Click(Index As Integer)

    If Index = 0 Then
        Check1.Enabled = True
    Else
        Check1.Enabled = False
    End If

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub txtInicial_GotFocus()

    With txtInicial
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub txtInicial_LostFocus()

    With txtInicial
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub txtInicial_KeyPress(KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'Enter

            If txtFinal.Enabled Then
                txtFinal.SetFocus
            End If

        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case 48 To 57, 8  'admite solo números y backspace
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub txtFinal_GotFocus()

    With txtFinal
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub txtFinal_LostFocus()

    With txtFinal
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
        .Text = Trim(.Text)
    End With

End Sub

Private Sub txtFinal_KeyPress(KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'Enter

            If txtInicial.Enabled Then
                txtInicial.SetFocus
            End If

        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case 48 To 57, 8  'admite solo números y backspace
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

