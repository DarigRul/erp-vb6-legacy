VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmCambioModBoton 
   ClientHeight    =   3645
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   3855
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
   ScaleHeight     =   3645
   ScaleWidth      =   3855
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox t1 
      Alignment       =   2  'Center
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
      Left            =   900
      MaxLength       =   10
      TabIndex        =   0
      Top             =   990
      Width           =   2055
   End
   Begin VB.TextBox t1 
      Alignment       =   2  'Center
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
      Left            =   900
      MaxLength       =   10
      TabIndex        =   1
      Top             =   1950
      Width           =   2055
   End
   Begin VB.CommandButton cmdCambiar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cambiar"
      Height          =   735
      Left            =   840
      MouseIcon       =   "frmCambioModBoton.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmCambioModBoton.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2700
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2160
      MouseIcon       =   "frmCambioModBoton.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmCambioModBoton.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   2700
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   150
      Top             =   1350
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   3855
      DesignHeight    =   3645
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   180
      OleObjectBlob   =   "frmCambioModBoton.frx":1FA8
      Top             =   630
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkiPrendaInicial 
      Height          =   255
      Left            =   960
      OleObjectBlob   =   "frmCambioModBoton.frx":21DC
      TabIndex        =   5
      Top             =   720
      Width           =   1965
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkiPrendaFinal 
      Height          =   255
      Left            =   930
      OleObjectBlob   =   "frmCambioModBoton.frx":2254
      TabIndex        =   6
      Top             =   1680
      Width           =   2025
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Cambio modelo de botón"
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
      Height          =   450
      Left            =   120
      TabIndex        =   4
      Top             =   60
      Width           =   3615
   End
End
Attribute VB_Name = "frmCambioModBoton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Dim xConta       As Integer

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

                Case 0 To 0

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 1

                    If T1(0).Enabled Then
                        T1(0).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    Controles1 True 'Controles Principales
    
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
  
    Set frmCambioModBoton = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub cmdCambiar_Click()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Len(Trim(T1(0).Text)) <= 0 Then
        MsgBox "Es necesario escribir el modelo del botón a buscar", Box_Exclamacion
        T1(0).SetFocus

        Exit Sub

    End If

    If Len(Trim(T1(1).Text)) <= 0 Then
        MsgBox "Es necesario escribir el modelo del botón a cambiar", Box_Exclamacion
        T1(1).SetFocus

        Exit Sub

    End If
    
    xQuery = "Execute ActualizarModeloBoton "
    xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
    xQuery = xQuery & "'" & Trim(T1(1).Text) & "'"
    'xQuery = xQuery & "" & oUsuario.UsuarioId & ""

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha cambiando el modelo del botón", Box_Informacion
        Unload Me
    Else
        MsgBox "No se ha cambiando el modelo del botón porque no existe en el catálogo de prendas", Box_Exclamacion
        T1(0).SetFocus
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cambiando Información"
    Err.Clear
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

