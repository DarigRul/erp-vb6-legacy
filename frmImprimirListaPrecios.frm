VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirListaPrecios 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   3540
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5220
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
   ScaleHeight     =   3540
   ScaleWidth      =   5220
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2828
      MouseIcon       =   "frmImprimirListaPrecios.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirListaPrecios.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   2640
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1538
      MouseIcon       =   "frmImprimirListaPrecios.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirListaPrecios.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   2640
      Width           =   945
   End
   Begin VB.Frame Frame1 
      Caption         =   "Selecciona el tipo de lista a imprimir"
      Height          =   1515
      Left            =   908
      TabIndex        =   1
      Top             =   780
      Width           =   3405
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   0
         ItemData        =   "frmImprimirListaPrecios.frx":1FA8
         Left            =   1140
         List            =   "frmImprimirListaPrecios.frx":1FAA
         TabIndex        =   6
         Top             =   1080
         Width           =   1860
      End
      Begin VB.OptionButton optTipoLista 
         Caption         =   "Lista para Actualización"
         Height          =   375
         Index           =   1
         Left            =   540
         TabIndex        =   3
         Top             =   600
         Width           =   2055
      End
      Begin VB.OptionButton optTipoLista 
         Caption         =   "Lista General de Precios"
         Height          =   375
         Index           =   0
         Left            =   540
         TabIndex        =   2
         Top             =   270
         Value           =   -1  'True
         Width           =   2055
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   195
         Left            =   360
         OleObjectBlob   =   "frmImprimirListaPrecios.frx":1FAC
         TabIndex        =   7
         Top             =   1140
         Width           =   615
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   120
      Top             =   1470
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5220
      DesignHeight    =   3540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "frmImprimirListaPrecios.frx":2016
      Top             =   960
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Lista de Precios"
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
      Height          =   360
      Left            =   150
      TabIndex        =   0
      Top             =   120
      Width           =   4935
   End
End
Attribute VB_Name = "frmImprimirListaPrecios"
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

Dim vFamGeneroId As Integer

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Familia Genero
        vFamGeneroId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdImprimir_Click()

    Dim vsparametros As String
  
    vsparametros = "1,"
  
    If optTipoLista(0).value Then
        vsparametros = vsparametros & " 0," & vFamGeneroId
        ImprimirDocumento Me, 11, vsparametros
    Else
        vsparametros = vsparametros & " 1," & vFamGeneroId
        ImprimirDocumento Me, 12, vsparametros
    End If
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Aplicar_skin Me
  
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
  
    LlenaCombo1 0
    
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
  
    Set frmImprimirListaPrecios = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Familia Genero
        vFamGeneroId = 0
        xQuery = "Execute ComboFamGeneros"
    End If
  
    With Combo1(pIndice)
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Todos"
        .ItemData(.NewIndex) = 0
        .Text = "Todos"
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

