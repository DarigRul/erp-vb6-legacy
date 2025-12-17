VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CatICuidado 
   ClientHeight    =   3990
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   6975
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
   ScaleHeight     =   3990
   ScaleWidth      =   6975
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CheckBox chkActivo 
      Caption         =   "Activo"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5400
      TabIndex        =   10
      Top             =   3030
      Value           =   1  'Checked
      Width           =   975
   End
   Begin VB.CommandButton cmdArchivo 
      Caption         =   "..."
      Height          =   300
      Left            =   4530
      TabIndex        =   8
      Top             =   2580
      Width           =   300
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3675
      MouseIcon       =   "CatICuidado.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CatICuidado.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   3090
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2520
      MouseIcon       =   "CatICuidado.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CatICuidado.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   3090
      Width           =   855
   End
   Begin VB.TextBox txtImagen 
      Height          =   315
      Left            =   1290
      Locked          =   -1  'True
      MaxLength       =   100
      TabIndex        =   5
      Top             =   2550
      Width           =   3135
   End
   Begin VB.TextBox txtDescripcion 
      Height          =   1485
      Left            =   1320
      MaxLength       =   100
      MultiLine       =   -1  'True
      TabIndex        =   3
      Top             =   960
      Width           =   3105
   End
   Begin MSComDlg.CommonDialog cmmArchivo 
      Left            =   210
      Top             =   3150
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   810
      Top             =   3150
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6975
      DesignHeight    =   3990
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1350
      OleObjectBlob   =   "CatICuidado.frx":1FA8
      Top             =   3150
   End
   Begin VB.Frame FraSímbolo 
      Caption         =   "Símbolo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1935
      Left            =   4950
      TabIndex        =   1
      Top             =   930
      Width           =   1785
      Begin VB.PictureBox picSimbolo 
         Height          =   1455
         Left            =   150
         ScaleHeight     =   1395
         ScaleWidth      =   1395
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   330
         Width           =   1455
         Begin VB.Image imgSimbolo 
            Height          =   1335
            Left            =   30
            Stretch         =   -1  'True
            Top             =   30
            Width           =   1335
         End
      End
   End
   Begin VB.Label lblDescripción 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Imagen:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   450
      TabIndex        =   4
      Top             =   2580
      Width           =   720
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   90
      TabIndex        =   2
      Top             =   960
      Width           =   1125
   End
   Begin VB.Label lblCátalogoInstrucciones 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Instrucción de Cuidado"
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
      Left            =   1650
      TabIndex        =   0
      Top             =   210
      Width           =   3705
   End
End
Attribute VB_Name = "CatICuidado"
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

Private Sub cmdGuardar_Click(Index As Integer)

    Dim vsRutaArchivo As String

    Dim vsDescripcion As String

    Dim vsQuery       As String

    Dim vsActivo      As String
  
    vsDescripcion = Trim$(txtDescripcion.Text)
    vsRutaArchivo = Trim$(txtImagen.Text)
  
    If vsDescripcion = "" Then
        MsgBox "Captura una descripción.", Box_Exclamacion, "Aviso"
        txtDescripcion.SetFocus

        Exit Sub

    End If
  
    If vsRutaArchivo = "" Then
        MsgBox "Selecciona una imagen.", Box_Exclamacion, "Aviso"
        cmdArchivo.SetFocus

        Exit Sub

    End If
  
    'If Not ExisteArchivo(vsRutaArchivo) Then
    '    MsgBox "La imagen no existe, selecciona una imagen existente", Box_Exclamacion, "Aviso."
    '    cmdArchivo.SetFocus
    '    Exit Sub
    'End If
  
    If chkActivo.value = vbChecked Then
        vsActivo = "S"
    Else
        vsActivo = "N"
    End If
  
    If oDatosCatalogo.Boton = "C" Then
        vsQuery = "Execute ActualizarInstruccionCuidado "
        vsQuery = vsQuery & oUsuario.UsuarioId & ", "
        vsQuery = vsQuery & oDatosCatalogo.RegistroId & ",'"
        vsQuery = vsQuery & vsDescripcion & "', '"
        vsQuery = vsQuery & vsRutaArchivo & "', '"
        vsQuery = vsQuery & vsActivo & "'"
        Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
    Else
        vsQuery = "Execute AgregarInstruccionCuidado "
        vsQuery = vsQuery & oUsuario.UsuarioId & ", '"
        vsQuery = vsQuery & vsDescripcion & "', '"
        vsQuery = vsQuery & vsRutaArchivo & "', '"
        vsQuery = vsQuery & vsActivo & "'"
        Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
    End If
  
    If registro > 0 Then
        MsgBox "Instrucción de Cuidado guardada", Box_Informacion, "Aviso"
        Unload Me
    Else
        MsgBox "Instrucción de Cuidado no guardada, Intenta nuevamente", Box_Error, "Aviso"
    End If
  
End Sub

Private Sub cmdSalir_Click(Index As Integer)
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

    If oDatosCatalogo.Boton = "C" Then
        txtDescripcion.Text = LstCatICuidado.TDBGrid1(0).Splits(0).Columns(1)
        txtImagen.Text = LstCatICuidado.TDBGrid1(0).Splits(0).Columns(2)

        If LstCatICuidado.TDBGrid1(0).Splits(0).Columns(3) = "S" Then
            chkActivo.value = vbChecked
        Else
            chkActivo.value = vbUnchecked
        End If

        imgSimbolo.Picture = LoadPicture(txtImagen.Text)
    Else
        txtDescripcion.Text = ""
        txtImagen.Text = ""
        imgSimbolo.Picture = LoadPicture("")
    End If
  
    Exit Sub

EtiquetaError:
    Err.Clear
    imgSimbolo.Picture = LoadPicture("")
End Sub

Private Sub cmdArchivo_Click()

    Dim vsArchivo As String

    'Abrimos el Commondialog con ShowOpen
  
    cmmArchivo.InitDir = Cad_imagenes & "InstruccionesCuidado"
    cmmArchivo.Filter = "Archivos jpg|*.jpg"
    cmmArchivo.ShowOpen
  
    'Si seleccionamos un archivo mostramos la ruta
    If cmmArchivo.FileName <> "" Then
        vsArchivo = cmmArchivo.FileName
        txtImagen.Text = vsArchivo
        imgSimbolo.Picture = LoadPicture(vsArchivo)
    Else
        'Si no mostramos un texto de advertencia de que no se seleccionó _
         ninguno, ya que FileName devuelve una cadena vacía
        MsgBox "No se seleccionó ningún archivo", Box_Exclamacion, "Aviso"
    End If

End Sub
