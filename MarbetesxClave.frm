VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form MarbetesxClave 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   6150
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6300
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
   ScaleHeight     =   6150
   ScaleWidth      =   6300
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Height          =   975
      Left            =   1088
      TabIndex        =   13
      Top             =   4020
      Width           =   4125
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   1
         ItemData        =   "MarbetesxClave.frx":0000
         Left            =   1140
         List            =   "MarbetesxClave.frx":0002
         TabIndex        =   14
         Top             =   360
         Width           =   2760
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   195
         Left            =   240
         OleObjectBlob   =   "MarbetesxClave.frx":0004
         TabIndex        =   15
         Top             =   420
         Width           =   795
      End
   End
   Begin VB.Frame Frame3 
      Height          =   975
      Left            =   1088
      TabIndex        =   10
      Top             =   2940
      Width           =   4125
      Begin VB.ComboBox Combo1 
         BackColor       =   &H00E0D3C5&
         Height          =   315
         Index           =   0
         ItemData        =   "MarbetesxClave.frx":0074
         Left            =   1140
         List            =   "MarbetesxClave.frx":0076
         TabIndex        =   11
         Top             =   360
         Width           =   2760
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   195
         Left            =   240
         OleObjectBlob   =   "MarbetesxClave.frx":0078
         TabIndex        =   12
         Top             =   420
         Width           =   735
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fecha Inventario"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1395
      Left            =   3720
      TabIndex        =   8
      Top             =   1380
      Width           =   2355
      Begin MSComCtl2.DTPicker Fecha 
         Height          =   375
         Left            =   330
         TabIndex        =   9
         Top             =   750
         Width           =   1755
         _ExtentX        =   3096
         _ExtentY        =   661
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   173604865
         CurrentDate     =   40773
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Height          =   735
      Left            =   1920
      MouseIcon       =   "MarbetesxClave.frx":00E4
      MousePointer    =   99  'Custom
      Picture         =   "MarbetesxClave.frx":03EE
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   5190
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   3525
      MouseIcon       =   "MarbetesxClave.frx":10B8
      MousePointer    =   99  'Custom
      Picture         =   "MarbetesxClave.frx":13C2
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   5190
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Caption         =   "Rango de Claves"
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
      Left            =   240
      TabIndex        =   1
      Top             =   1380
      Width           =   3195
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
         Left            =   1650
         MaxLength       =   10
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
         Left            =   300
         MaxLength       =   10
         TabIndex        =   4
         Top             =   780
         Width           =   1245
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiInicial 
         Height          =   255
         Left            =   630
         OleObjectBlob   =   "MarbetesxClave.frx":208C
         TabIndex        =   2
         Top             =   480
         Width           =   645
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   1980
         OleObjectBlob   =   "MarbetesxClave.frx":20F8
         TabIndex        =   3
         Top             =   480
         Width           =   555
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   270
      Top             =   3360
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6300
      DesignHeight    =   6150
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   300
      OleObjectBlob   =   "MarbetesxClave.frx":2160
      Top             =   3900
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Marbetes Por Rango de Clave"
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
      Height          =   855
      Left            =   938
      TabIndex        =   0
      Top             =   120
      Width           =   4425
   End
End
Attribute VB_Name = "MarbetesxClave"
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

Dim xConta       As Integer

Dim vAlmacenId   As Integer

Dim vUbicacionId As Integer

'El nombre de la impresora será "EPSON LX-300+ /II"
'El nombre del tipo de hoja será "MarbeteAMPInv"
'Ancho: 21.50
'Alto: 7.60
'
'En el reporte rpt estará configurado de la siguiente forma:
'
'orientacion: Vertical
'Margen Izquierda: 1.99 (0.20 cm)
'Margen Derecha: 0.01  (0.00 cm)
'Margen Superior: 8.81  (0.88 cm)
'Margen Inferior: 5.10    (0.51 cm)

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Almacenes
        vAlmacenId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 1 Then 'Ubicaciones
        vUbicacionId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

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
        vsparametros = "'" & Trim$(txtInicial.Text) & "', '" & Trim$(txtFinal.Text) & "',"
        vsparametros = vsparametros & "'" & Fecha.value & "',"
        vsparametros = vsparametros & "" & vAlmacenId & ","
        vsparametros = vsparametros & "" & vUbicacionId & ""
    
        'En cada computadora que ocupe este reporte, deberas crear el formato de hoja en las
        '"propiedades del servidor" en la ventana "Impresoras y faxes" de windows.
        'El nombre del formato de hoja sera: MarbetesAMPINV
        'Tamaño de papel: Ancho=22.10cm Alto=7.60cm
        'Mergenes: Izquierdo=0 Derecho=0 Superior=0 Inferior=0
    
        'El reporte de crystal reports debera tener configurado los margenes en milimetros:
        'Izquierdo=2.69 Derecho=0 Superior=17.97 Inferior=6.96
    
        Call ImprimirDocumento(Me, 34, vsparametros)
    
        '    'Verifica si hay registros para el reporte
        '
        '    xQuery = "Execute ComboAlmacenes" & vsParametros
        '    Error = False
        '    Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
        '
        '    If Not mi_recordset.EOF Then
        '        'Verifica si ya fueron impresos los marbetes
        '
        '
        '
        '    End If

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

    Dim vsFecha As String
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    vsFecha = FechaHoraActual()
    vsFecha = Mid$(vsFecha, 7, 2) & "/" & Mid$(vsFecha, 5, 2) & "/" & Left$(vsFecha, 4)
    Fecha.value = vsFecha
    
    LlenaCombo1 0
    LlenaCombo1 1
    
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
  
    Set MarbetesxClave = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Almacenes
        vAlmacenId = 0
        xQuery = "Execute ComboAlmacenes"
    ElseIf pIndice = 1 Then
        vUbicacionId = 0 'Ubicaciones
        xQuery = "Execute ComboUbicaciones"
    End If

    With Combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If pIndice = 0 Then 'Almacenes
            .AddItem "Todos"
            .ItemData(.NewIndex) = 0
            .Text = "Todos"
        ElseIf pIndice = 1 Then 'Ubicaciones
            .AddItem "Todas"
            .ItemData(.NewIndex) = 0
            .Text = "Todas"
        End If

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

        Case 48 To 57, 65 To 90, 97 To 122, 8  'admite solo números, letras y backspace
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

        Case 48 To 57, 65 To 90, 97 To 122, 8  'admite solo números, letras y backspace
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

