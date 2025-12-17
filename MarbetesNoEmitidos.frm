VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form MarbetesNoEmitidos 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   4140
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
   ScaleHeight     =   4140
   ScaleWidth      =   6300
   StartUpPosition =   2  'CenterScreen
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
      Left            =   1973
      TabIndex        =   3
      Top             =   1200
      Width           =   2355
      Begin MSComCtl2.DTPicker Fecha 
         Height          =   375
         Left            =   330
         TabIndex        =   4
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
         Format          =   176553985
         CurrentDate     =   40773
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1920
      MouseIcon       =   "MarbetesNoEmitidos.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "MarbetesNoEmitidos.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   3150
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   3525
      MouseIcon       =   "MarbetesNoEmitidos.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "MarbetesNoEmitidos.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   3150
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   270
      Top             =   2640
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   6300
      DesignHeight    =   4140
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   300
      OleObjectBlob   =   "MarbetesNoEmitidos.frx":1FA8
      Top             =   3180
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Marbetes NO Emitidos"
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
      Left            =   105
      TabIndex        =   0
      Top             =   180
      Width           =   6105
   End
End
Attribute VB_Name = "MarbetesNoEmitidos"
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

Private Sub cmdImprimir_Click()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vsparametros As String
  
    vsparametros = "'" & Fecha.value & "'"
    
    'En cada computadora que ocupe este reporte, deberas crear el formato de hoja en las
    '"propiedades del servidor" en la ventana "Impresoras y faxes" de windows.
    'El nombre del formato de hoja sera: MarbetesAMPINV
    'Tamaño de papel: Ancho=22.10cm Alto=7.60cm
    'Mergenes: Izquierdo=0 Derecho=0 Superior=0 Inferior=0
    
    'El reporte de crystal reports debera tener configurado los margenes en milimetros:
    'Izquierdo=2.69 Derecho=0 Superior=17.97 Inferior=6.96
    
    Call ImprimirDocumento(Me, 47, vsparametros)
    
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
  
    Set MarbetesNoEmitidos = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

