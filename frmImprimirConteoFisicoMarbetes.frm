VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form frmImprimirConteoFisicoMarbetes 
   Caption         =   "Impresión de Conteo Físico"
   ClientHeight    =   3150
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4275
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
   ScaleHeight     =   3150
   ScaleWidth      =   4275
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame fraRango 
      Caption         =   "Rango de Folios de Marbetes"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   885
      Left            =   390
      TabIndex        =   3
      Top             =   840
      Width           =   3465
      Begin PVCurrencyLib.PVCurrency txtRango 
         Height          =   315
         Index           =   0
         Left            =   750
         TabIndex        =   0
         Top             =   390
         Width           =   915
         _Version        =   524288
         _ExtentX        =   1614
         _ExtentY        =   556
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   1
         Alignment       =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         SuppressThousand=   -1  'True
         Value           =   0
      End
      Begin PVCurrencyLib.PVCurrency txtRango 
         Height          =   315
         Index           =   1
         Left            =   2400
         TabIndex        =   1
         Top             =   390
         Width           =   915
         _Version        =   524288
         _ExtentX        =   1614
         _ExtentY        =   556
         _StockProps     =   253
         Text            =   "0"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   1
         Alignment       =   1
         Symbol          =   ""
         DecimalPlaces   =   "0"
         SuppressThousand=   -1  'True
         Value           =   0
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiInicial 
         Height          =   255
         Left            =   90
         OleObjectBlob   =   "frmImprimirConteoFisicoMarbetes.frx":0000
         TabIndex        =   6
         Top             =   420
         Width           =   585
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkiFinal 
         Height          =   255
         Left            =   1920
         OleObjectBlob   =   "frmImprimirConteoFisicoMarbetes.frx":0065
         TabIndex        =   7
         Top             =   420
         Width           =   405
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Enabled         =   0   'False
      Height          =   735
      Left            =   960
      MouseIcon       =   "frmImprimirConteoFisicoMarbetes.frx":00C6
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirConteoFisicoMarbetes.frx":03D0
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   1950
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2265
      MouseIcon       =   "frmImprimirConteoFisicoMarbetes.frx":109A
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirConteoFisicoMarbetes.frx":13A4
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   1950
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   2430
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4275
      DesignHeight    =   3150
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   60
      OleObjectBlob   =   "frmImprimirConteoFisicoMarbetes.frx":206E
      Top             =   1890
   End
   Begin VB.Label lblImpresiónDe 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión de Conteo Físico"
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
      Left            =   390
      TabIndex        =   5
      Top             =   240
      Width           =   3495
   End
End
Attribute VB_Name = "frmImprimirConteoFisicoMarbetes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim vsPedido     As String

Dim vnCoordI     As Integer

Dim vnCoordF     As Integer

Private Sub cmdImprimir_Click()

    Dim vsparametros  As String

    Dim vFolioInicial As Integer

    Dim vFolioFinal   As Integer

    Dim mi_recordset  As ADODB.Recordset

    Dim vsQuery       As String
  
    vFolioInicial = txtRango(0).value
    vFolioFinal = txtRango(1).value
  
    If vFolioInicial > vFolioFinal Then
        MsgBox "El marbete inicial debe ser menor o igual al final", vbOKOnly + vbExclamation, "Aviso"

        Exit Sub

    End If
  
    'Dim vsParametros As String
    vNumConteo = CaptInv.Combo1.ListIndex
    vsparametros = vNumConteo & ", " & vFolioInicial & ", " & vFolioFinal
    ImprimirDocumento Me, 45, vsparametros 'vfolioinicial vfoliofinal
  
    '  If vCtlTipoAyudaVisual = "Produccion" Then
    '
    '    vsQuery = "Exec ConsultaMinMaxCoordPedido '" & Trim$(txtPedido) & "'"
    '
    '    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
    '
    '    If Not (mi_recordset.EOF And mi_recordset.BOF) Then
    '      If mi_recordset.Fields("StatusCierre") = "Abierto" Then
    '        MsgBox "El pedido no está Cerrado", vbOKOnly + vbExclamation, "Aviso"
    '        Exit Sub
    '      End If
    '    End If
    '
    '  End If
    '
    '  vsParametros = "'" & Trim(txtPedido.Text) & "', " & txtRango(0).value & ", " & txtRango(1).value
    '
    '  If vCtlTipoAyudaVisual = "Ventas" Then
    '    ImprimirDocumento Me, 18, vsParametros
    '  ElseIf vCtlTipoAyudaVisual = "Produccion" Then
    '    ImprimirDocumento Me, 19, vsParametros
    '  End If
End Sub

Private Sub txtRango_GotFocus(Index As Integer)
    cmdImprimir.Enabled = True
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
  
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

'Private Sub txtPedido_LostFocus()
'  Dim mi_recordset As ADODB.Recordset
'  Dim vsQuery As String
'
'  If Trim$(txtPedido.Text) = "" Then
'    cmdImprimir.Enabled = False
'    txtRango(0).value = 0
'    txtRango(1).value = 0
'    Exit Sub
'  End If
'
'  vsQuery = "Exec ConsultaMinMaxCoordPedido '" & Trim$(txtPedido) & "'"
'
'  Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
'
'  If mi_recordset.EOF And mi_recordset.BOF Then
'    MsgBox "No existe el pedido", vbOKOnly + vbExclamation, "Aviso!"
'    txtRango(0).value = 0
'    txtRango(1).value = 0
'    cmdImprimir.Enabled = False
'  Else
'    txtRango(0).value = mi_recordset.Fields("Minimo")
'    txtRango(1).value = mi_recordset.Fields("Maximo")
'    cmdImprimir.Enabled = True
'  End If
'
'End Sub
