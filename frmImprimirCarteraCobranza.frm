VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirCarteraCobranza 
   ClientHeight    =   4350
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4980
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
   ScaleHeight     =   4350
   ScaleWidth      =   4980
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "Formato"
      Height          =   645
      Left            =   1290
      TabIndex        =   9
      Top             =   2700
      Width           =   2385
      Begin VB.OptionButton optFormato 
         Caption         =   "Resumen"
         Height          =   315
         Index           =   1
         Left            =   1230
         TabIndex        =   11
         Top             =   240
         Width           =   975
      End
      Begin VB.OptionButton optFormato 
         Caption         =   "Detalle"
         Height          =   315
         Index           =   0
         Left            =   180
         TabIndex        =   10
         Top             =   240
         Value           =   -1  'True
         Width           =   975
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Cliente"
      Height          =   795
      Left            =   810
      TabIndex        =   7
      Top             =   1800
      Width           =   3405
      Begin VB.ComboBox cmbClientes 
         Height          =   315
         Left            =   150
         TabIndex        =   8
         Text            =   "cmbClientes"
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2715
      MouseIcon       =   "frmImprimirCarteraCobranza.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirCarteraCobranza.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   3480
      Width           =   855
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1425
      MouseIcon       =   "frmImprimirCarteraCobranza.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirCarteraCobranza.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   3480
      Width           =   945
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Left            =   810
      TabIndex        =   2
      Top             =   840
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176488449
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fecha Final"
      Height          =   795
      Left            =   2580
      TabIndex        =   0
      Top             =   840
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176488449
         CurrentDate     =   40795
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   780
      Top             =   3750
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   4980
      DesignHeight    =   4350
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   210
      OleObjectBlob   =   "frmImprimirCarteraCobranza.frx":1FA8
      Top             =   3720
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Impresión Cartera de Cobranza"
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
      Left            =   540
      TabIndex        =   6
      Top             =   180
      Width           =   3945
   End
End
Attribute VB_Name = "frmImprimirCarteraCobranza"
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

Dim vnNumCliente As Integer

Private Sub cmbClientes_Click()
    vnNumCliente = cmbClientes.ItemData(cmbClientes.ListIndex)
End Sub

Private Sub cmdImprimir_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    vsparametros = vnNumCliente & ", '" & FechaI & "', '" & FechaF & "'"
  
    If optFormato(0).value Then
        Call ImprimirDocumento(Me, 38, vsparametros)
    Else
        Call ImprimirDocumento(Me, 39, vsparametros)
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
     
    FechaInicial = Now
    FechaFinal = Now
     
    Call LlenaClientes
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaClientes()
    xQuery = "Execute ComboClientes"
  
    With cmbClientes
        .Clear
    
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
        
        .AddItem "TODOS"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then
        
            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
        
        cmbClientes.ListIndex = 0
        
    End With

End Sub
