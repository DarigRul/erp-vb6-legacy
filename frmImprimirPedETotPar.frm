VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirPedETotPar 
   ClientHeight    =   4980
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5145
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
   ScaleHeight     =   4980
   ScaleWidth      =   5145
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame Frame4 
      Caption         =   "Pedidos"
      Height          =   795
      Left            =   900
      TabIndex        =   9
      Top             =   2880
      Width           =   3405
      Begin VB.ComboBox cmbTiporeporte 
         Height          =   315
         Left            =   150
         TabIndex        =   10
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Agente"
      Height          =   795
      Left            =   900
      TabIndex        =   7
      Top             =   1920
      Width           =   3405
      Begin VB.ComboBox cmbAgentes 
         Height          =   315
         Left            =   150
         TabIndex        =   8
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fecha Final"
      Height          =   795
      Left            =   2670
      TabIndex        =   5
      Top             =   990
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   180
         TabIndex        =   6
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176619521
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Left            =   900
      TabIndex        =   3
      Top             =   990
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   180
         TabIndex        =   4
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   176619521
         CurrentDate     =   40795
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1485
      MouseIcon       =   "frmImprimirPedETotPar.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirPedETotPar.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4020
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2775
      MouseIcon       =   "frmImprimirPedETotPar.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirPedETotPar.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4020
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   840
      Top             =   4290
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5145
      DesignHeight    =   4980
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   270
      OleObjectBlob   =   "frmImprimirPedETotPar.frx":1FA8
      Top             =   4260
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Pedidos Entregados Total y/o Parcialmente"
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
      Height          =   720
      Left            =   90
      TabIndex        =   2
      Top             =   90
      Width           =   4935
   End
End
Attribute VB_Name = "frmImprimirPedETotPar"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : frmImprimirPedETotPar
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- :
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Vistas            :
'     Stored Procedures :
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion    As New Procesos

Dim mi_conexion   As ADODB.Connection

Dim mi_recordset  As ADODB.Recordset

Dim Query         As String

Dim mi_comando    As Command

Dim Error         As Boolean

Dim registro      As Integer

Dim vnNumAgente   As Integer

Dim vnTipoReporte As Integer

Private Sub cmbAgentes_Click()
    vnNumAgente = cmbAgentes.ItemData(cmbAgentes.ListIndex)
End Sub

Private Sub cmbTiporeporte_Click()
    vnTipoReporte = cmbTiporeporte.ItemData(cmbTiporeporte.ListIndex)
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
  
    vsparametros = vnTipoReporte & "," & vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 68, vsparametros)
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Aplicar_skin Me
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
     
    xQuery = "Execute FechasPedCompletosYParciales"
    Error = False
    Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
     
    If Not mi_recordset.EOF Then
        FechaInicial = Format(mi_recordset.Fields("FechaInicial"), "dd/mm/yyyy")
        FechaFinal = Format(mi_recordset.Fields("FechaFinal"), "dd/mm/yyyy")
    Else
        FechaInicial = Now
        FechaFinal = Now
    End If
    
    Call LlenaClientes
    Call LlenaTipoReporte
     
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaClientes()
    xQuery = "Execute ComboAgentes"
  
    With cmbAgentes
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
        
        .ListIndex = 0
        
    End With

End Sub

Private Sub LlenaTipoReporte()

    With cmbTiporeporte
        .Clear
    
        .AddItem "Entregados Total y Parcialmente"
        .ItemData(.NewIndex) = 0
        
        .AddItem "Entregados Totalmente"
        .ItemData(.NewIndex) = 1
        
        .AddItem "Entregados Parcialmente"
        .ItemData(.NewIndex) = 2
        
        .ListIndex = 0
        
    End With

End Sub

