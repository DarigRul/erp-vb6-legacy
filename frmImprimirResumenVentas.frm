VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form frmImprimirResumenVentas 
   AutoRedraw      =   -1  'True
   Caption         =   "Resumen de Ventas Por Prendas"
   ClientHeight    =   5640
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5400
   DrawMode        =   15  'Merge Pen Not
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
   ScaleHeight     =   5640
   ScaleWidth      =   5400
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   795
      Left            =   2025
      MouseIcon       =   "frmImprimirResumenVentas.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirResumenVentas.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   10
      Top             =   4770
      Width           =   855
   End
   Begin VB.Frame FraFechaInicial 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Left            =   810
      TabIndex        =   8
      Top             =   660
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   180
         TabIndex        =   9
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   178847745
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame FraFechaFinal 
      Caption         =   "Fecha Final"
      Height          =   795
      Left            =   2580
      TabIndex        =   6
      Top             =   660
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   180
         TabIndex        =   7
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   178847745
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame FraAgente 
      Caption         =   "Agente"
      Height          =   795
      Left            =   810
      TabIndex        =   4
      Top             =   1590
      Width           =   3405
      Begin VB.ComboBox cmbAgentes 
         Height          =   315
         Left            =   150
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame FraTipoDe 
      Caption         =   "Tipo de Pedido"
      Height          =   2295
      Left            =   810
      TabIndex        =   0
      Top             =   2460
      Width           =   3435
      Begin VB.CommandButton cmdTodos 
         Caption         =   "Todos"
         Height          =   360
         Left            =   720
         TabIndex        =   3
         Top             =   420
         Width           =   1950
      End
      Begin VB.CommandButton cmdReposiciones 
         Caption         =   "Reposiciones"
         Height          =   360
         Left            =   720
         TabIndex        =   2
         Top             =   1680
         Width           =   1950
      End
      Begin VB.CommandButton cmdNormalesY 
         Caption         =   "Normales y Adicionales (Incluyendo SPF´s)"
         Height          =   660
         Left            =   60
         TabIndex        =   1
         Top             =   900
         Width           =   3270
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   180
      OleObjectBlob   =   "frmImprimirResumenVentas.frx":0FD4
      Top             =   5040
   End
   Begin VB.Label lblResumenDe 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Resumen de Ventas Por Prendas"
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
      Left            =   525
      TabIndex        =   11
      Top             =   60
      Width           =   4245
   End
End
Attribute VB_Name = "frmImprimirResumenVentas"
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

Dim vnNumAgente  As Integer
Public ImprimirTipo As Boolean


Private Sub cmbAgentes_Click()
    vnNumAgente = cmbAgentes.ItemData(cmbAgentes.ListIndex)
End Sub

Private Sub cmdImprimir_Click()
    '  Dim FechaI As String
    '  Dim FechaF As String
    '  Dim vsparametros As String
    '
    '  If FechaInicial.value > FechaFinal.value Then
    '    MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"
    '    Exit Sub
    '  End If
    '
    '  FechaI = Format(FechaInicial.value, "yyyymmdd")
    '  FechaF = Format(FechaFinal.value, "yyyymmdd")
    '
    ''  vsParametros = "'" & FechaI & "', '" & FechaF & "'"
    '  vsparametros = vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
    '
    '  Call ImprimirDocumento(Me, 41, vsparametros)
  
End Sub

Private Sub cmdMuestras_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    '  vsParametros = "'" & FechaI & "', '" & FechaF & "'"
    vsparametros = vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 82, vsparametros)
  
End Sub

Private Sub cmdNormalesY_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    '  vsParametros = "'" & FechaI & "', '" & FechaF & "'"
    vsparametros = vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 87, vsparametros)
End Sub

Private Sub cmdReposiciones_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    '  vsParametros = "'" & FechaI & "', '" & FechaF & "'"
    vsparametros = vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 86, vsparametros)
  
End Sub

Private Sub cmdStocks_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    '  vsParametros = "'" & FechaI & "', '" & FechaF & "'"
    vsparametros = vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 83, vsparametros)
End Sub

Private Sub cmdTodos_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim vsparametros As String
  
    If FechaInicial.value > FechaFinal.value Then
        MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    FechaI = Format(FechaInicial.value, "yyyymmdd")
    FechaF = Format(FechaFinal.value, "yyyymmdd")
  
    '  vsParametros = "'" & FechaI & "', '" & FechaF & "'"
    vsparametros = vnNumAgente & ", '" & FechaI & "', '" & FechaF & "'"
  
    Call ImprimirDocumento(Me, 85, vsparametros)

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
     
    xQuery = "Execute FechasPedEntregadosTot"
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
        
        cmbAgentes.ListIndex = 0
        
    End With

End Sub

