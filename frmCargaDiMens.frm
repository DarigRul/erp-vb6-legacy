VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmCargaDiMens 
   Caption         =   "Carga de Producción Mensual"
   ClientHeight    =   2220
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5370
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
   ScaleHeight     =   2220
   ScaleWidth      =   5370
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdmuestras 
      Caption         =   "Imprimir"
      Height          =   360
      Left            =   3000
      TabIndex        =   7
      Top             =   1320
      Width           =   990
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   360
      Left            =   4140
      TabIndex        =   6
      Top             =   1320
      Width           =   1110
   End
   Begin VB.Frame Frame3 
      Caption         =   "Agente"
      Height          =   135
      Left            =   900
      TabIndex        =   4
      Top             =   -60
      Visible         =   0   'False
      Width           =   3405
      Begin VB.ComboBox cmbAgentes 
         Height          =   315
         Left            =   150
         TabIndex        =   5
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Fecha Final"
      Height          =   795
      Left            =   3180
      TabIndex        =   2
      Top             =   120
      Width           =   1815
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   609
         _Version        =   393216
         Format          =   175046657
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Left            =   360
      TabIndex        =   0
      Top             =   180
      Width           =   1815
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   609
         _Version        =   393216
         CalendarBackColor=   16777215
         Format          =   175046657
         CurrentDate     =   42370
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   480
      Top             =   1170
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5370
      DesignHeight    =   2220
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   -90
      OleObjectBlob   =   "frmCargaDiMens.frx":0000
      Top             =   1140
   End
End
Attribute VB_Name = "frmCargaDiMens"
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
  
    Call ImprimirDocumento(Me, 89, vsparametros)
  
End Sub

Private Sub cmdMuestrasProd_Click()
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
  
    Call ImprimirDocumento(Me, 88, vsparametros)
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
  
    Call ImprimirDocumento(Me, 84, vsparametros)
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
  
    Call ImprimirDocumento(Me, 81, vsparametros)
  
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
  
    Call ImprimirDocumento(Me, 80, vsparametros)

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
        FechaInicial = "01/01/2016"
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

