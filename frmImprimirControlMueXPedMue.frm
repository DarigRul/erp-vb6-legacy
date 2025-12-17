VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirControlMueXPedMue 
   Caption         =   "Muestras Pendientes Por Entregar"
   ClientHeight    =   2025
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5280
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
   ScaleHeight     =   3450.364
   ScaleMode       =   0  'User
   ScaleWidth      =   5280
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   435
      Left            =   3420
      TabIndex        =   7
      Top             =   1380
      Width           =   990
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir"
      Height          =   450
      Left            =   1020
      TabIndex        =   6
      Top             =   1380
      Width           =   810
   End
   Begin VB.Frame FraAgente 
      Caption         =   "Agente"
      Height          =   195
      Left            =   960
      TabIndex        =   4
      Top             =   1140
      Visible         =   0   'False
      Width           =   3465
      Begin VB.ComboBox cmbAgentes 
         Height          =   315
         Left            =   150
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame FraFechaFinal 
      Caption         =   "Fecha Final"
      Height          =   795
      Left            =   2760
      TabIndex        =   2
      Top             =   360
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   180
         TabIndex        =   3
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   173604865
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame FraFechaInicial 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Left            =   960
      TabIndex        =   0
      Top             =   360
      Width           =   1635
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   180
         TabIndex        =   1
         Top             =   300
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   173604865
         CurrentDate     =   40795
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   480
      OleObjectBlob   =   "frmImprimirControlMueXPedMue.frx":0000
      Top             =   1260
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   0
      Top             =   1260
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5280
      DesignHeight    =   2025
   End
End
Attribute VB_Name = "frmImprimirControlMueXPedMue"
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
  
    Call ImprimirDocumento(Me, 91, vsparametros)
  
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
     
    xQuery = "Execute FechasMuePendientesxEntregar"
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

