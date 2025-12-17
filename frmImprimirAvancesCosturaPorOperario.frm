VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirAvancesCosturaPorOperario 
   ClientHeight    =   5610
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5025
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
   ScaleHeight     =   5610
   ScaleWidth      =   5025
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton Option1 
      Caption         =   "Option2"
      Height          =   315
      Index           =   1
      Left            =   300
      TabIndex        =   12
      Top             =   2700
      Width           =   255
   End
   Begin VB.OptionButton Option1 
      Caption         =   "Option1"
      Height          =   315
      Index           =   0
      Left            =   300
      TabIndex        =   11
      Top             =   1440
      Value           =   -1  'True
      Width           =   255
   End
   Begin VB.Frame Frame4 
      Caption         =   "No Pedido"
      Height          =   1155
      Left            =   840
      TabIndex        =   8
      Top             =   2220
      Width           =   3375
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   1860
         OleObjectBlob   =   "frmImprimirAvancesCosturaPorOperario.frx":0000
         TabIndex        =   16
         Top             =   300
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   300
         OleObjectBlob   =   "frmImprimirAvancesCosturaPorOperario.frx":0068
         TabIndex        =   15
         Top             =   300
         Width           =   1215
      End
      Begin VB.TextBox PedidoFinal 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   1860
         MaxLength       =   15
         TabIndex        =   10
         Top             =   540
         Width           =   1215
      End
      Begin VB.TextBox PedidoInicial 
         Alignment       =   2  'Center
         Height          =   315
         Left            =   300
         MaxLength       =   15
         TabIndex        =   9
         Top             =   540
         Width           =   1215
      End
   End
   Begin VB.Frame Frame3 
      Caption         =   "Operario"
      Height          =   795
      Left            =   810
      TabIndex        =   5
      Top             =   3600
      Width           =   3405
      Begin VB.ComboBox combo1 
         Height          =   315
         Index           =   0
         Left            =   150
         TabIndex        =   6
         Top             =   300
         Width           =   3105
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha Entrega Real Composturas"
      Height          =   1155
      Left            =   810
      TabIndex        =   3
      Top             =   870
      Width           =   3435
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   1860
         OleObjectBlob   =   "frmImprimirAvancesCosturaPorOperario.frx":00D4
         TabIndex        =   14
         Top             =   300
         Width           =   1275
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   300
         OleObjectBlob   =   "frmImprimirAvancesCosturaPorOperario.frx":013C
         TabIndex        =   13
         Top             =   300
         Width           =   1275
      End
      Begin MSComCtl2.DTPicker FechaFinal 
         Height          =   345
         Left            =   1860
         TabIndex        =   7
         Top             =   540
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   173735937
         CurrentDate     =   40795
      End
      Begin MSComCtl2.DTPicker FechaInicial 
         Height          =   345
         Left            =   300
         TabIndex        =   4
         Top             =   540
         Width           =   1275
         _ExtentX        =   2249
         _ExtentY        =   609
         _Version        =   393216
         Format          =   173735937
         CurrentDate     =   40795
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1462
      MouseIcon       =   "frmImprimirAvancesCosturaPorOperario.frx":01A8
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirAvancesCosturaPorOperario.frx":04B2
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4620
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2707
      MouseIcon       =   "frmImprimirAvancesCosturaPorOperario.frx":117C
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirAvancesCosturaPorOperario.frx":1486
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4620
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   420
      Top             =   4590
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5025
      DesignHeight    =   5610
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   -30
      OleObjectBlob   =   "frmImprimirAvancesCosturaPorOperario.frx":2150
      Top             =   4620
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Avances de Costura por Operario"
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
      Left            =   45
      TabIndex        =   2
      Top             =   210
      Width           =   4935
   End
End
Attribute VB_Name = "frmImprimirAvancesCosturaPorOperario"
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

Dim vnOperarioId As Integer

Private Sub Option1_Click(Index As Integer)

    If Index = 0 Then
        FechaInicial.Enabled = True
        FechaFinal.Enabled = True
        PedidoInicial.Enabled = False
        PedidoFinal.Enabled = False
        
        'Muestra la fecha minima y màxima de entrega real de composturas
        
        xQuery = "Execute FechasAvancesCosturaXOperario"
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
         
        If Not mi_recordset.EOF Then
            FechaInicial.value = Format(mi_recordset.Fields("FechaInicial"), "dd/mm/yyyy")
            FechaFinal.value = Format(mi_recordset.Fields("FechaFinal"), "dd/mm/yyyy")
        Else
            FechaInicial.value = Now
            FechaFinal.value = Now
        End If
        
    ElseIf Index = 1 Then
        FechaInicial.Enabled = False
        FechaFinal.Enabled = False
        PedidoInicial.Enabled = True
        PedidoFinal.Enabled = True
    
        'Muestra el nùmero de pedido mínimo y máximo
        
        xQuery = "Execute NoPedidoAvancesCosturaXOperario"
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
         
        If Not mi_recordset.EOF Then
            PedidoInicial.Text = mi_recordset.Fields("NoPedidoinicial")
            PedidoFinal.Text = mi_recordset.Fields("NoPedidofinal")
        Else
            PedidoInicial.Text = ""
            PedidoFinal.Text = ""
        End If
    
    End If

End Sub

Private Sub combo1_Click(Index As Integer)

    Select Case Index
    
        Case 0 'Operario
            vnOperarioId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End Select

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdImprimir_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim FechaICadena As String

    Dim FechaFCadena As String
  
    Dim NoPedidoI    As String

    Dim NoPedidoF    As String

    Dim vsparametros As String
  
    If Option1(0).value Then
  
        If FechaInicial.value > FechaFinal.value Then
            MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

            Exit Sub

        End If
    
        FechaI = Format(FechaInicial.value, "yyyymmdd")
        FechaF = Format(FechaFinal.value, "yyyymmdd")
        FechaICadena = Format(FechaInicial.value, "dd/mm/yyyy")
        FechaFCadena = Format(FechaFinal.value, "dd/mm/yyyy")
    
        vsparametros = "0,'" & FechaI & "','" & FechaF & "','','','" & FechaICadena & "','" & FechaFCadena & "'," & vnOperarioId
    
    ElseIf Option1(1).value Then
  
        If PedidoInicial.Text > PedidoFinal.Text Then
            MsgBox "Rango incorrecto de NoPedidos", Box_Exclamacion, "Uniformes Altima"

            Exit Sub

        End If
  
        NoPedidoI = Trim(PedidoInicial.Text)
        NoPedidoF = Trim(PedidoFinal.Text)
    
        vsparametros = "1, NULL, NULL,'" & NoPedidoI & "','" & NoPedidoF & "', NULL, NULL," & vnOperarioId
  
    End If
  
    Call ImprimirDocumento(Me, 70, vsparametros)
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub FechaFinal_GotFocus()
    '    PedidoInicial.Enabled = False
    '    PedidoFinal.Enabled = False
    '    Option1.value = True
End Sub

Private Sub FechaInicial_GotFocus()
    '    PedidoInicial.Enabled = False
    '    PedidoFinal.Enabled = False
    '    Option1.value = True
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Aplicar_skin Me
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    Call LlenaCombos(0) 'Llena combo Operarios
    Option1(0).value = True
    Option1_Click 0
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaCombos(pIndice As Integer)

    Select Case pIndice

        Case 0 'Operarios
            vnOperarioId = 0
            xQuery = "Execute ComboPersonalCostura"
    End Select

    With Combo1(pIndice)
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
        
        Combo1(pIndice).ListIndex = 0
        
    End With

End Sub

'Private Sub PedidoFinal_GotFocus()
'    FechaInicial.Enabled = False
'    FechaFinal.Enabled = False
'    Option2.value = True
'End Sub
'
'Private Sub PedidoInicial_GotFocus()
'    FechaInicial.Enabled = False
'    FechaFinal.Enabled = False
'    Option2.value = True
'End Sub
