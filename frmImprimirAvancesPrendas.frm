VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form frmImprimirAvancesPrendas 
   ClientHeight    =   5430
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5250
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
   ScaleHeight     =   5430
   ScaleWidth      =   5250
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.OptionButton Option1 
      Height          =   555
      Index           =   1
      Left            =   360
      TabIndex        =   15
      Top             =   2160
      Width           =   375
   End
   Begin VB.OptionButton Option1 
      Height          =   435
      Index           =   0
      Left            =   360
      TabIndex        =   14
      Top             =   1320
      Width           =   315
   End
   Begin VB.Frame FraNoPedido 
      Caption         =   "No. Pedido"
      Height          =   1035
      Index           =   1
      Left            =   900
      TabIndex        =   9
      Top             =   2100
      Width           =   3435
      Begin VB.TextBox txtFinal 
         Height          =   315
         Left            =   1920
         TabIndex        =   11
         Top             =   540
         Width           =   1275
      End
      Begin VB.TextBox txtInicial 
         Height          =   315
         Left            =   180
         TabIndex        =   10
         Top             =   540
         Width           =   1275
      End
      Begin VB.Label lblFinal 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Final"
         Height          =   195
         Index           =   1
         Left            =   2355
         TabIndex        =   13
         Top             =   300
         Width           =   405
      End
      Begin VB.Label lblInicial 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Inicial"
         Height          =   195
         Index           =   0
         Left            =   615
         TabIndex        =   12
         Top             =   300
         Width           =   405
      End
   End
   Begin VB.Frame Frame3 
      Height          =   795
      Left            =   900
      TabIndex        =   7
      Top             =   3540
      Width           =   3405
      Begin VB.ComboBox Combo1 
         Height          =   315
         Index           =   0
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
      Top             =   1050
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
         Format          =   176750593
         CurrentDate     =   40795
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Fecha Inicial"
      Height          =   795
      Index           =   0
      Left            =   960
      TabIndex        =   3
      Top             =   1080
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
         Format          =   176750593
         CurrentDate     =   40795
      End
   End
   Begin VB.CommandButton cmdImprimir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Default         =   -1  'True
      Height          =   735
      Left            =   1485
      MouseIcon       =   "frmImprimirAvancesPrendas.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirAvancesPrendas.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4560
      Width           =   945
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   2775
      MouseIcon       =   "frmImprimirAvancesPrendas.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "frmImprimirAvancesPrendas.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4560
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   840
      Top             =   4830
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5250
      DesignHeight    =   5430
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   270
      OleObjectBlob   =   "frmImprimirAvancesPrendas.frx":1FA8
      Top             =   4800
   End
   Begin VB.Label lblLabel1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Avances De Prendas"
      Height          =   195
      Left            =   1883
      TabIndex        =   17
      Top             =   3300
      Width           =   1485
   End
   Begin VB.Label lblFechaPlaneada 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Planeada Composturas"
      Height          =   195
      Left            =   900
      TabIndex        =   16
      Top             =   840
      Width           =   2130
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Avances de Prendas"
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
      Left            =   90
      TabIndex        =   2
      Top             =   210
      Width           =   5055
   End
End
Attribute VB_Name = "frmImprimirAvancesPrendas"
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

Dim vTipoProceso As Integer

Private Sub combo1_Click(Index As Integer)
    vTipoProceso = Combo1(0).ItemData(Combo1(0).ListIndex)
End Sub

Private Sub cmdImprimir_Click()

    Dim FechaI       As String

    Dim FechaF       As String

    Dim PedidoI      As String

    Dim PedidoF      As String

    Dim vsparametros As String
  
    If Option1(0).value Then
         
        If FechaInicial.value > FechaFinal.value Then
            MsgBox "Rango incorrecto de fechas", Box_Exclamacion, "Uniformes Altima"

            Exit Sub

        End If
  
        FechaI = Format(FechaInicial.value, "yyyymmdd")
        FechaF = Format(FechaFinal.value, "yyyymmdd")
  
        vsparametros = "" & vTipoProceso & ", '" & FechaI & "', '" & FechaF & "', ' ', ' '"
  
        Call ImprimirDocumento(Me, 69, vsparametros)
  
    ElseIf Option1(1).value Then
          
        If Trim$(txtInicial.Text) = "" Then
            MsgBox "Es necesario escribir el rango inicial", Box_Informacion
        ElseIf Trim$(txtFinal.Text) = "" Then
            MsgBox "Es necesario escribir el rango final", Box_Informacion
        Else
  
            PedidoI = Format(txtInicial.Text)
            PedidoF = Format(txtFinal.Text)
  
            vsparametros = "" & vTipoProceso & ", '','', '" & Trim$(txtInicial.Text) & "','" & Trim$(txtFinal.Text) & "'"
  
            Call ImprimirDocumento(Me, 69, vsparametros)
        End If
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
  
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    '    Call LlenaClientes
    LlenaCombo1 0
    Option1(0).value = True
         
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Option1_Click(Index As Integer)

    If Index = 0 Then
   
        txtInicial.Enabled = False
        txtFinal.Enabled = False
        
        FechaInicial.Enabled = True
        FechaFinal.Enabled = True
        
        xQuery = "Execute FechasAvancesPrendas"
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
     
        If Not mi_recordset.EOF Then
            If Not IsNull(mi_recordset.Fields("FechaInicial")) Then
                FechaInicial.value = Format(mi_recordset.Fields("FechaInicial"), "dd/mm/yyyy")
                FechaFinal.value = Format(mi_recordset.Fields("FechaFinal"), "dd/mm/yyyy")
            Else
                FechaInicial = Now
                FechaFinal = Now
            End If

        Else
            FechaInicial = Now
            FechaFinal = Now
        End If
            
    ElseIf Index = 1 Then

        FechaInicial.Enabled = False
        FechaFinal.Enabled = False
        
        txtInicial.Enabled = True
        txtFinal.Enabled = True
        
        Dim vsparametros As String
        
        xQuery = "Execute NoPedidoAvancesPrendas"
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
  
        If Not mi_recordset.EOF Then
            txtInicial.Text = Format(mi_recordset.Fields("PedidoI") & ",")
            txtFinal.Text = Format(mi_recordset.Fields("PedidoF") & "")
        Else
            txtInicial.Text = ""
            txtFinal.Text = ""
        End If
        
    End If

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

        Case 48 To 57, 8  'admite solo números y backspace
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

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

        Case 48 To 57, 8  'admite solo números y backspace
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub LlenaCombo1(pIndice As Integer)

    With Combo1(pIndice)
        .Clear

        '        Error = False
        '        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .Text = "TODAS"

        .AddItem "TODAS"
        .ItemData(.NewIndex) = 0
                
        .AddItem "Marcadas por Coser"
        .ItemData(.NewIndex) = 1
    
        .AddItem "Marcadas y Cosidas"
        .ItemData(.NewIndex) = 2
    
        .AddItem "Por Marcar"
        .ItemData(.NewIndex) = 3
    
    End With
        
End Sub

