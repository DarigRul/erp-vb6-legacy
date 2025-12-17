VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form CANDADO 
   BackColor       =   &H00E0E0E0&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Abrir/Cerrar Expediente Producción"
   ClientHeight    =   7920
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4470
   Icon            =   "Muestrario.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   ScaleHeight     =   7920
   ScaleWidth      =   4470
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   855
      Left            =   3540
      MouseIcon       =   "Muestrario.frx":030A
      MousePointer    =   99  'Custom
      Picture         =   "Muestrario.frx":0614
      Style           =   1  'Graphical
      TabIndex        =   39
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6840
      Width           =   855
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Cerrados"
      Height          =   255
      Left            =   2940
      TabIndex        =   37
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Re-Abiertos"
      Height          =   255
      Left            =   1620
      TabIndex        =   35
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Sin Cerrar"
      Height          =   255
      Left            =   420
      TabIndex        =   34
      Top             =   1800
      Width           =   1215
   End
   Begin VB.Frame FProceso 
      BackColor       =   &H00CE9611&
      Caption         =   "            ¡ Uniformes Altima !                "
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   1935
      Left            =   720
      TabIndex        =   23
      Top             =   3600
      Visible         =   0   'False
      Width           =   3135
      Begin VB.PictureBox lblfondo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "Muestrario.frx":12DE
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   26
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentDown 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            BackColor       =   &H80000005&
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   960
            TabIndex        =   27
            Top             =   0
            Width           =   735
         End
      End
      Begin VB.PictureBox lblBarra 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "Muestrario.frx":3070
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   24
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentUp 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   255
            Left            =   960
            TabIndex        =   25
            Top             =   0
            Width           =   735
         End
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
         Height          =   615
         Left            =   240
         OleObjectBlob   =   "Muestrario.frx":4E02
         TabIndex        =   28
         Top             =   360
         Width           =   2655
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "Muestrario.frx":4E6E
         TabIndex        =   29
         Top             =   1080
         Width           =   2775
      End
   End
   Begin VB.CommandButton cmdConsulta 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Consulta de pedidos cerrados"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   1140
      Picture         =   "Muestrario.frx":4ED4
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   6840
      Width           =   1215
   End
   Begin VB.CommandButton cmdAbrir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Abrir Expediente"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   2460
      Picture         =   "Muestrario.frx":51DE
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   6840
      Width           =   855
   End
   Begin VB.TextBox Text2 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   2400
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   960
      Visible         =   0   'False
      Width           =   1575
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar Expediente"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   180
      Picture         =   "Muestrario.frx":553F
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   6840
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "Muestrario.frx":5946
      Top             =   0
   End
   Begin VB.ListBox LSTOrigen 
      Height          =   4155
      Left            =   420
      Sorted          =   -1  'True
      TabIndex        =   31
      Top             =   2400
      Width           =   1455
   End
   Begin VB.ListBox LSTDestino 
      Height          =   4155
      Left            =   2700
      Sorted          =   -1  'True
      TabIndex        =   32
      Top             =   2400
      Width           =   1455
   End
   Begin VB.PictureBox Picture1 
      Height          =   615
      Left            =   1980
      Picture         =   "Muestrario.frx":5B7A
      ScaleHeight     =   555
      ScaleWidth      =   555
      TabIndex        =   33
      Top             =   4200
      Width           =   615
   End
   Begin VB.Label LPedido 
      Height          =   375
      Left            =   4080
      TabIndex        =   38
      Top             =   3120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Escoga una opción de Pedido(s):"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   36
      Top             =   1440
      Width           =   4335
   End
   Begin VB.Label Label21 
      Caption         =   "Label21"
      Height          =   255
      Left            =   4080
      TabIndex        =   30
      Top             =   4200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label20 
      Caption         =   "Label20"
      Height          =   255
      Left            =   4080
      TabIndex        =   22
      Top             =   4680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label19 
      Caption         =   "Label19"
      Height          =   255
      Left            =   4080
      TabIndex        =   21
      Top             =   4440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label18 
      Caption         =   "Label18"
      Height          =   255
      Left            =   4080
      TabIndex        =   20
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label17 
      Caption         =   "Label17"
      Height          =   255
      Left            =   4080
      TabIndex        =   19
      Top             =   3720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label16 
      Caption         =   "Label16"
      Height          =   255
      Left            =   4080
      TabIndex        =   18
      Top             =   4920
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label15 
      Caption         =   "Label15"
      Height          =   255
      Left            =   4080
      TabIndex        =   17
      Top             =   5160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label14 
      Caption         =   "Label14"
      Height          =   255
      Left            =   4080
      TabIndex        =   16
      Top             =   5400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label13 
      Caption         =   "Label13"
      Height          =   255
      Left            =   4200
      TabIndex        =   15
      Top             =   5400
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label12 
      Caption         =   "Label12"
      Height          =   255
      Left            =   4080
      TabIndex        =   14
      Top             =   5640
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label11 
      Caption         =   "Label11"
      Height          =   255
      Left            =   4080
      TabIndex        =   13
      Top             =   5880
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label10 
      Caption         =   "Label10"
      Height          =   255
      Left            =   4080
      TabIndex        =   12
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label9 
      Caption         =   "Label9"
      Height          =   255
      Left            =   4080
      TabIndex        =   11
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label7 
      Caption         =   "Label7"
      Height          =   255
      Left            =   4080
      TabIndex        =   10
      Top             =   3480
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label8 
      Caption         =   "Label8"
      Height          =   255
      Left            =   4200
      TabIndex        =   9
      Top             =   2760
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label6 
      Caption         =   "Label6"
      Height          =   255
      Left            =   4080
      TabIndex        =   8
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label5 
      Caption         =   "Label5"
      Height          =   255
      Left            =   4080
      TabIndex        =   7
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label4 
      Caption         =   "Label4"
      Height          =   255
      Left            =   4080
      TabIndex        =   6
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label3 
      Caption         =   "Label3"
      Height          =   255
      Left            =   4080
      TabIndex        =   5
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Image Image2 
      Height          =   615
      Left            =   1357
      Picture         =   "Muestrario.frx":5FBC
      Stretch         =   -1  'True
      Top             =   120
      Width           =   1860
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de Acceso:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   720
      TabIndex        =   4
      Top             =   960
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Image Image1 
      Height          =   375
      Left            =   240
      Picture         =   "Muestrario.frx":9526
      Stretch         =   -1  'True
      Top             =   840
      Visible         =   0   'False
      Width           =   375
   End
End
Attribute VB_Name = "CANDADO"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'*************************************************************'
'********** PROGRAMA CANDADO *********************************'
'*************************************************************'
'Descripción: Programa que sirve para cerrar el expediente
'             de ventas y seguir con el proceso de producción.
'             ó en su momento volver a permitir modificar dicho
'             expediente siempre y cuando con autorización.
'*************************************************************'
'*************************************************************'

Option Explicit

Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset

Dim mi_comando As Command
Dim rst As ADODB.Recordset
Dim Error As Boolean

Dim FechaRecibido As Date, FechaTomaTalla As Date
Dim FechaEntrega As Date, FechaAnticipo As Date
Dim DiasProduccion As Integer, DiasAnticipo As Integer, DiasTomaTalla As Integer
Dim DiasEstablecidos As Integer, Contador As Integer
Dim DiasDiferencia As Integer, DiasDifAnt As Integer, DiasDifTallas As Integer
Dim lineaCD, LineaP As String
Dim consumt As Double
Dim consumf As Double
Dim i As Integer
Dim tott As Double
Dim totf As Double
Dim Diferencia As Double
Dim ConsumoDif As Double
Dim ConsumoTela As Double
Dim ConsumoForro As Double
Dim ConsumoXPrenda As Double
Dim vfecha As String
Dim vAsunto    As String
Dim vMensaje   As String

Private Sub Check1_Click()
    
    If Check1.value = 1 Then
        
        Check2.value = 0
        Check3.value = 0
        Check2.Enabled = False
        Check3.Enabled = False
        CmdCerrar.Enabled = True
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = False
            
        'Consulta para obtener los pedidos que no se han cerrados.
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute PedidosAbiertos", mi_conexion, mi_recordset, False, False)
        
        LSTOrigen.Clear
        LSTDestino.Clear
        While Not mi_recordset.EOF
        
            LSTOrigen.AddItem mi_recordset("NoPedido").value
            
            mi_recordset.MoveNext
        Wend
    
        mi_recordset.Close
        Set mi_recordset = Nothing
            
    Else
        
        Check2.value = 0
        Check3.value = 0
        Check2.Enabled = True
        Check3.Enabled = True
        LSTOrigen.Clear
        LSTDestino.Clear
        CmdCerrar.Enabled = False
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = True
    End If
End Sub

Private Sub Check2_Click()
        
    If Check2.value = 1 Then
        
        Check1.value = 0
        Check3.value = 0
        Check1.Enabled = False
        Check3.Enabled = False
        CmdCerrar.Enabled = True
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = False
        
        'Consulta para obtener los pedidos que no se han cerrados.
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute PedidosAbiertos2", mi_conexion, mi_recordset, False, False)
        
        LSTOrigen.Clear
        LSTDestino.Clear
        While Not mi_recordset.EOF
        
            LSTOrigen.AddItem mi_recordset("NoPedido").value
            
            mi_recordset.MoveNext
        Wend
    
        mi_recordset.Close
        Set mi_recordset = Nothing
        
        
    Else
        
        Check1.value = 0
        Check3.value = 0
        Check1.Enabled = True
        Check3.Enabled = True
        LSTOrigen.Clear
        LSTDestino.Clear
        CmdCerrar.Enabled = False
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = True
        
    End If
    
End Sub

Private Sub Check3_Click()
    
    If Check3.value = 1 Then
        
        Check1.value = 0
        Check2.value = 0
        Check1.Enabled = False
        Check2.Enabled = False
        CmdCerrar.Enabled = False
        cmdAbrir.Enabled = True
        cmdConsulta.Enabled = False
        
        'Consulta para obtener los pedidos que no se han cerrados.
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute PedidosCerrados", mi_conexion, mi_recordset, False, False)
        
        LSTOrigen.Clear
        LSTDestino.Clear
        While Not mi_recordset.EOF
        
            LSTOrigen.AddItem mi_recordset("NoPedido").value
            
            mi_recordset.MoveNext
        Wend
    
        mi_recordset.Close
        Set mi_recordset = Nothing
        
            
    Else
        
        Check1.value = 0
        Check2.value = 0
        Check1.Enabled = True
        Check2.Enabled = True
        LSTOrigen.Clear
        LSTDestino.Clear
        CmdCerrar.Enabled = False
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = True
        
    End If
    
End Sub

Private Sub cmdConsulta_Click()
    'Abre Pantalla de consulta de Pedidos Recibidos
    
    CONSULTA_RECEPCION.Show vbModal
End Sub

Private Sub cmdSalir_Click()
    mi_conexion.Close
    Unload Me
End Sub

Private Sub Form_Load()
    
    Aplicar_skin Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
    
    Set oDatosAutorizacion = New cDatosAutorizacion
    
'    Text2.MaxLength = 6
    CmdCerrar.Enabled = False
    cmdAbrir.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Unload CONSULTA_RECEPCION
    Set CONSULTA_RECEPCION = Nothing
    Set CANDADO = Nothing
    
    Set oDatosAutorizacion = New cDatosAutorizacion
End Sub

Private Sub cmdCerrar_Click()
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If
    
    Dim registro As Integer
    Dim vnPedidoID As Integer
    
    DiasProduccion = 0
    DiasEstablecidos = 0
    DiasDiferencia = 0
    DiasAnticipo = 0
    DiasTomaTalla = 0
    DiasDifAnt = 0
    DiasDifTallas = 0
    
    If LSTDestino.ListCount = 0 Then
        MsgBox "Selecciona algun Pedido de la lista", vbCritical, "Uniformes Altima"
        LSTDestino.SetFocus
        Exit Sub
        
    Else
            
        'Pedidos que no se han cerrado, realizar esta accion
            
        If Check1.value = 1 Then
            
            For Contador = 0 To LSTDestino.ListCount - 1
                LPedido = ""
                LPedido = LSTDestino.List(Contador)
                   
                '-----------------------------------------------------------------------------------------
                    
                'Empieza las operaciones de cada pedido
                   
                If "MD" = Mid(LPedido, 1, 2) Then
                    CicloTPedXMod
                Else
                    CicloTPedXMod
                End If
                                    
                'Consulta para traer la fecha de entrega del pedido y el cliente.
                    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute FechasPedido '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
                        
                Set Label5.DataSource = mi_recordset
                Label5.DataField = "FechaEntrega"
                Label5 = Label5 'Fecha de Entrega
                Set Label6.DataSource = mi_recordset
                Label6.DataField = "NomCliente"
                Label6 = Label6 'Nombre de Cliente
                Set Label17.DataSource = mi_recordset
                Label17.DataField = "FechaAnticipo"
                Label17 = Label17 'Fecha de Anticipo
                Set Label18.DataSource = mi_recordset
                Label18.DataField = "FechaTomaTalla"
                Label18 = Label18 'Fecha de Toma de Tallas
                    
                'mi_recordset.Close
                'Set mi_recordset = Nothing
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                    'Consulta para traer el No. Max de Prendas y el No. Max de Personas del pedido
                        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute TotalesPedido '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
                        
                    Set Label7.DataSource = mi_recordset
                    Label7.DataField = "TotalPrendas"
                    Label7 = Label7
                        
                    'mi_recordset.Close
                    'Set mi_recordset = Nothing
                Else
                    'Consulta para traer el No. Max de Prendas y el No. Max de Personas del pedido
                        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute TotalesPedido2 '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
                        
                    Set Label7.DataSource = mi_recordset
                    Label7.DataField = "TotalPrendas"
                    Label7 = Label7
                    Set Label8.DataSource = mi_recordset
                    Label8.DataField = "TotalFolios"
                    Label8 = Label8
                        
                    'mi_recordset.Close
                    'Set mi_recordset = Nothing
                    
                End If
                    
                If Label17 = "S/Anticipo" Then
                        
                Else
                    FechaAnticipo = Label17
                End If
                    
                FechaTomaTalla = Label18
                
                FechaEntrega = Label5
                    
                'Seleccionar el dia de acuerdo a la fecha
                    
                Select Case Weekday(Date)

                    Case vbSunday       '   1   Domingo

                    Case vbMonday       '   2   Lunes

                    Case vbTuesday      '   3   Martes

                    Case vbWednesday    '   4   Miércoles

                    Case vbThursday     '   5   Jueves

                    Case vbFriday       '   6   Viernes

                    Case vbSaturday     '   7   Sábado
                End Select
                    
                'Si el dia cae en sabado aumentar 2 dias mas
                    
                If Format$(Date, "dddd") = "Sábado" Then
                    FechaRecibido = DateAdd("D", 2, Date)
                        
                    'Si el dia cae en domingo aumentar 1 dia mas
                    
                ElseIf Format$(Date, "dddd") = "Domingo" Then
                    FechaRecibido = DateAdd("D", 1, Date)
                    
                    'Si el dia es normal solo se da formato
                    
                Else
                    FechaRecibido = Format$(Date, "dd/mm/yyyy")
                    FechaTomaTalla = Format$(FechaTomaTalla, "dd/mm/yyyy")
                        
                    If Label17 = "S/Anticipo" Then
                            
                    Else
                        FechaAnticipo = Format$(FechaAnticipo, "dd/mm/yyyy")
                    End If
                        
                End If
                    
                'Sacar dias de produccion de la fecha de recepcion a la fecha de entrega
                    
                DiasProduccion = DateDiff("d", FechaRecibido, FechaEntrega)
                    
                'Sacar dias de anticipo de la fecha de recepcion a la fecha de entrega
                    
                If Label17 = "S/Anticipo" Then
                    DiasAnticipo = 0
                Else
                    DiasAnticipo = DateDiff("d", FechaAnticipo, FechaEntrega)
                End If
                    
                DiasTomaTalla = DateDiff("d", FechaTomaTalla, FechaEntrega)
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                    DiasEstablecidos = 21
                ElseIf "R-" = Mid(LPedido, 1, 2) Then
                    DiasEstablecidos = 21
                    
                ElseIf "S-" = Mid(LPedido, 1, 2) Then
                
                    If Label8 <= 5 Then
                        'Si las personas son <= 5, los dias establecidos son 30
                        DiasEstablecidos = 30
                        'Si las personas son > 5, los dias establecidos son 60
                        ElseIf Label8 > 5 Then
                        DiasEstablecidos = 60
                    End If
                Else
               
                    'Si las personas son <= 60, los dias establecidos son 60
                    If Label8 <= 50 Then
                        DiasEstablecidos = 60
                        'Si las personas son => 60, los dias establecidos son 90
                        ElseIf Label8 >= 51 Then
                        DiasEstablecidos = 90
                    End If
                    
                End If
                    
                
                'Dias de diferencia de produccion
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                DiasDiferencia = DiasProduccion - DiasEstablecidos
                ElseIf "R-" = Mid(LPedido, 1, 2) Then
               DiasDiferencia = DiasProduccion - DiasEstablecidos
                ElseIf "S-" = Mid(LPedido, 1, 2) Then
                    If Label8 <= 5 Then
                        DiasDiferencia = DiasProduccion - DiasEstablecidos
                        Else
                         DiasDiferencia = (DiasProduccion + 7) - DiasEstablecidos
                    End If
                Else
                        DiasDiferencia = (DiasProduccion + 7) - DiasEstablecidos
                   End If
                    
                'Dias de diferencia de FechaAnticipo a la entrega
                    
                DiasDifAnt = DiasAnticipo - DiasEstablecidos
                    
                'Dias de diferencia de FechaTomaTalla a la entrega
                    
                DiasDifTallas = DiasTomaTalla - DiasEstablecidos
                    
                'Insertar los datos del cierre del expediente
                    
                XSQL = "Execute AgregarCierreExpediente "
                XSQL = XSQL & "'" & LPedido & "',"
                XSQL = XSQL & "'" & Label6 & "',"
                XSQL = XSQL & "'" & FechaRecibido & "',"
                XSQL = XSQL & "'" & Label5 & "',"
                XSQL = XSQL & "" & DiasProduccion & ","
                XSQL = XSQL & "" & DiasEstablecidos & ","
                XSQL = XSQL & "" & DiasDiferencia & ","
                XSQL = XSQL & "" & Label7 & ","
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                    XSQL = XSQL & "0,"
                Else
                    XSQL = XSQL & "" & Label8 & ","
                End If
                      
                XSQL = XSQL & "'" & Label17 & "',"
                XSQL = XSQL & "'" & Label18 & "',"
                XSQL = XSQL & "" & DiasAnticipo & ","
                XSQL = XSQL & "" & DiasTomaTalla & ","
                XSQL = XSQL & "" & DiasDifAnt & ","
                XSQL = XSQL & "" & DiasDifTallas & ","
                XSQL = XSQL & "'Cerrado',"
                XSQL = XSQL & "" & oUsuario.UsuarioId & ""
                    
                Set mi_comando = New ADODB.Command
                    
                registro = 0
                VerificaPrendasNuevas
                Call usersesion.InsertarDatos(XSQL, mi_conexion, mi_comando, registro, False)
                        
                Set mi_comando = Nothing
                    
                If registro > 0 Then
                    Call TotalizaConsumos(LPedido)
                    MsgBox "Se ha cerrado el expediente del Pedido: " & LPedido & " satisfactoriamente", vbInformation, "Cierre de Expedientes"
                Else
                    MsgBox "Hubo un problema al cerrar el expediente del Pedido: " & LPedido & ", por favor verifique con su administrador", vbCritical, "Cierre de Expediente"
                        
                End If
                    
            Next
                
            Check1.value = 0
            Check2.value = 0
            Check3.value = 0
            Check1.Enabled = True
            Check2.Enabled = True
            Check3.Enabled = True
            LSTOrigen.Clear
            LSTDestino.Clear
            CmdCerrar.Enabled = False
            cmdAbrir.Enabled = False
            cmdConsulta.Enabled = True
            
            'Aqui vamos a Cerrar Pedidos que estan Abiertos
            
        ElseIf Check2.value = 1 Then
                
            For Contador = 0 To LSTDestino.ListCount - 1
                LPedido = ""
                LPedido = LSTDestino.List(Contador)
                   
                '-----------------------------------------------------------------------------------------
    
                'Empieza las operaciones de cada pedido
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                    CicloTPedXMod
                Else
                    CicloTPedXMod
                End If
    
                'Consulta para traer la fecha de entrega del pedido y el cliente.
                    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute FechaEntregaCliente '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
    
                Set Label5.DataSource = mi_recordset
                Label5.DataField = "FechaEntrega"
                Label5 = Label5 'Fecha de Entrega
                Set Label6.DataSource = mi_recordset
                Label6.DataField = "NomCliente"
                Label6 = Label6 'Nombre de Cliente
                Set Label17.DataSource = mi_recordset
                Label17.DataField = "FechaAnticipo"
                Label17 = Label17 'Fecha de Anticipo
                Set Label18.DataSource = mi_recordset
                Label18.DataField = "FechaTomaTalla"
                Label18 = Label18 'Fecha de Toma de Tallas
    
                'mi_recordset.Close
                'Set mi_recordset = Nothing
    
                If "MD" = Mid(LPedido, 1, 2) Then
    
                    'Consulta para traer el No. Max de Prendas y el No. Max de Personas del pedido
                        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute TotalesPedido3 '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
    
                    Set Label7.DataSource = mi_recordset
                    Label7.DataField = "TotalPrendas"
                    Label7 = Label7
                    'mi_recordset.Close
                    'Set mi_recordset = Nothing
    
                Else
    
                    'Consulta para traer el No. Max de Prendas y el No. Max de Personas del pedido
                        
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute TotalesPedido4 '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
    
                    Set Label7.DataSource = mi_recordset
                    Label7.DataField = "TotalPrendas"
                    Label7 = Label7
                    Set Label8.DataSource = mi_recordset
                    Label8.DataField = "TotalFolios"
                    Label8 = Label8
    
                    'mi_recordset.Close
                    'Set mi_recordset = Nothing
    
                End If
    
                'Consulta para saber si ya esta cerrado el Exp.
                    
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute VerificaExpediente '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
        
                Set Label20.DataSource = mi_recordset
                Label20.DataField = "FechaRecepcion"
                Label20 = Label20
        
                'mi_recordset.Close
                'Set mi_recordset = Nothing
                    
                If Label17 = "S/Anticipo" Then
    
                Else
                    FechaAnticipo = Label17
                End If
    
                FechaTomaTalla = Label18
    
                FechaEntrega = Label5
    
                'Seleccionar el dia de acuerdo a la fecha de recepcion
                    
                Select Case Weekday(Label20)

                    Case vbSunday       '   1   Domingo

                    Case vbMonday       '   2   Lunes

                    Case vbTuesday      '   3   Martes

                    Case vbWednesday    '   4   Miércoles

                    Case vbThursday     '   5   Jueves

                    Case vbFriday       '   6   Viernes

                    Case vbSaturday     '   7   Sábado
                End Select
    
                'Si el dia cae en sabado aumentar 2 dias mas
                    
                If Format$(Label20, "dddd") = "Sábado" Then
                    FechaRecibido = DateAdd("D", 2, Label20)
    
                    'Si el dia cae en domingo aumentar 1 dia mas
                    
                ElseIf Format$(Label20, "dddd") = "Domingo" Then
                    FechaRecibido = DateAdd("D", 1, Label20)
    
                    'Si el dia es normal solo se da formato
                    
                Else
                    FechaRecibido = Format$(Label20, "dd/mm/yyyy")
                    FechaTomaTalla = Format$(FechaTomaTalla, "dd/mm/yyyy")
    
                    If Label17 = "S/Anticipo" Then
    
                    Else
                        FechaAnticipo = Format$(FechaAnticipo, "dd/mm/yyyy")
                    End If
    
                End If
    
                'Sacar dias de produccion de la fecha de recepcion a la fecha de entrega
                    
                DiasProduccion = DateDiff("d", FechaRecibido, FechaEntrega)
    
                'Sacar dias de anticipo de la fecha de recepcion a la fecha de entrega
                    
                If Label17 = "S/Anticipo" Then
                    DiasAnticipo = 0
                Else
                    DiasAnticipo = DateDiff("d", FechaAnticipo, FechaEntrega)
                End If
    
                DiasTomaTalla = DateDiff("d", FechaTomaTalla, FechaEntrega)
    
                If "MD" = Mid(LPedido, 1, 2) Then
                    DiasEstablecidos = 21
                ElseIf "R-" = Mid(LPedido, 1, 2) Then
                    DiasEstablecidos = 21
                    
                ElseIf "S-" = Mid(LPedido, 1, 2) Then
                
                    If Label8 <= 5 Then
                        'Si las personas son <= 5, los dias establecidos son 30
                        DiasEstablecidos = 30
                        'Si las personas son > 5, los dias establecidos son 60
                        ElseIf Label8 > 5 Then
                        DiasEstablecidos = 60
                    End If
                Else
               
                    'Si las personas son <= 60, los dias establecidos son 60
                    If Label8 <= 50 Then
                        DiasEstablecidos = 60
                        'Si las personas son => 60, los dias establecidos son 90
                        ElseIf Label8 >= 51 Then
                        DiasEstablecidos = 90
                    End If
                    
                End If
                
                
                
                'Dias de diferencia de produccion
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                DiasDiferencia = DiasProduccion - DiasEstablecidos
                ElseIf "R-" = Mid(LPedido, 1, 2) Then
               DiasDiferencia = DiasProduccion - DiasEstablecidos
                ElseIf "S-" = Mid(LPedido, 1, 2) Then
                    If Label8 <= 5 Then
                        DiasDiferencia = DiasProduccion - DiasEstablecidos
                        Else
                         DiasDiferencia = (DiasProduccion + 7) - DiasEstablecidos
                    End If
                Else
                        DiasDiferencia = (DiasProduccion + 7) - DiasEstablecidos
                   End If
    
                'Dias de diferencia de FechaAnticipo a la entrega
                    
                DiasDifAnt = DiasAnticipo - DiasEstablecidos
    
                'Dias de diferencia de FechaTomaTalla a la entrega
                    
                DiasDifTallas = DiasTomaTalla - DiasEstablecidos
    
                XSQL = "Execute ActualizaCierreExpediente "
                XSQL = XSQL & "'" & LPedido & "',"
                XSQL = XSQL & "'" & Label6 & "',"
                XSQL = XSQL & "'" & Format(FechaRecibido, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "'" & Format(Label5, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "" & DiasProduccion & ","
                XSQL = XSQL & "" & DiasEstablecidos & ","
                XSQL = XSQL & "" & DiasDiferencia & ","
                XSQL = XSQL & "" & Label7 & ","
                    
                If "MD" = Mid(LPedido, 1, 2) Then
                    XSQL = XSQL & "0,"
                Else
                    XSQL = XSQL & "" & Label8 & ","
                End If
                    
                XSQL = XSQL & "'" & Format(Label17, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "'" & Format(Label18, "dd/mm/yyyy") & "',"
                XSQL = XSQL & "" & DiasAnticipo & ","
                XSQL = XSQL & "" & DiasTomaTalla & ","
                XSQL = XSQL & "" & DiasDifAnt & ","
                XSQL = XSQL & "" & DiasDifTallas & ","
                XSQL = XSQL & "'Cerrado',"
                XSQL = XSQL & "" & oUsuario.UsuarioId & ""
                    
                Set mi_comando = New ADODB.Command
                Set mi_comando = Nothing
                VerificaPrendasNuevas
                registro = 0
                Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
    
                If registro > 0 Then
                    Call TotalizaConsumos(LPedido)
                    MsgBox "Se ha cerrado el expediente del Pedido: " & LPedido & " satisfactoriamente", vbInformation, "Cierre de Expedientes"
                            
                Else
                    MsgBox "Hubo un problema al cerrar el expediente del Pedido: " & LPedido & ", por favor verifique con su administrador", vbCritical, "Cierre de Expediente"
                        
                End If
                
            Next
                
            Check1.value = 0
            Check2.value = 0
            Check3.value = 0
            Check1.Enabled = True
            Check2.Enabled = True
            Check3.Enabled = True
            LSTOrigen.Clear
            LSTDestino.Clear
            CmdCerrar.Enabled = False
            cmdAbrir.Enabled = False
            cmdConsulta.Enabled = True
                
        End If
    End If

    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cierre de expedientes"
    Err.Clear
End Sub

Private Sub CicloTPedXMod()
    Dim Consec As Integer, registro As Integer
    Dim modelo As String, tela As String
    
    'Ciclo adicional para calcular el total de prendas _
    sin los SPF(Stock Pendientes a Fabricar) y calcular _
    el consumo total de Tela y forro para el total de prendas
    
    'Consulta para traer el Consecutivo de cada prenda
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ConsecutivoPrenda '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
    
    Dim RegTot As Integer
    
    FProceso.Visible = True
    LbProceso.Caption = " Verificando las peticiones"
    LbCaso.Caption = "Espere por favor..."
    
    Set_Barra

    RegTot = mi_recordset.RecordCount
    
    i = 1
    While Not mi_recordset.EOF
        
        Dim PrendasN As Double, PrendasA As Double, suma As Integer
        
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
        
        If i <= RegTot Then
            DibujaBarra (i / RegTot)
        End If
                
        Consec = 0
        PrendasN = 0
        PrendasA = 0
        
        Consec = mi_recordset("Consec").value
        modelo = mi_recordset("Modelo").value
        tela = mi_recordset("CveTela").value
        
        'Consulta para traer el total de prendas Normales y Especiales por Consecutivo
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute TotalesPorConsecutivoPrenda '" & LPedido & "'," & Consec, mi_conexion, rst, False, False)
        
        If Not rst.EOF Then
            
            If IsNull(rst("TotalPren").value) Then
                PrendasN = 0
            Else
                PrendasN = rst("TotalPren").value
            End If
            
            If IsNull(rst("Totalesp").value) Then
                PrendasA = 0
            Else
                PrendasA = rst("TotalEsp").value
            End If
            
            suma = PrendasN + PrendasA
            
        End If
        
        rst.Close
        Set rst = Nothing
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarPrendas '" & modelo & "'", mi_conexion, rst, False, False)
        
        Set Label13.DataSource = rst
        Label13.DataField = "ConsTela"
        Set Label14.DataSource = rst
        Label14.DataField = "ConsForro"
        
        If IsNull(Label13) = True Or Label13 = "" Then
            Label13 = 0
        Else
            Label13 = Label13
        End If
        
        If IsNull(Label14) = True Or Label14 = "" Then
            Label14 = 0
        Else
            Label14 = Label14
        End If
        
        rst.Close
        Set rst = Nothing
        
        'Consulta que trae la linea de la tela
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarLineaTela '" & tela & "'", mi_conexion, rst, False, False)
        
        Set Label15.DataSource = rst
        Label15.DataField = "LinTela"
        Set Label16.DataSource = rst
        Label16.DataField = "Ancho"
        
        'Obtiene la linea de la tela,
        'y si es a cuadros le suma 10cm al consumo de la lista de materiales
        
        lineaCD = Right(Label15, 2)
        If lineaCD = "CD" Then
            consumt = Label13 + 0.1
            tott = consumt * suma
        Else
           consumt = Label13
           tott = consumt * suma
        End If
        
        'Obtiene el tipo de tela, de la linea, y si la tela es de poliéster y se trata de un pantalón,
        'le resta 40cm del forro
        
        consumf = Label14
        totf = consumf * suma
        
        Diferencia = 1.5 - Label16
        ConsumoDif = Diferencia * suma
        ConsumoTela = tott + ConsumoDif
        
        Set mi_comando = New Command
        
        XSQL = "Execute ActualizarPedXMod "
        XSQL = XSQL & "'" & LPedido & "',"
        XSQL = XSQL & "" & Consec & ","
        XSQL = XSQL & "" & ConsumoTela & ","
        XSQL = XSQL & "" & totf & ","
        XSQL = XSQL & "" & suma & ""
        
        registro = 0
        Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
        
        
        i = i + 1
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    FProceso.Visible = False
End Sub

Private Sub CicloMuestras()
    Dim Consec As Integer, registro As Integer
    Dim modelo As String, tela As String
    
    'Ciclo adicional para calcular el total de prendas _
    sin los SPF(Stock Pendientes a Fabricar) y calcular _
    el consumo total de Tela y forro para el total de prendas
    
    'Consulta para traer el Consecutivo de cada prenda
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ConsecutivoPrenda2 '" & LPedido & "'", mi_conexion, mi_recordset, False, False)
    
    Dim RegTot As Integer
    
    FProceso.Visible = True
    LbProceso.Caption = " Verificando las peticiones"
    LbCaso.Caption = "Espere por favor..."
    
    Set_Barra

    RegTot = mi_recordset.RecordCount
    
    i = 1
    While Not mi_recordset.EOF
        
        Dim PrendasN As Double, PrendasA As Double, suma As Integer
        
        'Barra de Estado del porcentaje que se va recorriendo de acuerdo al guardado
        
        If i <= RegTot Then
            DibujaBarra (i / RegTot)
        End If
                
        Consec = 0
        
        Consec = mi_recordset("Consec").value
        modelo = mi_recordset("Modelo").value
        tela = mi_recordset("CveTela").value
        suma = mi_recordset("PrendasTotales").value
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarPrendas2 '" & modelo & "'", mi_conexion, rst, False, False)
        
        Set Label13.DataSource = rst
        Label13.DataField = "ConsTela"
        Set Label14.DataSource = rst
        Label14.DataField = "ConsForro"
        
        If IsNull(Label13) = True Or Label13 = "" Then
            Label13 = 0
        Else
            Label13 = Label13
        End If
        
        If IsNull(Label14) = True Or Label14 = "" Then
            Label14 = 0
        Else
            Label14 = Label14
        End If
        
        rst.Close
        Set rst = Nothing
        
        'Consulta que trae la linea de la tela
        
        Set rst = New ADODB.Recordset
        Call usersesion.Consulta("Execute BuscarTelas '" & tela & "'", mi_conexion, rst, False, False)
        
        Set Label15.DataSource = rst
        Label15.DataField = "LinTela"
        Set Label16.DataSource = rst
        Label16.DataField = "Ancho"
        
        'Obtiene la linea de la tela,
        'y si es a cuadros le suma 10cm al consumo de la lista de materiales
        
        lineaCD = Right(Label15, 2)
        If lineaCD = "CD" Then
            consumt = Label13 + 0.1
            tott = consumt * suma
        Else
           consumt = Label13
           tott = consumt * suma
        End If
        
        'Obtiene el tipo de tela, de la linea, y si la tela es de poliéster y se trata de un pantalón,
        'le resta 40cm del forro
        
        consumf = Label14
        If modelo > 299 And modelo < 400 Then
            LineaP = Mid(Label15, 3, 1)
            If LineaP = "P" Then
                consumf = Label14 - 0.4
                totf = consumf * suma
            End If
        End If
        totf = consumf * suma
        
        Diferencia = 1.5 - Label16
        ConsumoDif = Diferencia * suma
        ConsumoTela = tott + ConsumoDif
        
        Set mi_comando = New Command
        
        XSQL = "Execute ActualizarPedXMod2 "
        'XSQL = XSQL & "'" & Text2.Text & "',"
        XSQL = XSQL & "'" & LPedido & "',"
        XSQL = XSQL & "" & Consec & ","
        XSQL = XSQL & "" & ConsumoTela & ","
        XSQL = XSQL & "" & totf & ","
        XSQL = XSQL & "" & suma & ""
        
        registro = 0
        Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
        
        i = i + 1
        mi_recordset.MoveNext
    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    FProceso.Visible = False
End Sub

Private Sub cmdAbrir_Click()
    Load frmAutorizacionGerente
    frmAutorizacionGerente.Show vbModal

    If oDatosAutorizacion.Autorizacion Then
    
        If LSTDestino.ListCount = 0 Then
            MsgBox "Selecciona algun Pedido de la lista", vbCritical, "Uniformes Altima"
            LSTDestino.SetFocus

            Exit Sub
        
        Else
            
            'Aqui se van a abrir los pedidos que ya estan cerrados
            If Check3.value = 1 Then
                
                For Contador = 0 To LSTDestino.ListCount - 1
                    LPedido = ""
                    LPedido = LSTDestino.List(Contador)
                    
                    If "MD" = Mid(LPedido, 1, 2) Then
                        Call usersesion.Consulta("Exec ConsultaEtiquetasImpresas " & "'" & LPedido & "'", mi_conexion, mi_recordset, Error, False)

                        If Not mi_recordset.EOF Then
                            MsgBox "El pedido " & LPedido & " NO se puede abrir por que ya estan generadas las etiquetas de Muestrario" & Chr(10) & Chr(10) & "                             Cancela las etiquetas para poder continuar"
                             Exit Sub
                        End If

                        '        mi_recordset = IIf((Not .EOF), True, False)
                        '    End With

                        mi_recordset.Close
                        Set mi_recordset = Nothing
                        
                        
                    End If
                
                    'Insertar los datos del cierre del expediente
                    
                    Dim registro As Integer

                    Set mi_comando = New ADODB.Command
                    
                    XSQL = "Execute ActualizaCierreExpediente2 "
                    XSQL = XSQL & "'" & LPedido & "',"
                    XSQL = XSQL & "" & oUsuario.UsuarioId & ""
                    
                    Set mi_comando = Nothing
                    registro = 0
                    Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)
                Next
                
                If registro > 0 Then
                    MsgBox "Ahora puede volver a modificar los datos del Expediente", vbInformation, "Acceso Autorizado"
                End If
                
                Check1.value = 0
                Check2.value = 0
                Check3.value = 0
                Check1.Enabled = True
                Check2.Enabled = True
                Check3.Enabled = True
                LSTOrigen.Clear
                LSTDestino.Clear
                CmdCerrar.Enabled = False
                cmdAbrir.Enabled = False
                cmdConsulta.Enabled = True
                
            End If
        End If
    End If

End Sub

Private Sub LSTDestino_DblClick()
    LSTOrigen.AddItem LSTDestino.List(LSTDestino.ListIndex)
    LSTDestino.RemoveItem LSTDestino.ListIndex
End Sub

Private Sub LSTOrigen_DblClick()
    If (Check1.value = 1 Or Check2.value = 1) And (Left(LSTOrigen.List(LSTOrigen.ListIndex), 2) <> "MD") And (Not CierreExp(LSTOrigen.List(LSTOrigen.ListIndex), mi_conexion, mi_recordset, Error)) Then
        'No permite seleccionar pedidos para poder cerrarlos si estos se encuentran abiertos en expedientes
        
        MsgBox "No es posible cerrar el expediente No. " & LSTOrigen.List(LSTOrigen.ListIndex) & Chr(10) & _
        "debido a que NO ha sido cerrado por el departamento de expedientes", Box_Exclamacion, "Cerrar Expediente"
    Else
        LSTDestino.AddItem LSTOrigen.List(LSTOrigen.ListIndex)
        LSTOrigen.RemoveItem LSTOrigen.ListIndex
    End If
    
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    KeyAscii = Asc(UCase(Chr(KeyAscii)))
    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If
End Sub


Private Sub DibujaBarra(ByVal Porcentaje As Double)
    'Procedimiento para ir dibujando el procedimiento de Porcentaje
    
    Dim strPorcentaje As String
    
    If Porcentaje < 0 Or Porcentaje > 100 Then
        Exit Sub
    End If
    
    strPorcentaje = Format(Porcentaje, "#0 %")
    lblBarra.Width = Porcentaje * lblfondo.Width
    DoEvents
    lblPercentUp.Caption = strPorcentaje
    DoEvents
    lblPercentDown.Caption = strPorcentaje
    DoEvents
End Sub

Private Sub Set_Barra()

    With lblPercentDown
        .Top = 0
        .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
        .ForeColor = lblBarra.BackColor
        .Height = lblfondo.Height
    End With
    
    With lblPercentUp
        .Top = lblPercentDown.Top
        .Left = lblPercentDown.Left
        .Height = lblPercentDown.Height
        .Width = lblPercentDown.Width
        .ForeColor = lblfondo.BackColor
    End With

    With lblBarra
        .Top = lblfondo.Top
        .Left = lblfondo.Left
        .Width = 0
        .Height = lblfondo.Height
        .ZOrder 0
    End With

    DibujaBarra 0
End Sub


Private Sub VerificaPrendasNuevas()

    Dim mensaje As Integer

    Call usersesion.Consulta("Execute ValidaPedidoNuevo '" & LPedido & "'", mi_conexion, mi_recordset, Error, False)
 
    If Not mi_recordset.EOF Then
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ObtenerFechaHoraServidor", mi_conexion, mi_recordset, False, False)

                If Not mi_recordset.EOF Then
                    vfecha = Format(mi_recordset.Fields("FechaHora"), "dd/mm/yyyy hh:mm:ss")
                Else
                    vfecha = Format("dd/mm/yyyy hh:mm:ss")
                End If
            
        Call usersesion.Consulta("Execute ValidaPedidoNuevo '" & LPedido & "'", mi_conexion, mi_recordset, Error, False)
        
        
        vAsunto = "Entrega URGENTE pendiente de Diseño a Producción " & LPedido
        vMensaje = "Para: Departamento de  Diseño" & Chr(10) & Chr(10) & _
        "El Pedido " & LPedido & " ya fue recibido por produccion y continua pendiente la entrega de todos o alguno de los siguientes materiales de Diseño del (los) modelo(s) ( " & (mi_recordset.Fields("MODELOS")) & " )" & Chr(10) & Chr(10) & _
        "  -- Muestra Física" & Chr(10) & Chr(10) & _
        "  -- Marcadores" & Chr(10) & Chr(10) & _
        "  -- Ficha Técnica" & Chr(10) & Chr(10) & _
        "Atte: Gerencia de Producción" & Chr(10) & Chr(10) & _
        "Fecha y hora de envío: " & vfecha
                                                   
    EnviarEmail "gcia.prod@uniformes-altima.com.mx", "Gerencia de producción", "diseno@uniformes-altima.com.mx; adangomez@uniformes-altima.com.mx; gcia.prod@uniformes-altima.com.mx; diseno2@uniformes-altima.com.mx", "", vAsunto, vMensaje, ""

                       
        ''MsgBox "Mensaje Enviado", Box_Informacion
    
    Else
    
        Exit Sub

    End If

End Sub
 

