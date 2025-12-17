VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form AbrirCerrarExp 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Abrir/Cerrar Expedientes"
   ClientHeight    =   7920
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   4590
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
   ScaleHeight     =   7920
   ScaleWidth      =   4590
   StartUpPosition =   2  'CenterScreen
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
      Left            =   728
      TabIndex        =   33
      Top             =   3600
      Visible         =   0   'False
      Width           =   3135
      Begin VB.PictureBox lblBarra 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H00C00000&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "AbrirCerrarExp.frx":0000
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   36
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentUp 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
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
            TabIndex        =   37
            Top             =   0
            Width           =   735
         End
      End
      Begin VB.PictureBox lblfondo 
         Appearance      =   0  'Flat
         AutoSize        =   -1  'True
         BackColor       =   &H80000005&
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   210
         Left            =   240
         Picture         =   "AbrirCerrarExp.frx":1D92
         ScaleHeight     =   210
         ScaleWidth      =   2670
         TabIndex        =   34
         TabStop         =   0   'False
         Top             =   1320
         Width           =   2670
         Begin VB.Label lblPercentDown 
            Alignment       =   2  'Center
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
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
            TabIndex        =   35
            Top             =   0
            Width           =   735
         End
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
         Height          =   615
         Left            =   240
         OleObjectBlob   =   "AbrirCerrarExp.frx":3B24
         TabIndex        =   38
         Top             =   360
         Width           =   2655
      End
      Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "AbrirCerrarExp.frx":3B90
         TabIndex        =   39
         Top             =   1080
         Width           =   2775
      End
   End
   Begin VB.PictureBox Picture1 
      Height          =   615
      Left            =   1980
      Picture         =   "AbrirCerrarExp.frx":3BF6
      ScaleHeight     =   555
      ScaleWidth      =   555
      TabIndex        =   10
      TabStop         =   0   'False
      Top             =   4200
      Width           =   615
   End
   Begin VB.ListBox LSTDestino 
      Height          =   4155
      Left            =   2715
      Sorted          =   -1  'True
      TabIndex        =   9
      Top             =   2400
      Width           =   1455
   End
   Begin VB.ListBox LSTOrigen 
      Height          =   4155
      Left            =   428
      Sorted          =   -1  'True
      TabIndex        =   8
      Top             =   2400
      Width           =   1455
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
      Left            =   795
      Picture         =   "AbrirCerrarExp.frx":4038
      Style           =   1  'Graphical
      TabIndex        =   7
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
      TabIndex        =   6
      Top             =   960
      Visible         =   0   'False
      Width           =   1575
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
      Left            =   1860
      Picture         =   "AbrirCerrarExp.frx":443F
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   6840
      Width           =   855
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
      Left            =   1635
      Picture         =   "AbrirCerrarExp.frx":47A0
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   5820
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.CheckBox Check1 
      Caption         =   "Sin Cerrar"
      Height          =   255
      Left            =   420
      TabIndex        =   3
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Re-Abiertos"
      Height          =   255
      Left            =   1620
      TabIndex        =   2
      Top             =   1800
      Width           =   1335
   End
   Begin VB.CheckBox Check3 
      Caption         =   "Cerrados"
      Height          =   255
      Left            =   2940
      TabIndex        =   1
      Top             =   1800
      Width           =   1215
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      Height          =   855
      Left            =   2940
      MouseIcon       =   "AbrirCerrarExp.frx":4AAA
      MousePointer    =   99  'Custom
      Picture         =   "AbrirCerrarExp.frx":4DB4
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Salir de la Ventana"
      Top             =   6840
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "AbrirCerrarExp.frx":50BE
      Top             =   0
   End
   Begin VB.Image Image1 
      Height          =   375
      Left            =   240
      Picture         =   "AbrirCerrarExp.frx":52F2
      Stretch         =   -1  'True
      Top             =   840
      Visible         =   0   'False
      Width           =   375
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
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
      TabIndex        =   32
      Top             =   960
      Visible         =   0   'False
      Width           =   1695
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label3"
      Height          =   255
      Left            =   4080
      TabIndex        =   31
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label4"
      Height          =   255
      Left            =   4080
      TabIndex        =   30
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label5"
      Height          =   255
      Left            =   4080
      TabIndex        =   29
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label6"
      Height          =   255
      Left            =   4080
      TabIndex        =   28
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label8"
      Height          =   255
      Left            =   4080
      TabIndex        =   27
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label7"
      Height          =   255
      Left            =   4080
      TabIndex        =   26
      Top             =   3480
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label9"
      Height          =   255
      Left            =   4080
      TabIndex        =   25
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label10 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label10"
      Height          =   255
      Left            =   4080
      TabIndex        =   24
      Top             =   3480
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label11 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label11"
      Height          =   255
      Left            =   4080
      TabIndex        =   23
      Top             =   5880
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label12 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label12"
      Height          =   255
      Left            =   4080
      TabIndex        =   22
      Top             =   5640
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label13 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      Height          =   255
      Left            =   4200
      TabIndex        =   21
      Top             =   5400
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Label Label14 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label14"
      Height          =   255
      Left            =   4080
      TabIndex        =   20
      Top             =   5400
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label15 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label15"
      Height          =   255
      Left            =   4080
      TabIndex        =   19
      Top             =   5160
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label16 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label16"
      Height          =   255
      Left            =   4080
      TabIndex        =   18
      Top             =   4920
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label17 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label17"
      Height          =   255
      Left            =   4080
      TabIndex        =   17
      Top             =   3720
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label18 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label18"
      Height          =   255
      Left            =   4080
      TabIndex        =   16
      Top             =   3960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label19 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label19"
      Height          =   255
      Left            =   4080
      TabIndex        =   15
      Top             =   4440
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label20 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label20"
      Height          =   255
      Left            =   4080
      TabIndex        =   14
      Top             =   4680
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label21 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label21"
      Height          =   255
      Left            =   4080
      TabIndex        =   13
      Top             =   4200
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label24 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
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
      TabIndex        =   12
      Top             =   1440
      Width           =   4335
   End
   Begin VB.Label LPedido 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Height          =   375
      Left            =   4080
      TabIndex        =   11
      Top             =   3120
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Image Image2 
      Height          =   615
      Left            =   1365
      Picture         =   "AbrirCerrarExp.frx":6245
      Stretch         =   -1  'True
      Top             =   120
      Width           =   1860
   End
End
Attribute VB_Name = "AbrirCerrarExp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim mi_conexion      As ADODB.Connection

Dim mi_recordset     As ADODB.Recordset

Dim mi_comando       As Command

Dim rst              As ADODB.Recordset

Dim Error            As Boolean

Dim FechaRecibido    As Date, FechaTomaTalla As Date

Dim FechaEntrega     As Date, FechaAnticipo As Date

Dim DiasProduccion   As Integer, DiasAnticipo As Integer, DiasTomaTalla As Integer

Dim DiasEstablecidos As Integer, Contador As Integer

Dim DiasDiferencia   As Integer, DiasDifAnt As Integer, DiasDifTallas As Integer

Dim lineaCD, LineaP As String

Dim consumt        As Double

Dim consumf        As Double

Dim i              As Integer

Dim tott           As Double

Dim totf           As Double

Dim Diferencia     As Double

Dim ConsumoDif     As Double

Dim ConsumoTela    As Double

Dim ConsumoForro   As Double

Dim ConsumoXPrenda As Double

Private Sub Check1_Click()

    If Check1.value = 1 Then
        
        Check2.value = 0
        Check3.value = 0
        Check2.Enabled = False
        Check3.Enabled = False
        cmdCerrar.Enabled = True
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = False
            
        'Consulta para obtener los pedidos sin cerrar
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute PedidosSinCerrarExp", mi_conexion, mi_recordset, False, False)
        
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
        cmdCerrar.Enabled = False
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
        cmdCerrar.Enabled = True
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = False
        
        'Consulta para obtener los pedidos re-abiertos
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute PedidosReAbiertosExp", mi_conexion, mi_recordset, False, False)
        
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
        cmdCerrar.Enabled = False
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
        cmdCerrar.Enabled = False
        cmdAbrir.Enabled = True
        cmdConsulta.Enabled = False
        
        'Consulta para obtener los pedidos cerrados
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute PedidosCerradosExp", mi_conexion, mi_recordset, False, False)
        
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
        cmdCerrar.Enabled = False
        cmdAbrir.Enabled = False
        cmdConsulta.Enabled = True
    End If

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
    
    cmdCerrar.Enabled = False
    cmdAbrir.Enabled = False
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Unload AbrirCerrarExp
    Set AbrirCerrarExp = Nothing
    
    Set oDatosAutorizacion = Nothing 'Quita el objeto de la memoria
End Sub

Private Sub LSTDestino_DblClick()
    LSTOrigen.AddItem LSTDestino.List(LSTDestino.ListIndex)
    LSTDestino.RemoveItem LSTDestino.ListIndex
End Sub

Private Sub LSTOrigen_DblClick()
    'No permite seleccionar pedidos para poder abrirlos si estos se encuentran cerrados por produccion
    
    If Check3.value = 1 And CierreProd(LSTOrigen.List(LSTOrigen.ListIndex), mi_conexion, mi_recordset, Error) Then
        MsgBox "No es posible abrir el expediente No. " & LSTOrigen.List(LSTOrigen.ListIndex) & Chr(10) & "debido a que ha sido cerrado por el departamento de producción.", Box_Exclamacion, "Abrir Expediente"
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

'**********************************************************************************************************
'**********************************************************************************************************
'**********************************************************************************************************
'**********************************************************************************************************
'**********************************************************************************************************

Private Sub cmdCerrar_Click()

    Dim registro As Integer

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
        'Pedidos que no han sido cerrados

        If Check1.value = 1 Then

            For Contador = 0 To LSTDestino.ListCount - 1
                LPedido = ""
                LPedido = LSTDestino.List(Contador)

                Set mi_comando = New ADODB.Command
                      
                XSQL = "Execute AgregarPedidoSinCerrarExp "
                XSQL = XSQL & "'" & LPedido & "',"
                XSQL = XSQL & "" & oUsuario.UsuarioId & ""
                    
                registro = 0
                Call usersesion.InsertarDatos(XSQL, mi_conexion, mi_comando, registro, False)

                Set mi_comando = Nothing

                If registro > 0 Then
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
            cmdCerrar.Enabled = False
            cmdAbrir.Enabled = False
            cmdConsulta.Enabled = True

            'Cerrar pedidos que han sido Re-Abiertos

        ElseIf Check2.value = 1 Then

            For Contador = 0 To LSTDestino.ListCount - 1
                LPedido = ""
                LPedido = LSTDestino.List(Contador)

                Set mi_comando = New ADODB.Command

                XSQL = "Execute ActualizaPedidoReAbiertoExp "
                XSQL = XSQL & "'" & LPedido & "',"
                XSQL = XSQL & "" & oUsuario.UsuarioId & ""
                    
                registro = 0
                Call usersesion.ActualizarDatos(XSQL, mi_conexion, mi_comando, registro, False)

                If registro > 0 Then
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
            cmdCerrar.Enabled = False
            cmdAbrir.Enabled = False
            cmdConsulta.Enabled = True
        End If
    End If

End Sub

Private Sub cmdAbrir_Click()

    If LSTDestino.ListCount = 0 Then
        MsgBox "Selecciona algun Pedido de la lista", vbCritical, "Uniformes Altima"
        LSTDestino.SetFocus

        Exit Sub

    Else
        'Pedidos que ya han sido cerrados
    
        If Check3.value = 1 Then

            For Contador = 0 To LSTDestino.ListCount - 1
                LPedido = ""
                LPedido = LSTDestino.List(Contador)
                
                'Insertar los datos del cierre del expediente

                Dim registro As Integer

                Set mi_comando = New ADODB.Command

                XSQL = "Execute ActualizaReAbrirPedidoCerradoExp "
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
            cmdCerrar.Enabled = False
            cmdAbrir.Enabled = False
            cmdConsulta.Enabled = True

        End If
    End If

End Sub

