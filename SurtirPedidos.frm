VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form SurtirPedidos 
   ClientHeight    =   5145
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7425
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
   ScaleHeight     =   5145
   ScaleWidth      =   7425
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdCmdTotalizaTodo 
      Caption         =   "Totaliza Todo"
      Height          =   570
      Left            =   5790
      TabIndex        =   12
      Top             =   90
      Visible         =   0   'False
      Width           =   990
   End
   Begin VB.CommandButton cmdSalir 
      Caption         =   "Salir"
      Height          =   360
      Left            =   5820
      TabIndex        =   11
      Top             =   4140
      Width           =   990
   End
   Begin VB.CommandButton cmdSurtir 
      Caption         =   "Surtir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   780
      Left            =   4530
      TabIndex        =   10
      Top             =   3930
      Width           =   990
   End
   Begin VB.TextBox txtConsumido 
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4830
      Locked          =   -1  'True
      TabIndex        =   9
      Text            =   "0.00"
      Top             =   3180
      Width           =   1395
   End
   Begin VB.Frame Frame4 
      Caption         =   "Metraje Consumido"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3990
      TabIndex        =   7
      Top             =   2820
      Width           =   3135
   End
   Begin VB.Frame Frame3 
      Caption         =   "Metraje Disponible"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3990
      TabIndex        =   4
      Top             =   1860
      Width           =   3135
      Begin PVCurrencyLib.PVCurrency txtDisponible 
         Height          =   345
         Left            =   840
         TabIndex        =   5
         Top             =   360
         Width           =   1425
         _Version        =   524288
         _ExtentX        =   2514
         _ExtentY        =   609
         _StockProps     =   253
         Text            =   "0.00"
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
         Symbol          =   ""
         SuppressThousand=   -1  'True
         Value           =   0
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Lista de Pedidos / Consumo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   4035
      Left            =   330
      TabIndex        =   3
      Top             =   900
      Width           =   3435
      Begin VB.ListBox lstPedidos 
         Height          =   3435
         ItemData        =   "SurtirPedidos.frx":0000
         Left            =   180
         List            =   "SurtirPedidos.frx":0002
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   420
         Width           =   3075
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Clave (Tela ó Forro)"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   11.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3990
      TabIndex        =   1
      Top             =   900
      Width           =   3135
      Begin VB.CommandButton cmdBuscar 
         Caption         =   "Buscar"
         Height          =   360
         Left            =   1860
         TabIndex        =   8
         Top             =   360
         Width           =   990
      End
      Begin VB.TextBox txtClave 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   180
         TabIndex        =   2
         Top             =   360
         Width           =   1425
      End
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   60
      Top             =   600
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   7425
      DesignHeight    =   5145
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   60
      OleObjectBlob   =   "SurtirPedidos.frx":0004
      Top             =   60
   End
   Begin VB.Label lblTitulo 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Surtir Pedidos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   18
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   435
      Left            =   2550
      TabIndex        =   0
      Top             =   180
      Width           =   2325
   End
End
Attribute VB_Name = "SurtirPedidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim vsQuery      As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Private Sub cmdBuscar_Click()
    Call LlenaPedidos
End Sub

Private Sub cmdCmdTotalizaTodo_Click()
    vsQuery = "Exec ListadoPedidos"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    Do While Not mi_recordset.EOF
    
        Call TotalizaConsumos(Trim$(mi_recordset.Fields("NoPedido")))
    
        mi_recordset.MoveNext
    Loop
  
End Sub

Private Sub cmdSalir_Click()
    Unload Me
End Sub

Private Sub cmdSurtir_Click()

    Dim vnCont      As Integer

    Dim vbSeleccion As Boolean

    Dim vnSurtidoId As Integer
  
    If txtDisponible.value < Val(txtConsumido.Text) Then
        MsgBox "No se puede surtir la cantidad seleccionada de la lista.", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    End If
  
    vbSeleccion = False
  
    For vnCont = 0 To LstPedidos.ListCount - 1

        If LstPedidos.Selected(vnCont) Then
            vbSeleccion = True
        End If

    Next
    
    If Not vbSeleccion Then
        MsgBox "Selecciona elementos de la lista para poder surtir", Box_Exclamacion, "Uniformes Altima"

        Exit Sub

    Else
  
        If MsgBox("¿Seguro de surtir el material?", vbYesNo + vbQuestion, "Uniformes Altima") = vbNo Then

            Exit Sub

        End If
  
        vsQuery = "Exec AgregarSurtido " & oUsuario.UsuarioId
        Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
      
        vnSurtidoId = registro
      
        For vnCont = 0 To LstPedidos.ListCount - 1

            If LstPedidos.Selected(vnCont) Then
                vsQuery = "Exec ActualizarConsumoXPedido "
                vsQuery = vsQuery & LstPedidos.ItemData(vnCont) & ", "
                vsQuery = vsQuery & vnSurtidoId & ", "
                vsQuery = vsQuery & "'S'"
        
                Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
        
            End If

        Next
    
        MsgBox "Se grabó el surtido: " & vnSurtidoId, Box_Informacion, "Uniformes Altima"
    
        Call ImprimirDocumento(Me, 28, vnSurtidoId)
    
        vsQuery = "Exec ActualizarSurtidoImpreso " & vnSurtidoId & ", 'S'"
    
        Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
    
    End If
  
    txtClave.Text = ""
    LstPedidos.Clear
    txtDisponible.value = 0
    txtConsumido.Text = "0.00"
  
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

Private Sub LlenaPedidos()

    Dim vnArticuloId As Integer
  
    vsQuery = "Exec BuscarClaveArticulo '" & Trim$(txtClave.Text) & "'"
  
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    LstPedidos.Clear
  
    If mi_recordset.EOF And mi_recordset.BOF Then
        MsgBox "La clave no existe.", Box_Exclamacion, "Uniformes Altima"
        LstPedidos.Enabled = False
    Else
        vnArticuloId = mi_recordset.Fields("ArticuloId")
        mi_recordset.Close
        Set mi_recordset = Nothing

        vsQuery = "Exec ListaConsumosArticulo " & vnArticuloId
        Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
    
        If mi_recordset.EOF And mi_recordset.BOF Then
            MsgBox "No hay consumo pendiente para el artículo: " & Trim$(txtClave.Text), Box_Exclamacion, "Uniformes Altima"
            LstPedidos.Enabled = False
        Else
    
            Do While Not mi_recordset.EOF
                LstPedidos.AddItem (mi_recordset.Fields("Texto"))
                LstPedidos.ItemData(LstPedidos.NewIndex) = mi_recordset.Fields("ConsumoXPedidoId")
        
                mi_recordset.MoveNext
            Loop

            LstPedidos.Enabled = True
        End If

        mi_recordset.Close
        Set mi_recordset = Nothing
    End If
  
End Sub

Private Sub lstPedidos_Click()
    Call CalcularConsumos
End Sub

Private Sub txtClave_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        Call LlenaPedidos
    Else
        LstPedidos.Clear
        txtDisponible.value = 0
        txtConsumido.Text = "0.00"
    End If

End Sub

Private Sub CalcularConsumos()

    Dim vnCont       As Integer

    Dim vnPosInicial As Integer

    Dim vnPosFinal   As Integer

    Dim vnConsumido  As Double
  
    vnConsumido = 0
  
    For vnCont = 0 To LstPedidos.ListCount - 1

        If LstPedidos.Selected(vnCont) Then
            vnPosInicial = InStr(1, LstPedidos.List(vnCont), " / ") + 3
            vnPosFinal = InStr(1, LstPedidos.List(vnCont), " m")
            vnConsumido = vnConsumido + Val(Trim$(Mid$(LstPedidos.List(vnCont), vnPosInicial, vnPosFinal - vnPosInicial)))
            'MsgBox Trim$(Mid$(lstPedidos.List(vnCont), vnPosInicial, vnPosFinal)) & " Valor: " & vnConsumido
        End If

    Next vnCont
  
    txtConsumido.Text = vnConsumido
  
    If vnConsumido > txtDisponible.value Then
        '    MsgBox "La cantidad seleccionada supera el metraje disponible.", Box_Exclamacion, "Uniformes Altima"
        txtConsumido.ForeColor = vbRed
    Else
        txtConsumido.ForeColor = vbBlack
    End If

End Sub

Private Sub txtDisponible_KeyUp(KeyCode As Integer, Shift As Integer)
    Call CalcularConsumos
End Sub
