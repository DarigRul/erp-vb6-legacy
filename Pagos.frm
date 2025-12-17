VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form Pagos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pagos"
   ClientHeight    =   5940
   ClientLeft      =   5040
   ClientTop       =   2430
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   5940
   ScaleWidth      =   8895
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency T5 
      Height          =   285
      Index           =   5
      Left            =   1320
      TabIndex        =   22
      Top             =   660
      Width           =   1395
      _Version        =   524288
      _ExtentX        =   2461
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      DecimalPlaces   =   "0"
      SuppressThousand=   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin PVCurrencyLib.PVCurrency T5 
      Height          =   285
      Index           =   4
      Left            =   1320
      TabIndex        =   18
      Top             =   1080
      Width           =   1395
      _Version        =   524288
      _ExtentX        =   2461
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      Value           =   0
      ValueMax        =   9999
      ChangeColor     =   -1  'True
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   255
      Left            =   4080
      TabIndex        =   19
      Top             =   240
      Width           =   1455
      _ExtentX        =   2566
      _ExtentY        =   450
      _Version        =   393216
      Format          =   173604865
      CurrentDate     =   40806
   End
   Begin VB.TextBox T1 
      Height          =   2235
      Index           =   2
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   12
      Top             =   2580
      Width           =   8655
   End
   Begin VB.Frame Frame2 
      Height          =   1755
      Left            =   3120
      TabIndex        =   7
      Top             =   660
      Width           =   5475
      Begin PVCurrencyLib.PVCurrency T5 
         Height          =   405
         Index           =   7
         Left            =   3540
         TabIndex        =   25
         Top             =   1200
         Width           =   1755
         _Version        =   524288
         _ExtentX        =   3096
         _ExtentY        =   714
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         Value           =   0
         ValueMax        =   9999
         ChangeColor     =   -1  'True
      End
      Begin PVCurrencyLib.PVCurrency T5 
         Height          =   285
         Index           =   6
         Left            =   1260
         TabIndex        =   23
         Top             =   1200
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         Value           =   0
         ValueMax        =   9999
         ChangeColor     =   -1  'True
      End
      Begin PVCurrencyLib.PVCurrency T5 
         Height          =   285
         Index           =   2
         Left            =   1260
         TabIndex        =   8
         Top             =   780
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         Value           =   0
         ValueMax        =   9999
         ChangeColor     =   -1  'True
      End
      Begin PVCurrencyLib.PVCurrency T5 
         Height          =   285
         Index           =   3
         Left            =   3960
         TabIndex        =   15
         Top             =   780
         Width           =   1335
         _Version        =   524288
         _ExtentX        =   2355
         _ExtentY        =   503
         _StockProps     =   253
         Text            =   "0.00"
         ForeColor       =   -2147483640
         BackColor       =   -2147483643
         Appearance      =   1
         Alignment       =   1
         EditMode        =   0
         FormatNegative  =   1
         Symbol          =   ""
         Value           =   0
         ValueMax        =   9999
         ChangeColor     =   -1  'True
      End
      Begin VB.TextBox T1 
         Alignment       =   2  'Center
         Height          =   285
         Index           =   4
         Left            =   3960
         MaxLength       =   15
         TabIndex        =   21
         Top             =   360
         Width           =   1335
      End
      Begin VB.TextBox T1 
         Alignment       =   2  'Center
         Height          =   285
         Index           =   3
         Left            =   1260
         MaxLength       =   15
         TabIndex        =   20
         Top             =   360
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "Pagos.frx":0000
         TabIndex        =   9
         Top             =   420
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   2760
         OleObjectBlob   =   "Pagos.frx":0076
         TabIndex        =   10
         Top             =   420
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "Pagos.frx":00E8
         TabIndex        =   11
         Top             =   840
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   2760
         OleObjectBlob   =   "Pagos.frx":0160
         TabIndex        =   16
         Top             =   840
         Width           =   1155
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   180
         OleObjectBlob   =   "Pagos.frx":01DA
         TabIndex        =   24
         Top             =   1260
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   2760
         OleObjectBlob   =   "Pagos.frx":024E
         TabIndex        =   26
         Top             =   1260
         Width           =   855
      End
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "Pagos.frx":02B6
      Left            =   6600
      List            =   "Pagos.frx":02B8
      TabIndex        =   1
      Top             =   240
      Width           =   2175
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1320
      MaxLength       =   15
      TabIndex        =   0
      Top             =   240
      Width           =   1395
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   4605
      MouseIcon       =   "Pagos.frx":02BA
      MousePointer    =   99  'Custom
      Picture         =   "Pagos.frx":05C4
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   5040
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   3435
      MouseIcon       =   "Pagos.frx":128E
      MousePointer    =   99  'Custom
      Picture         =   "Pagos.frx":1598
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5040
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   720
      OleObjectBlob   =   "Pagos.frx":2262
      Top             =   5100
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Monto a Pagar"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   17
      Top             =   1140
      Width           =   1050
   End
   Begin VB.Label Label4 
      BackStyle       =   0  'Transparent
      Caption         =   "Observaciones"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   14
      Top             =   2280
      Width           =   1200
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Pago"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   2880
      TabIndex        =   13
      Top             =   300
      Width           =   1200
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Factura"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   6
      Top             =   720
      Width           =   1200
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Impuesto"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   5700
      TabIndex        =   5
      Top             =   300
      Width           =   645
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Folio Pago"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   4
      Top             =   300
      Width           =   1170
   End
End
Attribute VB_Name = "Pagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : Pagos
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar un pago de la lista de pagos.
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

Dim xConta        As Integer

Dim XEmpresaId    As Integer

Dim vImpuestoId   As Integer

Dim vFacturaId    As Double

Dim SubTotalPago  As Double

Dim IVAPago       As Double

Dim PorcentajeIVA As Double

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Impuesto
        vImpuestoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
        T5_LostFocus 5
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T1_LostFocus(Index As Integer)

    With T1(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T1(Index).Text = Trim(T1(Index).Text)
End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s
            '            Select Case Index
            '                Case 1
            '                    If T5(4).Enabled Then
            '                        T5(4).SetFocus
            '                    End If
            '                Case 2
            '                    If T1(1).Enabled Then
            '                        T1(1).SetFocus
            '                    End If
            '            End Select
    End Select

End Sub

Private Sub T5_GotFocus(Index As Integer)

    With T5(Index)
        .SetSelection 0, Len(T5(Index).Text)
        '.SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T5_LostFocus(Index As Integer)

    With T5(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T5(Index).Text = Trim(T5(Index).Text)
    
    If oPago.Boton = "N" And Index = 5 Then
        vFacturaId = 0
      
        'Busca los datos de la factura (Factura Liga, No Pedido, Total Factura)
        'tambien calcula el saldo para la factura seleccionada
      
        T5(5).Text = IIf(IsNumeric(T5(5).Text), T5(5).Text, 0)

        If T5(5).Text = 0 Then

            Exit Sub

        End If
      
        T1(3).Text = ""
        T1(4).Text = ""
        T5(2).Text = 0
        T5(3).Text = 0
        T5(6).Text = 0
        T5(7).Text = 0
      
        Error = False
        Call usersesion.Consulta("Execute BuscarDatosFacturaPagos '" & T5(5).Text & "'", mi_conexion, mi_recordset, Error, False)
      
        If Not mi_recordset.EOF Then
            If UCase(mi_recordset.Fields("Status")) = "CANCELADO" Then
                MsgBox "La factura no puede ser utilizada debido a que esta CANCELADA", Box_Error, "Busqueda de información de facturación"
                T5(5).Text = ""

                If T5(5).Enabled Then
                    T5(5).SetFocus
                End If

            Else
                vFacturaId = mi_recordset.Fields("FacturaId")
                T1(3).Text = mi_recordset.Fields("NoFacturaLiga")
                T1(4).Text = mi_recordset.Fields("NoPedido")
                T5(2).Text = mi_recordset.Fields("TotalFac")
                T5(3).Text = mi_recordset.Fields("TotalNC")
                T5(6).Text = mi_recordset.Fields("TotalPagos")
                T5(7).Text = mi_recordset.Fields("SaldoFactura")
            End If
        End If

    ElseIf oPago.Boton = "N" And Index = 4 Then
        T5(4).Text = IIf(IsNumeric(T5(4).Text), T5(4).Text, 0)
      
        If T5(4).Text > T5(7).Text Then
            MsgBox "El monto a pagar es mayor al saldo de la factura.", Box_Exclamacion, "Verificaciòn de monto a pagar"

            Exit Sub

        End If
    End If

End Sub

Private Sub T5_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 4

                    If T1(2).Enabled Then
                        T1(2).SetFocus
                    End If

                Case 5

                    If T5(4).Enabled Then
                        T5(4).SetFocus
                    End If
                    
            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oPago.Boton

        Case "C" 'Consultar
            Consultar

        Case "CA" 'Cancelar
            Cancelar

        Case "N" 'Nuevo
            Nuevo
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me

    Error = False
    Call usersesion.conecta(mi_conexion, Error)

    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reajuste de Controles"
    Err.Clear
End Sub

Private Sub Form_Unload(Cancel As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Cierra la conexion con la base de datos y quita la referencia en la memoria

    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If

    Set Pagos = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub ValoresIniciales()
    vImpuestoId = 0
    vFacturaId = 0
    SubTotalPago = 0
    IVAPago = 0
    PorcentajeIVA = 0
  
    DTPicker1.value = Format(Now(), "dd/mm/yyyy")
  
    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T5.LBound To T5.UBound
        T5(xConta).Text = ""
    Next

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    If oPago.RegistroCancelado Then
        DTPicker1.Enabled = False
    Else
        DTPicker1.Enabled = IIf(oPago.Boton = "N", Activar, False)
    End If
  
    For xConta = Combo1.LBound To Combo1.UBound

        If oPago.RegistroCancelado Then
            Combo1(xConta).Enabled = False
        Else
            Combo1(xConta).Enabled = Activar
        End If

    Next

    Combo1(0).Enabled = IIf(oPago.Boton = "N", Activar, False)

    For xConta = T1.LBound To T1.UBound

        If oPago.RegistroCancelado Then
            T1(xConta).Enabled = False
        Else

            Select Case xConta

                Case 1, 3, 4
                    T1(xConta).Enabled = False

                Case Else
                    T1(xConta).Enabled = Activar
            End Select

        End If
    
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    'T1(2).Enabled = IIf(oPago.Boton = "N", Activar, False)
  
    For xConta = T5.LBound To T5.UBound

        If oPago.RegistroCancelado Then
            T5(xConta).Enabled = False
            Else:
            T5(xConta).Enabled = False
        End If
    
        T5(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T5(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    T5(4).Enabled = IIf(oPago.Boton = "N", Activar, False)
    T5(5).Enabled = IIf(oPago.Boton = "N", Activar, False)
    Boton(0).Enabled = IIf(oPago.RegistroCancelado, False, True)
End Sub

''**********************************************************************************************************************
''**********************************************************************************************************************
''**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Impuesto
        vImpuestoId = 0
        xQuery = "Execute ComboImpuestos"
    End If

    With Combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If pIndice = 0 Then
            .AddItem "Sin Definir"
            .ItemData(.NewIndex) = 0
        End If
        
        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

    End With

End Sub

Private Sub Nuevo()
    Controles1 True

    'Impuestos

    LlenaCombo1 0
    Combo1(0).Text = "Sin Definir"

    DTPicker1.value = Format(Now(), "dd/mm/yyyy")

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T5.LBound To T5.UBound
        T5(xConta).Text = 0
    Next

    If T5(5).Enabled Then
        T5(5).SetFocus
    End If

End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    '******************************************************************************************************
    'Calcula el subtotal e impuesto apartir del total a pagar
    
    Error = False
    Call usersesion.Consulta("Execute BuscarPorcentajeImpuesto " & vImpuestoId, mi_conexion, mi_recordset, Error, False)

    If Not mi_recordset.EOF Then
        PorcentajeIVA = mi_recordset.Fields("Porcentaje")
    Else
        PorcentajeIVA = 0
    End If
    
    If PorcentajeIVA = 0 Then
        SubTotalPago = T5(4).value
    Else
        SubTotalPago = T5(4).value / ((PorcentajeIVA / 100) + 1)
    End If
    
    IVAPago = T5(4).value - SubTotalPago
    
    '******************************************************************************************************
    
    If oPago.Boton = "N" Then
        xQuery = "Execute AgregarPago "
        xQuery = xQuery & "" & oPago.Empresa & ","
        xQuery = xQuery & "11,"
        xQuery = xQuery & "11,"
        xQuery = xQuery & "" & vFacturaId & ","
        xQuery = xQuery & "'" & Format(DTPicker1.value, "yyyymmdd") & "',"
        xQuery = xQuery & "" & SubTotalPago & ","
        xQuery = xQuery & "" & IVAPago & ","
        xQuery = xQuery & "" & Trim(T5(4).value) & ","
        xQuery = xQuery & "" & vImpuestoId & ","
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'Capturado',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "Se ha agregado el registro" & Chr(10) & Chr(10) & "El folio de pago asignado es el " & Trim(Str(registro)), Box_Informacion
        End If

    ElseIf oPago.Boton = "C" Then
        xQuery = "Execute ActualizarPago "
        xQuery = xQuery & "" & oPago.RegistroId & ","
        xQuery = xQuery & "" & oPago.Empresa & ","
        xQuery = xQuery & "'" & Format(DTPicker1.value, "yyyymmdd") & "',"
        xQuery = xQuery & "" & SubTotalPago & ","
        xQuery = xQuery & "" & IVAPago & ","
        xQuery = xQuery & "" & Trim(T5(4).value) & ","
        xQuery = xQuery & "" & vImpuestoId & ","
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "'Modificado',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            MsgBox "El registro se ha actualizado", Box_Informacion
        End If
    End If

    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    xMsjValidacion = ""

    'Valida la información del formulario

    T5(4).Text = IIf(IsNumeric(T5(4).Text), T5(4).Text, 0)
    T5(5).Text = IIf(IsNumeric(T5(5).Text), T5(5).Text, 0)

    If Len(Trim(T5(5).Text)) <= 0 Or vFacturaId = 0 Then
        xMsjValidacion = "Información Requerida para el pago: " & Chr(10) & Chr(10) & "Factura"

        If T5(5).Enabled Then
            T5_GotFocus 5
            T5(5).SetFocus
        End If

    ElseIf Len(Trim(T5(4).Text)) <= 0 Or T5(4).Text = 0 Then
        xMsjValidacion = "Información Requerida para el pago: " & Chr(10) & Chr(10) & "Monto a pagar"

        If T5(4).Enabled Then
            T5_GotFocus 4
            T5(4).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(0).Text)) <= 0) Or (LCase(Trim(Combo1(0).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida para el pago: " & Chr(10) & Chr(10) & "Impuesto"
        Combo1(0).SetFocus

    End If

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Controles1 True
    LlenaCombo1 0 'Impuestos

    Error = False
    Call usersesion.Consulta("Execute BuscarPago " & oPago.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            Combo1(0).Text = .Fields("DescripcionImpuesto")
            vImpuestoId = .Fields("Impuesto1Id")
            DTPicker1.value = Format(.Fields("FechaPago"), "dd/mm/yyyy")
            T1(1).Text = .Fields("PagoId")
            T5(5).Text = .Fields("FolioFactura")
            T1(2).Text = .Fields("ObservacionesPago")
            T1(3).Text = IIf(.Fields("NoFacturaLiga") = 0, "", .Fields("NoFacturaLiga"))
            T1(4).Text = .Fields("NoPedido")
            T5(4).Text = .Fields("TotalPago")
            T5(2).Text = .Fields("TotalFActura")
            T5(3).Text = mi_recordset.Fields("TotalNC")
            T5(6).Text = mi_recordset.Fields("TotalPagos")
            T5(7).Text = .Fields("SaldoFactura")
        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Cancelar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False

    If MsgBox("¿ Esta seguro(a) de cancelar el pago ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If

    xQuery = "Execute CancelarPago " & oPago.RegistroId & "," & oUsuario.UsuarioId & ""

    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

    If registro > 0 Then
        MsgBox "Se ha cancelado el pago", Box_Informacion
    End If
    
    Unload Me

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cancelando Información"
    Err.Clear
End Sub
