VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form PedidosEntregadosTD 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Muestras Entregadas Totalmente"
   ClientHeight    =   5700
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8280
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5700
   ScaleWidth      =   8280
   StartUpPosition =   2  'CenterScreen
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   5460
      TabIndex        =   6
      Top             =   600
      Width           =   2400
   End
   Begin MSComCtl2.MonthView FechaEntrega 
      Height          =   2370
      Left            =   5400
      TabIndex        =   5
      Top             =   1740
      Width           =   2595
      _ExtentX        =   4577
      _ExtentY        =   4180
      _Version        =   393216
      ForeColor       =   -2147483630
      BackColor       =   -2147483633
      Appearance      =   1
      StartOfWeek     =   174391297
      TitleBackColor  =   65280
      TrailingForeColor=   8421504
      CurrentDate     =   40795
   End
   Begin VB.Frame Frame2 
      Caption         =   " Pedidos Sin Entregar Totalmente "
      Height          =   5295
      Left            =   180
      TabIndex        =   2
      Top             =   240
      Width           =   4875
      Begin VB.ListBox LstPedidos 
         Columns         =   3
         Height          =   4785
         Left            =   180
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   360
         Width           =   4545
      End
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   7095
      MouseIcon       =   "PedidosEntregadosTD.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "PedidosEntregadosTD.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   4740
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Entregado(s)"
      Height          =   735
      Index           =   0
      Left            =   5505
      MouseIcon       =   "PedidosEntregadosTD.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "PedidosEntregadosTD.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   4740
      Width           =   1215
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   6240
      Top             =   4260
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   8280
      DesignHeight    =   5700
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   6840
      OleObjectBlob   =   "PedidosEntregadosTD.frx":1FA8
      Top             =   4260
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Filtrar por No. Pedido"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   300
      Left            =   5520
      TabIndex        =   7
      Top             =   360
      Width           =   2295
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha de Entrega Real"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   255
      Left            =   5400
      TabIndex        =   4
      Top             =   1380
      Width           =   2580
   End
End
Attribute VB_Name = "PedidosEntregadosTD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : PedidosEntregadosT
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 09/09/2011
' Fechas Actualización :
' Proposito ---------- :
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            :
'     Vistas            :
'     Stored Procedures : EntregarPedidoTotalmente, PedidosCerradosNoEntregadosTotalmente
'
'**************************************************************************************************************************

Option Explicit

Dim usersesion   As New Procesos

Dim mi_conexion  As ADODB.Connection

Dim mi_recordset As ADODB.Recordset

Dim Query        As String

Dim mi_comando   As Command

Dim Error        As Boolean

Dim registro     As Integer

Dim xConta       As Integer

Dim vsFecha      As String

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub T1_Change(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    If Len(T1(0).Text) > 0 Then
        ArmarListaPedidos Trim(T1(0).Text)
    Else
        T1(0).Text = ""
        ArmarListaPedidos "Todos"
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Filtrado de registros"
    Err.Clear
    T1(0).Text = ""
    ArmarListaPedidos "Todos"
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
        .Text = Trim(.Text)
    End With

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'Enter

            Select Case Index

                Case 0 To 3
                    T1(Index + 1).SetFocus

                Case 4

                    If (T1(0).Enabled) Then
                        T1(0).SetFocus
                    End If

            End Select

        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case 0 To 38, 40 To 255 'admite los demas caracteres
            KeyAscii = Asc(Chr(KeyAscii))

        Case Else
            KeyAscii = 0
    End Select

End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    ArmarListaPedidos "Todos"
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Reajusta Me 'Vuelve a reajustar cada control de acuerdo a las propiedades de la pantalla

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
  
    Set PedidosEntregadosT = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    FechaEntrega.value = Now()
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Sub ArmarListaPedidos(pFiltro As String)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Error = False
    Call usersesion.Consulta("Execute PedidosCerradosNoEntregadosTotalmenteD '" & pFiltro & "'", mi_conexion, mi_recordset, Error, False)
    
    Boton(0).Enabled = IIf(Not mi_recordset.EOF, True, False)
    LstPedidos.Enabled = IIf(Not mi_recordset.EOF, True, False)
    FechaEntrega.Enabled = IIf(Not mi_recordset.EOF, True, False)
    
    LstPedidos.Clear
    
    Do While Not mi_recordset.EOF
        LstPedidos.AddItem mi_recordset("NoPedido").value
        LstPedidos.ItemData(LstPedidos.NewIndex) = mi_recordset.Fields("PedidoId")
        
        mi_recordset.MoveNext
    Loop

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Armando lista de pedidos"
    Err.Clear
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vnCont As Integer
    
    'Guarda la fecha para los pedidos entregados en la tabla TPedidos

    vnCont = 0
    
    For xConta = 0 To LstPedidos.ListCount - 1

        If LstPedidos.Selected(xConta) Then
            If LstPedidos.ItemData(xConta) <> 0 Then
                xQuery = "Execute EntregarPedidoTotalmente "
                xQuery = xQuery & "" & LstPedidos.ItemData(xConta) & ","
                xQuery = xQuery & "'" & Format(FechaEntrega.value, "yyyymmdd") & "',"
                xQuery = xQuery & "" & oUsuario.UsuarioId & ""

                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                
                If registro > 0 Then vnCont = vnCont + 1
            End If
        End If

    Next
    
    MsgBox "Se marcaron " & vnCont & " pedidos con Entrega Total", Box_Informacion, "Pedidos Entregados"
    
    T1(0).Text = ""
    ArmarListaPedidos "Todos"
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Pedidos Entregados"
    Err.Clear
End Sub

