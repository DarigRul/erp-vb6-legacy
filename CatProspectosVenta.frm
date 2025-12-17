VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatProspectosVenta 
   ClientHeight    =   3900
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   5880
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   3900
   ScaleWidth      =   5880
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency txtMonto 
      Height          =   315
      Left            =   2070
      TabIndex        =   6
      Top             =   1290
      Width           =   1695
      _Version        =   524288
      _ExtentX        =   2990
      _ExtentY        =   556
      _StockProps     =   253
      Text            =   "$0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   1
      Value           =   0
   End
   Begin VB.ComboBox cmbEstatusSeguimiento 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   12
      Top             =   1650
      Width           =   3675
   End
   Begin VB.ComboBox cmbAnio 
      Height          =   315
      Left            =   2010
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   2370
      Width           =   1755
   End
   Begin VB.ComboBox cmbMes 
      Height          =   315
      Left            =   2040
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   2010
      Width           =   1725
   End
   Begin VB.ComboBox cmbClientes 
      Height          =   315
      Left            =   2070
      Style           =   2  'Dropdown List
      TabIndex        =   4
      Top             =   930
      Width           =   3675
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Index           =   0
      Left            =   1860
      MouseIcon       =   "CatProspectosVenta.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CatProspectosVenta.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   2940
      Width           =   855
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Index           =   1
      Left            =   3015
      MouseIcon       =   "CatProspectosVenta.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CatProspectosVenta.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   2940
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   240
      Top             =   2490
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5880
      DesignHeight    =   3900
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   60
      OleObjectBlob   =   "CatProspectosVenta.frx":1FA8
      Top             =   600
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus Seguimiento:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   120
      TabIndex        =   11
      Top             =   1710
      Width           =   1875
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Año:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   1530
      TabIndex        =   9
      Top             =   2430
      Width           =   405
   End
   Begin VB.Label lblMes 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mes:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   1530
      TabIndex        =   7
      Top             =   2070
      Width           =   495
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Monto Aprox.:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   270
      Left            =   780
      TabIndex        =   5
      Top             =   1350
      Width           =   1305
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   240
      Left            =   1320
      TabIndex        =   3
      Top             =   960
      Width           =   690
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Prospecto de Venta"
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
      Left            =   390
      TabIndex        =   0
      Top             =   180
      Width           =   5175
   End
End
Attribute VB_Name = "CatProspectosVenta"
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

Private Sub cmdGuardar_Click(Index As Integer)

    Dim vsQuery As String

    Dim vsMes   As String
  
    vsMes = cmbMes.ListIndex + 1
  
    If Len(vsMes) < 2 Then
        vsMes = "0" & vsMes
    End If
  
    If txtMonto.value <= 0 Then
        MsgBox "Escribe una cantidad válida mayor que cero", vbOKOnly + vbExclamation
        txtMonto.SetFocus
        
        Exit Sub

    End If
  
    vsQuery = ""
  
    If oDatosCatalogo.Boton = "C" Then
        vsQuery = vsQuery & "Exec ActualizarProspectoVenta "
        vsQuery = vsQuery & LstCatProspectosVenta.Adodc(0).Recordset.Fields("ProspectoVentaID") & ", "
        vsQuery = vsQuery & LstCatProspectosVenta.Adodc(0).Recordset.Fields("AgenteID") & ", "
        vsQuery = vsQuery & cmbClientes.ItemData(cmbClientes.ListIndex) & ", "
        vsQuery = vsQuery & txtMonto.value & ", "
        vsQuery = vsQuery & cmbEstatusSeguimiento.ItemData(cmbEstatusSeguimiento.ListIndex) & ", "
        vsQuery = vsQuery & "'" & Trim$(cmbAnio.Text) & vsMes & "01', "
        vsQuery = vsQuery & "'" & oUsuario.Usuario & "', "
        vsQuery = vsQuery & "'" & LstCatProspectosVenta.vsFechaOriginal & "'"
    
        Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
    
        MsgBox "Registro actualizado exitosamente", vbOKOnly + vbInformation
    
    Else
        vsQuery = vsQuery & "Exec AgregarProspectoVenta "
        vsQuery = vsQuery & LstCatProspectosVenta.vnAgenteID & ", "
        vsQuery = vsQuery & cmbClientes.ItemData(cmbClientes.ListIndex) & ", "
        vsQuery = vsQuery & txtMonto.value & ", "
        vsQuery = vsQuery & cmbEstatusSeguimiento.ItemData(cmbEstatusSeguimiento.ListIndex) & ", "
        vsQuery = vsQuery & "'" & Trim$(cmbAnio.Text) & vsMes & "01', "
        vsQuery = vsQuery & "'" & oUsuario.Usuario & "'"
    
        Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
    
        MsgBox "Registro agregado exitosamente", vbOKOnly + vbInformation
    
    End If
  
    Call LstCatProspectosVenta.RefreshListado
  
    oDatosCatalogo.Boton = "N"
    Call Form_Load
End Sub

Private Sub cmdSalir_Click(Index As Integer)
    Unload Me
End Sub

Private Sub Form_Load()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    Call LlenaMeses
    Call LlenaAnios
    Call LlenaClientes
    Call LlenaEstatusSeguimiento
    
    If oDatosCatalogo.Boton = "C" Then
        txtMonto.value = LstCatProspectosVenta.Adodc(0).Recordset.Fields("Monto")
    Else
        txtMonto.value = 0
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub LlenaMeses()

    Dim vnCont As Integer
  
    For vnCont = 1 To 12

        Select Case vnCont

            Case 1
                cmbMes.AddItem "Enero"

            Case 2
                cmbMes.AddItem "Febrero"

            Case 3
                cmbMes.AddItem "Marzo"

            Case 4
                cmbMes.AddItem "Abril"

            Case 5
                cmbMes.AddItem "Mayo"

            Case 6
                cmbMes.AddItem "Junio"

            Case 7
                cmbMes.AddItem "Julio"

            Case 8
                cmbMes.AddItem "Agosto"

            Case 9
                cmbMes.AddItem "Septiembre"

            Case 10
                cmbMes.AddItem "Octubre"

            Case 11
                cmbMes.AddItem "Noviembre"

            Case 12
                cmbMes.AddItem "Diciembre"
        End Select

        cmbMes.ItemData(cmbMes.NewIndex) = vnCont
    Next vnCont
  
    If oDatosCatalogo.Boton = "C" Then
        cmbMes.ListIndex = LstCatProspectosVenta.Adodc(0).Recordset.Fields("Mes") - 1
    Else
        'Cuando el mes actual es diciembre y se crea un nuevo prospecto entonces el sistema muestra Enero
        
        If LstCatProspectosVenta.vnMesActual = 12 Then
            cmbMes.ListIndex = 0
        Else
            cmbMes.ListIndex = LstCatProspectosVenta.vnMesActual
        End If
    End If

End Sub

Private Sub LlenaAnios()

    Dim vsAnioActual As String
  
    vsAnioActual = FechaHoraActual()
    vsAnioActual = Left$(vsAnioActual, Len(vsAnioActual) - 13)
  
    cmbAnio.Clear
  
    If oDatosCatalogo.Boton = "C" Then
        If Val(vsAnioActual) > LstCatProspectosVenta.Adodc(0).Recordset.Fields("Anio") Then
            cmbAnio.AddItem (LstCatProspectosVenta.Adodc(0).Recordset.Fields("Anio"))
            cmbAnio.AddItem (vsAnioActual)
            cmbAnio.AddItem (Val(vsAnioActual) + 1)
            cmbAnio.ListIndex = 0
        ElseIf (Val(vsAnioActual) + 1) < LstCatProspectosVenta.Adodc(0).Recordset.Fields("Anio") Then
            cmbAnio.AddItem (vsAnioActual)
            cmbAnio.AddItem (Val(vsAnioActual) + 1)
            Val (vsAnioActual) > LstCatProspectosVenta.Adodc(0).Recordset.Fields("Anio")
            cmbAnio.ListIndex = 2
        Else
            cmbAnio.AddItem (vsAnioActual)
            cmbAnio.AddItem (Val(vsAnioActual) + 1)

            If Val(vsAnioActual) = LstCatProspectosVenta.Adodc(0).Recordset.Fields("Anio") Then
                cmbAnio.ListIndex = 0
            Else
                cmbAnio.ListIndex = 1
            End If
        End If

    Else
        cmbAnio.AddItem (vsAnioActual)
        cmbAnio.AddItem (Val(vsAnioActual) + 1)
        cmbAnio.ListIndex = 0
    End If

End Sub

Private Sub LlenaClientes()

    Dim vIndexCliente As Integer
  
    vIndexCliente = 0
  
    Query = "Exec ListaClientesXAgente "
  
    If oUsuario.UsuarioId = 1 Then
        Query = Query & "0"
    Else

        If oDatosCatalogo.Boton = "C" Then
            Query = Query & LstCatProspectosVenta.Adodc(0).Recordset.Fields("AgenteID")
        Else
            Query = Query & LstCatProspectosVenta.vnAgenteID
        End If
    End If

    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)
  
    cmbClientes.Clear
  
    If mi_recordset.EOF And mi_recordset.BOF Then
        MsgBox "No tienes clientes asignados.", vbOKOnly + vbExclamation
        cmdGuardar(0).Enabled = False

        Exit Sub

    End If
  
    Do While Not mi_recordset.EOF
        cmbClientes.AddItem (mi_recordset.Fields("NomCliente"))
        cmbClientes.ItemData(cmbClientes.NewIndex) = mi_recordset.Fields("ClienteID")

        If oDatosCatalogo.Boton = "C" Then
            If mi_recordset.Fields("ClienteID") = LstCatProspectosVenta.Adodc(0).Recordset.Fields("ClienteID") Then
                vIndexCliente = cmbClientes.ListCount - 1
            End If
        End If

        mi_recordset.MoveNext
    Loop
  
    cmbClientes.ListIndex = vIndexCliente
End Sub

Private Sub LlenaEstatusSeguimiento()

    Dim vIndexEstatus As Integer
  
    vIndexEstatus = 0
  
    Query = "Exec ListadoEstatusSeguimiento " & oDatosCatalogo.Empresa
  
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)
  
    cmbEstatusSeguimiento.Clear
  
    If mi_recordset.EOF And mi_recordset.BOF Then
        MsgBox "No existen estatus de seguimiento.", vbOKOnly + vbExclamation
        cmdGuardar(0).Enabled = False

        Exit Sub

    End If
  
    Do While Not mi_recordset.EOF
        cmbEstatusSeguimiento.AddItem (mi_recordset.Fields("Descripcion"))
        cmbEstatusSeguimiento.ItemData(cmbEstatusSeguimiento.NewIndex) = mi_recordset.Fields("EstatusSeguimientoID")

        If oDatosCatalogo.Boton = "C" Then
            If mi_recordset.Fields("EstatusSeguimientoID") = LstCatProspectosVenta.Adodc(0).Recordset.Fields("EstatusSeguimientoID") Then
                vIndexEstatus = cmbEstatusSeguimiento.ListCount - 1
            End If

        Else

            If mi_recordset.Fields("PorDefault") = "S" Then
                vIndexEstatus = cmbEstatusSeguimiento.ListCount - 1
            End If
        End If

        mi_recordset.MoveNext
    Loop
  
    cmbEstatusSeguimiento.ListIndex = vIndexEstatus
End Sub

