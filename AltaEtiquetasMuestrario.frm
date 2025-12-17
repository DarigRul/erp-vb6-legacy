VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form AltaEtiquetasMuestrario 
   BackColor       =   &H8000000A&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Captura de Etiquetas para Muestrario"
   ClientHeight    =   6660
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5745
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   6660
   ScaleWidth      =   5745
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   345
      Index           =   0
      Left            =   4560
      TabIndex        =   4
      Top             =   540
      Width           =   1095
      _Version        =   524288
      _ExtentX        =   1931
      _ExtentY        =   609
      _StockProps     =   253
      Text            =   "0"
      ForeColor       =   -2147483640
      BackColor       =   12640511
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Appearance      =   1
      BackColor       =   12640511
      CopyToClipboard =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      DecimalPlaces   =   "0"
      LimitValue      =   -1  'True
      SuppressThousand=   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   480
      OleObjectBlob   =   "AltaEtiquetasMuestrario.frx":0000
      Top             =   6180
   End
   Begin VB.TextBox TxtDet 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   120
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      TabIndex        =   10
      Top             =   3000
      Width           =   3855
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1995
      Left            =   4260
      ScaleHeight     =   1935
      ScaleWidth      =   1275
      TabIndex        =   8
      TabStop         =   0   'False
      Top             =   2100
      Width           =   1335
   End
   Begin VB.TextBox TxtLargo 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2100
      MaxLength       =   4
      TabIndex        =   2
      Top             =   540
      Width           =   555
   End
   Begin VB.TextBox TxtTalla 
      Alignment       =   2  'Center
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   1500
      MaxLength       =   2
      TabIndex        =   1
      Top             =   540
      Width           =   495
   End
   Begin VB.CommandButton Boton 
      Caption         =   "Cancelar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Index           =   1
      Left            =   4500
      TabIndex        =   7
      Top             =   6180
      Width           =   990
   End
   Begin VB.CommandButton Boton 
      Caption         =   "Guardar"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Index           =   0
      Left            =   3300
      TabIndex        =   5
      Top             =   6180
      Width           =   990
   End
   Begin VB.ComboBox FiltroClave 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2820
      TabIndex        =   3
      Top             =   540
      Width           =   1635
   End
   Begin VB.ComboBox FiltroModelo 
      BackColor       =   &H00C0E0FF&
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   120
      TabIndex        =   0
      ToolTipText     =   "Todos"
      Top             =   540
      Width           =   1335
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   0
      Top             =   6180
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   5745
      DesignHeight    =   6660
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Talla - Largo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   1560
      TabIndex        =   22
      Top             =   240
      Width           =   1065
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Consecutivo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   4620
      TabIndex        =   21
      Top             =   240
      Width           =   1035
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave de Tela"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   1
      Left            =   3000
      TabIndex        =   20
      Top             =   240
      Width           =   1155
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   0
      Left            =   210
      TabIndex        =   19
      Top             =   240
      Width           =   630
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción Prenda"
      ForeColor       =   &H00000080&
      Height          =   195
      Index           =   1
      Left            =   60
      TabIndex        =   18
      Top             =   1920
      Width           =   1380
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Detalle Prenda"
      ForeColor       =   &H00000080&
      Height          =   195
      Index           =   2
      Left            =   75
      TabIndex        =   17
      Top             =   2520
      Width           =   1050
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Información de Prenda"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   3
      Left            =   1665
      TabIndex        =   16
      Top             =   1560
      Width           =   1950
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Color de Ventas"
      ForeColor       =   &H00000080&
      Height          =   195
      Index           =   4
      Left            =   180
      TabIndex        =   15
      Top             =   5160
      Width           =   1140
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción de Tela"
      ForeColor       =   &H00000080&
      Height          =   195
      Index           =   5
      Left            =   180
      TabIndex        =   14
      Top             =   4440
      Width           =   1380
   End
   Begin VB.Label Label72 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Información de Tela"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Index           =   6
      Left            =   1770
      TabIndex        =   13
      Top             =   4140
      Width           =   1710
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   135
      Index           =   1
      Left            =   120
      TabIndex        =   9
      Top             =   2220
      Width           =   3045
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   3
      Left            =   240
      TabIndex        =   12
      Top             =   5580
      Width           =   3045
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   135
      Index           =   2
      Left            =   180
      TabIndex        =   11
      Top             =   4860
      Width           =   3045
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Label4"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   0
      Left            =   5160
      TabIndex        =   6
      Top             =   120
      Visible         =   0   'False
      Width           =   465
   End
End
Attribute VB_Name = "AltaEtiquetasMuestrario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const CB_FINDSTRING = &H14C
Private Const CB_ERR = (-1)
Dim usersesion As New Procesos
Private m_bEditFromCode As Boolean
Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim Query As String
Dim mi_comando As Command
Dim Error As Boolean
Dim registro As Integer
Dim RegTot As Double, p As Integer, totalRegistros As Double
Dim xConta As Integer
Dim XEmpresaId As Integer
Dim vCveTelaId As String
Dim vAlmacenID As String
Dim vModeloID As Integer
Dim CveArticulo As String
Dim Consec As Integer




Private Sub Boton_Click(Index As Integer)
    Select Case Index
        Case 0
            guardar
        Case 1
            Unload Me
    End Select
End Sub



Private Sub FiltroClave_Change()
    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    If FiltroClave <> "" Then

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If

        With FiltroClave
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else

                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With

    End If

End Sub


Private Sub FiltroClave_GotFocus()
LlenaComboTela
End Sub

Private Sub FiltroClave_KeyPress(KeyAscii As Integer)
       If KeyAscii = 13 Then
       SendKeys (vbTab)
       End If
End Sub

Private Sub FiltroClave_LostFocus()
If FiltroClave.Text <> "" Then
Call usersesion.Consulta("Exec ConsultaTelas2 " & "'" & FiltroClave & "'", mi_conexion, mi_recordset, Error, False)
        If Not mi_recordset.EOF Then
        Label5(2) = mi_recordset.Fields("DesTela")
        Label5(3) = mi_recordset.Fields("ColorVentas")

        End If
        Else:
        Label5(2) = ""
        Label5(3) = ""
        End If
        FiltroClave.Text = UCase(FiltroClave)

End Sub

Private Sub FiltroModelo_KeyPress(KeyAscii As Integer)
       If KeyAscii = 13 Then
       SendKeys (vbTab)
       End If
End Sub

Private Sub Form_Activate()

'            Nuevo
''        Case "R" 'Reactivar
''            Reactivar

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

    Set AltaEtiquetasMuestrario = Nothing 'Quita el formulario de la memoria

    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub




Private Sub FiltroModelo_Change()
    'Procedimiento que va buscando al cliente conforme se va escribiendo
    Dim i          As Long, J As Long
    Dim strPartial As String, strTotal As String

    If FiltroModelo <> "" Then

        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False
            Exit Sub
        End If

        With FiltroModelo
            'Lookup list item matching text so far
            strPartial = .Text
            i = SendMessage(.hwnd, CB_FINDSTRING, -1, ByVal strPartial)

            'If match found, append unmatched characters
            If i <> CB_ERR Then
                'Get full text of matching list item
                strTotal = .List(i)
                'Compute number of unmatched characters
                J = Len(strTotal) - Len(strPartial)

                '
                If J <> 0 Then
                    'Append unmatched characters to string
                    m_bEditFromCode = True
                    .SelText = Right$(strTotal, J)
                    'Select unmatched characters
                    .SelStart = Len(strPartial)
                    .SelLength = J
                Else

                End If

            Else
                MsgBox "No se encontro la coincidencia en el combo", vbCritical, "Uniformes Altima"
            End If

        End With

    End If

End Sub

Private Sub FiltroModelo_GotFocus()
'    MuestraMensaje
    LlenaComboModelo
'    OcultaMensaje
End Sub


Private Sub FiltroModelo_LostFocus()

    If FiltroModelo <> "" Then
        FiltroModelo.Text = FiltroModelo
        Call usersesion.Consulta("Exec BuscarTipoPrenda2 " & FiltroModelo, mi_conexion, mi_recordset, Error, False)
        If Not mi_recordset.EOF Then
        Label4(0) = mi_recordset.Fields("TipoPrenda")
        Label5(1) = mi_recordset.Fields("DesPrenda")
        Picture1.PaintPicture LoadPicture(mi_recordset.Fields("DibujoFrente")), 0, 0, Picture1.ScaleWidth, Picture1.ScaleHeight
        TxtDet.Text = mi_recordset.Fields("DetPrenda")

        End If
        Else: Label4(0) = ""
        Label5(1) = ""
         TxtDet.Text = ""
        Picture1.Picture = LoadPicture()
        End If


End Sub








Private Sub Nuevo()
'    Controles1 True

'    For xConta = T1.LBound To T1.UBound
'        T1(xConta).Text = ""
'    Next

'    For xConta = T2.LBound To T2.UBound
'        T2(xConta).Text = 0
'    Next

'    If T1(0).Enabled Then
'        T1(0).SetFocus
'    End If
End Sub

Private Sub guardar()
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    If Not ValidaCampos Then
        Exit Sub
    End If
' Inserta registro en la BD
Consec = T2(0).value
        
        xQuery = "Execute AgregarEtiqueta "
        xQuery = xQuery & "'" & CveArticulo & "',"
        xQuery = xQuery & Consec
   

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then

            MsgBox "Se ha registrado el artículo exitosamente", Box_Informacion
        End If

FiltroModelo.Clear
TxtTalla = ""
TxtLargo = ""
FiltroClave.Clear
T2(0).value = 0
Label5(1) = ""
TxtDet = ""
Label5(2) = ""
Label5(3) = ""

FiltroModelo.SetFocus





    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    Dim talla          As String

    Dim largo          As String

    Dim Consec         As Integer
    
    talla = TxtTalla.Text
    largo = TxtLargo.Text
    CveArticulo = FiltroModelo + talla + largo + FiltroClave
    xMsjValidacion = ""
    Consec = T2(0).value

    'Valida la información del formulario
'
'    If CveArticulo <> "" Then
'        Call usersesion.Consulta("Exec VerificarEtiqueta " & "'" & CveArticulo & "'," & Consec, mi_conexion, mi_recordset, Error, False)
'
'        If Not mi_recordset.EOF Then
'            xMsjValidacion = "Error al guardar el artículo " & Chr(10) & Chr(10) & "Ya existe en el catálogo"
'        End If
'        mi_recordset.Close
'        Set mi_recordset = Nothing
'    End If

    ''    If vAlmacenID = 0 Then
    ''        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Favor de especificar Almacén Asignado"
    ''        Combo1.SetFocus
    '
    '    End If

    If largo = "" Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Favor de especificar el Largo"
        TxtLargo.SetFocus
    End If

    If talla = "" Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Favor de especificar la Talla"
        TxtTalla.SetFocus
    End If

    If FiltroClave = "" Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Favor de especificar Clave de Tela"
        FiltroClave.SetFocus

    End If

    If Consec <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Favor de especificar Consecutivo"
        T2(0).SetFocus

    End If

    If FiltroModelo = "" Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Favor de especificar Modelo"
        FiltroModelo.SetFocus

    End If

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function
'
'Private Sub ExistenciaReg()
'    If CompruebaError Then
'        On Error GoTo EtiquetaError
'    End If
'CveArticulo = FiltroModelo + "-" + FiltroClave
'    Error = False
'    Call usersesion.Consulta("Execute VerificarExistenciaArticuloAPT " & pMaterialId & ",'" & pDesMaterial & "'," & pClasificacion & ",'" & pTamaño & "','" & pModelo & "'", mi_conexion, mi_recordset, Error, False)
'
'    With mi_recordset
'        ExistenciaReg = IIf((Not .EOF), True, False)
'    End With
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'    Exit Sub
'EtiquetaError:
'    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de material"
'    Err.Clear
'    ExistenciaReg = False
'End Sub
'
'Private Sub Consultar()
'    If CompruebaError Then
'        On Error GoTo EtiquetaError
'    End If
'
''    Controles1 True
'
'    Error = False
'    Call usersesion.Consulta("Execute BuscarArticuloAPT " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)
'
'    With mi_recordset
'        If Not .EOF Then
'            'Informaciòn para el catálogo de materiales
'            Combo1(0).Text = IIf(.Fields("Modelo") = 0, "", .Fields("Modelo"))
'            vModeloID = .Fields("Modelo")
'            Combo1(1).Text = .Fields("CveTela")
'            vCveTelaId = .Fields("CveTela")
'            Combo1(2).Text = .Fields("Descripcion")
'            vAlmacenID = .Fields("Descripcion")
'            T1(0).Text = .Fields("Talla")
'            T2(0).Text = .Fields("Costo")
'            Label4(0) = .Fields("TipoPrenda")
'
'        End If
'    End With
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'    Exit Sub
'EtiquetaError:
'    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
'    Err.Clear
'End Sub

Private Sub Eliminar()
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

'    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False

    If MsgBox("¿ Esta seguro(a) de eliminar el material ?", Box_Pregunta) = vbNo Then
      Unload Me
      Exit Sub
    Else
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ValidarMaterial " & oDatosCatalogo.RegistroId & "", mi_conexion, mi_recordset, False, False)

        If Not mi_recordset.EOF Then
            If mi_recordset.Fields("Error") = 0 Then
                xQuery = "Execute EliminarMaterialPer " & oDatosCatalogo.RegistroId & ""

                Error = False
                registro = 0
                Set mi_comando = Nothing
                Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

                If registro > 0 Then
                    MsgBox "Se ha eliminado permanentemente el material", Box_Informacion
                End If
            Else
                If MsgBox("No es posible eliminar permanentemente el material debido a que esta siendo utilizado en el sistema... " & Chr(10) & Chr(10) & _
                    mi_recordset.Fields("Mensaje") & Chr(10) & Chr(10) & _
                    "¿ Desea solo desactivar el material ?", Box_Pregunta) = vbYes Then

                    xQuery = "Execute EliminarMaterial " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""

                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

                    If registro > 0 Then
                        MsgBox "Ha sido desactivado el material", Box_Exclamacion
                    End If
                End If
            End If
        End If
    End If

    Unload Me

    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub
'


Sub LlenaComboModelo()

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ComboPrendas2", mi_conexion, mi_recordset, False, False)

    FiltroModelo.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    If Not mi_recordset.EOF Then

        Do While Not mi_recordset.EOF
            FiltroModelo.AddItem mi_recordset("NoPrenda").value
            mi_recordset.MoveNext
            p = p + 1
        Loop

    End If

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub

Sub LlenaComboTela()

    'Consulta para traer los datos de acuerdo a los & _
     procesos que haya en la BD

    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute ComboTelas", mi_conexion, mi_recordset, False, False)

    FiltroClave.Clear
    p = 1
    totalRegistros = mi_recordset.RecordCount

    If Not mi_recordset.EOF Then

    Do While Not mi_recordset.EOF


        FiltroClave.AddItem mi_recordset("Descripcion").value
        mi_recordset.MoveNext
        p = p + 1
 Loop
End If

    mi_recordset.Close  'Cerrar el Recordset
    Set mi_recordset = Nothing

End Sub



'
'Private Sub LlenaCombo1()
'        vAlmacenID = 0
'        xQuery = "Execute ComboAlmacenes2"
'
'
'
'    With Combo1()
'        .Clear
'
'        Error = False
'        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)
'
'
'
'        If Not mi_recordset.EOF Then
'
'            Do While Not mi_recordset.EOF
'                .AddItem Trim(mi_recordset.Fields("Descripcion"))
'                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")
'                mi_recordset.MoveNext
'            Loop
'
'End If
'End With
'
'
'        mi_recordset.Close
'        Set mi_recordset = Nothing
'
'End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)

    If KeyAscii = 13 Then
        SendKeys (vbTab)
    End If

End Sub

Private Sub TxtLargo_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        SendKeys (vbTab)

    ElseIf IsNumeric(Chr(KeyAscii)) Then
        Beep
        KeyAscii = 0
    End If

End Sub

Private Sub TxtLargo_LostFocus()
    TxtLargo = UCase(TxtLargo)
End Sub

Private Sub TxtTalla_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
SendKeys (vbTab)
ElseIf KeyAscii <> 8 Then
If Not IsNumeric(Chr(KeyAscii)) Then
Beep
KeyAscii = 0
End If
End If
End Sub

Private Sub TxtTalla_LostFocus()
    Dim talla As String
    talla = TxtTalla.Text
    If talla <> "" Then
        If talla = 1 Then
            TxtTalla.Text = "01"
        ElseIf talla = 2 Then
            TxtTalla.Text = "02"
        ElseIf talla = 3 Then
            TxtTalla.Text = "03"
        ElseIf talla = 4 Then
            TxtTalla.Text = "04"
        ElseIf talla = 5 Then
            TxtTalla.Text = "05"
        ElseIf talla = 6 Then
            TxtTalla.Text = "06"
        ElseIf talla = 7 Then
            TxtTalla.Text = "07"
        ElseIf talla = 8 Then
            TxtTalla.Text = "08"
        ElseIf talla = 9 Then
            TxtTalla.Text = "09"
        End If
    End If
End Sub
