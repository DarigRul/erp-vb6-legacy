VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{C2000000-FFFF-1100-8100-000000000001}#8.0#0"; "PVCurr.ocx"
Begin VB.Form CatMaterialesAMP 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Catàlogo de Materiales A.M.P."
   ClientHeight    =   6540
   ClientLeft      =   5040
   ClientTop       =   2430
   ClientWidth     =   6225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   6540
   ScaleWidth      =   6225
   StartUpPosition =   2  'CenterScreen
   Begin PVCurrencyLib.PVCurrency T2 
      Height          =   285
      Index           =   0
      Left            =   1320
      TabIndex        =   18
      Top             =   2880
      Width           =   1455
      _Version        =   524288
      _ExtentX        =   2566
      _ExtentY        =   503
      _StockProps     =   253
      Text            =   "0.00"
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      Appearance      =   1
      EditMode        =   0
      FormatNegative  =   1
      Symbol          =   ""
      LimitValue      =   -1  'True
      Value           =   0
      ValueMax        =   9999
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Enabled         =   0   'False
      Height          =   315
      Index           =   0
      ItemData        =   "CatMaterialesAMP.frx":0000
      Left            =   1320
      List            =   "CatMaterialesAMP.frx":0002
      Locked          =   -1  'True
      TabIndex        =   25
      Top             =   1080
      Width           =   2895
   End
   Begin VB.Frame Frame3 
      Caption         =   "Colores"
      Enabled         =   0   'False
      Height          =   4305
      Left            =   4440
      TabIndex        =   23
      Top             =   1080
      Width           =   1665
      Begin VB.ListBox lstColores 
         Height          =   3570
         Left            =   120
         TabIndex        =   24
         Top             =   300
         Width           =   1395
      End
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   4
      Left            =   1320
      MaxLength       =   15
      TabIndex        =   22
      Top             =   4200
      Width           =   1455
   End
   Begin VB.TextBox T1 
      Appearance      =   0  'Flat
      Enabled         =   0   'False
      Height          =   285
      Index           =   3
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   30
      TabIndex        =   21
      Top             =   3780
      Width           =   2835
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Enabled         =   0   'False
      Height          =   315
      Index           =   2
      ItemData        =   "CatMaterialesAMP.frx":0004
      Left            =   1320
      List            =   "CatMaterialesAMP.frx":0006
      Locked          =   -1  'True
      TabIndex        =   15
      Top             =   3300
      Width           =   2895
   End
   Begin VB.ComboBox Combo1 
      BackColor       =   &H00E0D3C5&
      Enabled         =   0   'False
      Height          =   315
      Index           =   1
      ItemData        =   "CatMaterialesAMP.frx":0008
      Left            =   1320
      List            =   "CatMaterialesAMP.frx":000A
      Locked          =   -1  'True
      TabIndex        =   13
      Top             =   2400
      Width           =   2895
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Par"
      Enabled         =   0   'False
      Height          =   255
      Index           =   2
      Left            =   3480
      TabIndex        =   12
      Top             =   1980
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Metro"
      Enabled         =   0   'False
      Height          =   255
      Index           =   1
      Left            =   2400
      TabIndex        =   11
      Top             =   1980
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.OptionButton Option1 
      BackColor       =   &H00E0D3C5&
      Caption         =   "Pieza"
      Enabled         =   0   'False
      Height          =   255
      Index           =   0
      Left            =   1320
      TabIndex        =   9
      Top             =   1980
      Value           =   -1  'True
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.TextBox T1 
      Enabled         =   0   'False
      Height          =   285
      Index           =   2
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   15
      TabIndex        =   7
      Top             =   1560
      Width           =   1455
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   1320
      MaxLength       =   5
      TabIndex        =   6
      Top             =   240
      Width           =   675
   End
   Begin VB.CheckBox Check1 
      Caption         =   "¿ Incluir para piezas de patronaje ?"
      Enabled         =   0   'False
      Height          =   195
      Left            =   180
      TabIndex        =   5
      Top             =   4860
      Visible         =   0   'False
      Width           =   2955
   End
   Begin VB.TextBox T1 
      Enabled         =   0   'False
      Height          =   285
      Index           =   1
      Left            =   1320
      Locked          =   -1  'True
      MaxLength       =   50
      TabIndex        =   0
      Top             =   660
      Width           =   4755
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   3458
      MouseIcon       =   "CatMaterialesAMP.frx":000C
      MousePointer    =   99  'Custom
      Picture         =   "CatMaterialesAMP.frx":0316
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   5580
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2288
      MouseIcon       =   "CatMaterialesAMP.frx":0FE0
      MousePointer    =   99  'Custom
      Picture         =   "CatMaterialesAMP.frx":12EA
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   5580
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   120
      OleObjectBlob   =   "CatMaterialesAMP.frx":1FB4
      Top             =   5280
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Clasificación"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   26
      Top             =   1140
      Width           =   1065
   End
   Begin VB.Label Label9 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Clave A.M.P."
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   20
      Top             =   4260
      Width           =   930
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Modelo"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   19
      Top             =   3840
      Width           =   525
   End
   Begin VB.Label Label7 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Precio Unitario"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   17
      Top             =   2880
      Width           =   1035
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Marca"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   16
      Top             =   3360
      Width           =   450
   End
   Begin VB.Label Label5 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Proceso"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   14
      Top             =   2460
      Width           =   585
   End
   Begin VB.Label Label4 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Unidad Medida"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   10
      Top             =   1980
      Visible         =   0   'False
      Width           =   1080
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Tamaño"
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   120
      TabIndex        =   8
      Top             =   1620
      Width           =   1125
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Descripción"
      ForeColor       =   &H00000000&
      Height          =   270
      Left            =   120
      TabIndex        =   4
      Top             =   720
      Width           =   1125
   End
   Begin VB.Label Label72 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave Material"
      ForeColor       =   &H00000000&
      Height          =   210
      Left            =   120
      TabIndex        =   3
      Top             =   300
      Width           =   1125
   End
End
Attribute VB_Name = "CatMaterialesAMP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatMateriales
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar o editar un material de la lista de materiales.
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

Dim usersesion               As New Procesos

Dim mi_conexion              As ADODB.Connection

Dim mi_recordset             As ADODB.Recordset

Dim Query                    As String

Dim mi_comando               As Command

Dim Error                    As Boolean

Dim registro                 As Integer

Dim xConta                   As Integer

Dim XEmpresaId               As Integer

Dim vProcesoId               As Integer

Dim vMarcaId                 As Integer

Dim vClasificacionMaterialId As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub combo1_Click(Index As Integer)

    If Index = 0 Then 'Clasificación material
        vClasificacionMaterialId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 1 Then 'Proceso
        vProcesoId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    ElseIf Index = 2 Then 'Marca
        vMarcaId = Combo1(Index).ItemData(Combo1(Index).ListIndex)
    End If

End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub T1_Change(Index As Integer)

    If Index = 1 Then
        Combo1(0).Enabled = IIf(UCase$(Trim(T1(1).Text)) Like "TELA*" Or UCase$(Trim(T1(1).Text)) Like "FORRO*", True, False)
    End If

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

            Select Case Index

                Case 0 To 1

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 2

                    If T2(0).Enabled Then
                        T2(0).SetFocus
                    End If

                Case 3

                    If T1(Index + 1).Enabled Then
                        T1(Index + 1).SetFocus
                    End If

                Case 4

                    If T1(1).Enabled Then
                        T1(1).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub T2_GotFocus(Index As Integer)

    With T2(Index)
        .SetSelection 0, Len(T2(Index).Text)
        '.SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With

End Sub

Private Sub T2_LostFocus(Index As Integer)

    With T2(Index)
        .BackColor = FocoPerdido
        .ForeColor = FocoPerdidoLetra
    End With

    T2(Index).Text = Trim(T2(Index).Text)
End Sub

Private Sub T2_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0

                    If T1(3).Enabled Then
                        T1(3).SetFocus
                    End If

            End Select
    End Select

End Sub

Private Sub Form_Activate()

    Select Case oDatosCatalogo.Boton

        Case "C" 'Consultar
            Consultar

        Case "E" 'Eliminar
            Eliminar

        Case "N" 'Nuevo
            Nuevo

        Case "R" 'Reactivar
            Reactivar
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
  
    Set CatMateriales = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vProcesoId = 0
    vMarcaId = 0
    vClasificacionMaterialId = 0
  
    Check1.value = 0
    Option1(0).value = True

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Text = ""
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = ""
    Next
  
    LlenaColores
    LlenaCombo1 0 'Clasificacion materiales
    LlenaCombo1 1 'Procesos
    LlenaCombo1 2 'Marcas
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    Check1.Enabled = Activar

    For xConta = Option1.LBound To Option1.UBound
        Option1(xConta).Enabled = Activar
    Next

    For xConta = Combo1.LBound To Combo1.UBound
        Combo1(xConta).Enabled = Activar
    Next

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Enabled = Activar
        T2(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T2(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

    'T1(0).Enabled = IIf(oDatosCatalogo.Boton = "N", True, False)
    T1(0).Enabled = False
    Combo1(0).Enabled = False
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Clasificación material
        vClasificacionMaterialId = 0
        xQuery = "Execute ComboClasificacionMateriales"
    ElseIf pIndice = 1 Then 'Procesos
        vProcesoId = 0
        xQuery = "Execute ComboProcesos"
    ElseIf pIndice = 2 Then 'Marcas
        vMarcaId = 0
        xQuery = "Execute ComboMarcas"
    End If

    With Combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        If pIndice <> 0 Then 'Procesos, Marcas
            .Text = "Sin Definir"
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

        mi_recordset.Close
        Set mi_recordset = Nothing
    End With

End Sub

Private Sub Nuevo()
    Controles1 True

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

    For xConta = T2.LBound To T2.UBound
        T2(xConta).Text = 0
    Next

    If T1(1).Enabled Then
        T1(1).SetFocus
    End If

End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCampos Then

        Exit Sub

    End If

    If oDatosCatalogo.Boton = "N" Then
        xQuery = "Execute AgregarMaterial "
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & IIf(Option1(0).value = 1, "Pza", IIf(Option1(1).value = 1, "Mt", IIf(Option1(2).value = 1, "Par", ""))) & "',"
        xQuery = xQuery & "'" & Trim(T1(3).Text) & "',"
        xQuery = xQuery & "" & vProcesoId & ","
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "'" & IIf(Check1.value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "" & vMarcaId & ","
        xQuery = xQuery & "'" & Trim(T1(4).Text) & "',"
        xQuery = xQuery & "" & vClasificacionMaterialId & ","
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""

        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            GuardaColores oDatosCatalogo.RegistroId
            MsgBox "Se ha agregado el registro" & Chr(10) & Chr(10) & "La nueva clave de material es ( " & Str(registro) & " )", Box_Informacion
        End If

    ElseIf oDatosCatalogo.Boton = "C" Then
        xQuery = "Execute ActualizarMaterial "
        xQuery = xQuery & "" & oDatosCatalogo.RegistroId & ","
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & IIf(Option1(0).value, "Pza", IIf(Option1(1).value, "Mt", IIf(Option1(2).value, "Par", ""))) & "',"
        xQuery = xQuery & "'" & Trim(T1(3).Text) & "',"
        xQuery = xQuery & "" & vProcesoId & ","
        xQuery = xQuery & "" & Trim(T2(0).value) & ","
        xQuery = xQuery & "'" & IIf(Check1.value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & Trim(T1(2).Text) & "',"
        xQuery = xQuery & "" & vMarcaId & ","
        xQuery = xQuery & "'" & Trim(T1(4).Text) & "',"
        xQuery = xQuery & "" & vClasificacionMaterialId & ","
        xQuery = xQuery & "" & oUsuario.UsuarioId & ""
        
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)

        If registro > 0 Then
            GuardaColores oDatosCatalogo.RegistroId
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

    Dim vnTotal        As Integer
    
    xMsjValidacion = ""
    vnTotal = 0
    
    'Valida la información del formulario
        
    For xConta = 0 To lstColores.ListCount - 1

        If lstColores.Selected(xConta) Then vnTotal = vnTotal + 1
    Next
    
    '    If Len(Trim(T1(0).Text)) <= 0 Then
    '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Clave Material"
    '        If T1(0).Enabled Then
    '            T1_GotFocus 0
    '            T1(0).SetFocus
    '        End If
    '    If vnTotal = 0 Then
    '      xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Colores Asignados"
    If Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Descripción Material"

        If T1(1).Enabled Then
            T1_GotFocus 1
            T1(1).SetFocus
        End If

        '    ElseIf Len(Trim(T1(3).Text)) <= 0 Then
        '        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Modelo"
        '        If T1(3).Enabled Then
        '            T1_GotFocus 3
        '            T1(3).SetFocus
        '        End If

    ElseIf Not IsNumeric(Trim(T2(0).Text)) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "No es un valor númerico"

        If T2(0).Enabled Then
            T2(0).Text = 0
            T2_GotFocus 0
            T2(0).SetFocus
        End If

    ElseIf (Len(Trim(Combo1(1).Text)) <= 0) Or (LCase(Trim(Combo1(1).Text)) = "sin definir") Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Proceso"
        Combo1(1).SetFocus

        'Evita la duplicidad de un registro

    ElseIf oDatosCatalogo.Boton = "N" And ExistenciaReg(0, T1(1).Text, vClasificacionMaterialId, T1(2).Text, T1(3).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"
    ElseIf oDatosCatalogo.Boton = "C" And ExistenciaReg(oDatosCatalogo.RegistroId, T1(1).Text, vClasificacionMaterialId, T1(2).Text, T1(3).Text) Then
        xMsjValidacion = "Información Requerida en el catálogo: " & Chr(10) & Chr(10) & "Ya existe el registro"

    End If

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Function ExistenciaReg(pMaterialId As Double, pDesMaterial As String, pClasificacion As Integer, pTamaño As String, pModelo As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute VerificarExistenciaMaterial " & pMaterialId & ",'" & pDesMaterial & "'," & pClasificacion & ",'" & pTamaño & "','" & pModelo & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        ExistenciaReg = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda de material"
    Err.Clear
    ExistenciaReg = False
End Function

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Controles1 True

    Error = False
    Call usersesion.Consulta("Execute BuscarMaterial " & oDatosCatalogo.RegistroId, mi_conexion, mi_recordset, Error, False)

    With mi_recordset

        If Not .EOF Then
            'Informaciòn para el catálogo de materiales

            Combo1(0).Text = IIf(.Fields("ClasificacionMaterialId") = 0, "", .Fields("ClasificacionMaterial"))
            vClasificacionMaterialId = .Fields("ClasificacionMaterialId")

            Combo1(1).Text = .Fields("Proceso")
            vProcesoId = .Fields("CveProceso")

            Combo1(2).Text = .Fields("Marca")
            vMarcaId = .Fields("MarcaId")

            Check1.value = IIf(.Fields("IncluirEnPatronaje") = "S", 1, 0)

            Select Case .Fields("UniMed")

                Case "Pza"
                    Option1(0).value = True

                Case "Mt"
                    Option1(1).value = True

                Case "Par"
                    Option1(2).value = True
            End Select

            T1(0).Text = .Fields("MaterialId")
            T1(1).Text = .Fields("DesMat")
            T1(2).Text = .Fields("Tamaño")
            T1(3).Text = .Fields("Mod")
            T1(4).Text = .Fields("CodigoAlmacen")
            Combo1(0).Enabled = IIf(UCase$(Trim(T1(1).Text)) Like "TELA*" Or UCase$(Trim(T1(1).Text)) Like "FORRO*", True, False)
            
            T2(0).Text = .Fields("PrecioUni")
            
            CargaColores oDatosCatalogo.RegistroId
        End If

    End With

    mi_recordset.Close
    Set mi_recordset = Nothing

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub Eliminar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Consultar
    Controles1 False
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

                If MsgBox("No es posible eliminar permanentemente el material debido a que esta siendo utilizado en el sistema... " & Chr(10) & Chr(10) & mi_recordset.Fields("Mensaje") & Chr(10) & Chr(10) & "¿ Desea solo desactivar el material ?", Box_Pregunta) = vbYes Then
                    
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

Private Sub Reactivar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Consultar
    Controles1 False
    Boton(0).Enabled = False
    Boton(1).Enabled = False
    
    If MsgBox("¿ Esta seguro(a) de reactivar el material ?", Box_Pregunta) = vbNo Then
        Unload Me

        Exit Sub

    End If
    
    xQuery = "Execute ReactivarMaterial " & oDatosCatalogo.RegistroId & "," & oUsuario.UsuarioId & ""
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha reactivado el material", Box_Informacion
    End If
    
    Unload Me
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Reactivando Información"
    Err.Clear
End Sub

Private Sub LlenaColores()

    Dim vsQuery As String
  
    vsQuery = "Exec ComboColores"
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    Do While Not mi_recordset.EOF
        lstColores.AddItem (mi_recordset.Fields("Descripcion"))
        lstColores.ItemData(lstColores.NewIndex) = mi_recordset.Fields("CampoId")
        mi_recordset.MoveNext
    Loop
  
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub CargaColores(pMaterialId As Integer)

    Dim vnCont  As Integer

    Dim vsQuery As String
  
    vsQuery = "Exec ConsultaColoresMaterial " & pMaterialId
    Call usersesion.Consulta(vsQuery, mi_conexion, mi_recordset, False)
  
    Do While Not mi_recordset.EOF

        For vnCont = 0 To lstColores.ListCount - 1

            If lstColores.ItemData(vnCont) = mi_recordset.Fields("ColorId") Then
                lstColores.Selected(vnCont) = True
            End If

        Next vnCont

        mi_recordset.MoveNext
    Loop

End Sub

Private Sub GuardaColores(pMaterialId As Integer)

    Dim vsQuery As String

    Dim vnCont  As Integer
  
    vsQuery = "Exec EliminarColoresMaterial " & pMaterialId
    Call usersesion.EliminarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
  
    For vnCont = 0 To lstColores.ListCount - 1

        If lstColores.Selected(vnCont) Then
            vsQuery = "Exec AgregarColoresMaterial " & pMaterialId & ", " & lstColores.ItemData(vnCont)
            Call usersesion.InsertarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
        End If

    Next vnCont

End Sub

