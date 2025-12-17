VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form CaptMapeoAlmArt 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   8985
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7815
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
   ScaleHeight     =   8985
   ScaleWidth      =   7815
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2745
      MouseIcon       =   "CaptMapeoAlmArt.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CaptMapeoAlmArt.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   8100
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   4215
      MouseIcon       =   "CaptMapeoAlmArt.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CaptMapeoAlmArt.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8100
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   1140
      Top             =   8160
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   7815
      DesignHeight    =   8985
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1740
      OleObjectBlob   =   "CaptMapeoAlmArt.frx":1FA8
      Top             =   8160
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   7020
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   900
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   12383
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0).NumberFormat=   "Standard"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   1
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=1"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   14737632
      RowDividerColor =   14933984
      RowSubDividerColor=   14933984
      DirectionAfterEnter=   0
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=MS Sans Serif"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=MS Sans Serif"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=37,.valignment=0"
      _StyleDefs(24)  =   "Splits(0).Style:id=13,.parent=1"
      _StyleDefs(25)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
      _StyleDefs(26)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
      _StyleDefs(27)  =   "Splits(0).FooterStyle:id=15,.parent=3"
      _StyleDefs(28)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
      _StyleDefs(29)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
      _StyleDefs(30)  =   "Splits(0).EditorStyle:id=17,.parent=7"
      _StyleDefs(31)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
      _StyleDefs(32)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
      _StyleDefs(33)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
      _StyleDefs(34)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
      _StyleDefs(35)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=50,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=47,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=48,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=49,.parent=17"
      _StyleDefs(40)  =   "Named:id=33:Normal"
      _StyleDefs(41)  =   ":id=33,.parent=0"
      _StyleDefs(42)  =   "Named:id=34:Heading"
      _StyleDefs(43)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(44)  =   ":id=34,.wraptext=-1"
      _StyleDefs(45)  =   "Named:id=35:Footing"
      _StyleDefs(46)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(47)  =   "Named:id=36:Selected"
      _StyleDefs(48)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(49)  =   "Named:id=37:Caption"
      _StyleDefs(50)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(51)  =   "Named:id=38:HighlightRow"
      _StyleDefs(52)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(53)  =   "Named:id=39:EvenRow"
      _StyleDefs(54)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(55)  =   "Named:id=40:OddRow"
      _StyleDefs(56)  =   ":id=40,.parent=33"
      _StyleDefs(57)  =   "Named:id=41:RecordSelector"
      _StyleDefs(58)  =   ":id=41,.parent=34"
      _StyleDefs(59)  =   "Named:id=42:FilterBar"
      _StyleDefs(60)  =   ":id=42,.parent=33"
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Captura de PreInventario "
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
      Left            =   90
      TabIndex        =   0
      Top             =   120
      Width           =   7635
   End
End
Attribute VB_Name = "CaptMapeoAlmArt"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CaptMapeoAlmArt
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- : Permite capturar los articulos que estan ubicados en el mapeo de almacenes.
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

Dim usersesion           As New Procesos

Dim mi_conexion          As ADODB.Connection

Dim mi_recordset         As ADODB.Recordset

Dim mi_recordsetGrid     As ADODB.Recordset

Dim mi_recordsetGridResp As ADODB.Recordset

Dim Query                As String

Dim mi_comando           As Command

Dim Error                As Boolean

Dim registro             As Integer

Dim xConta               As Integer

Dim XEmpresaId           As Integer

Dim aRegsEliminados()    As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me
    End Select

End Sub

Private Sub TDBGrid1_BeforeDelete(Index As Integer, Cancel As Integer)

    Dim nElementos
    
    If Len(TDBGrid1(Index).Splits(0).Columns(5).value) > 0 Then
        nElementos = UBound(aRegsEliminados) + 1
        ReDim Preserve aRegsEliminados(nElementos)
    
        aRegsEliminados(nElementos) = TDBGrid1(Index).Splits(0).Columns(5).value
    End If

End Sub

Private Sub TDBGrid1_BeforeColUpdate(Index As Integer, _
                                     ByVal ColIndex As Integer, _
                                     OldValue As Variant, _
                                     Cancel As Integer)
    Set mi_recordsetGridResp = mi_recordsetGrid.Clone

    '**************************************************************************************************
    '**************************************************************************************************
    'Valida que la columna actual no se encuentre vacia
    
    With TDBGrid1(Index).Splits(0)

        If Len(Trim(.Columns(ColIndex).value)) <= 0 Then
            MsgBox "La columna no contiene información", Box_Exclamacion, "Validación de columnas"
            Cancel = 1
            .Columns(ColIndex).value = OldValue

            Exit Sub

        End If

    End With
    
    '**************************************************************************************************
    '**************************************************************************************************
    'Valida la duplicacion de registros
    
    With TDBGrid1(Index).Splits(0)

        If Len(Trim(.Columns(0).value)) > 0 And Len(Trim(.Columns(1).value)) > 0 And Len(Trim(.Columns(2).value)) > 0 And Len(Trim(.Columns(3).value)) > 0 And Len(Trim(.Columns(4).value)) > 0 Then
            'Valida la duplicación en la tabla TArticulosXUbicacion
            
            XSQL = "Execute BuscarArtUbicacionCMA '" & Trim(.Columns(0).value) & "'," & Trim(.Columns(1).value) & ",'" & Trim(.Columns(2).value) & "','" & Trim(.Columns(3).value) & "','" & Trim(.Columns(4).value) & "'"
    
            Error = False
            Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
    
            If Not mi_recordset.EOF Then
                MsgBox "El registro ya existe", Box_Exclamacion, "Validación de dupliación"
                Cancel = 1

                Exit Sub

            End If
            
            'Valida la duplicación en el grid ( mi_recordsetGridResp )
            
            mi_recordsetGridResp.Filter = "CveArticulo='" & Trim(.Columns(0).value) & "' " & "AND AlmacenId='" & Trim(.Columns(1).value) & "' " & "AND Anaquel='" & Trim(.Columns(2).value) & "' " & "AND Fila='" & Trim(.Columns(3).value) & "' " & "AND Columna='" & Trim(.Columns(4).value) & "'"
            
            If Not mi_recordsetGridResp.EOF Then
                MsgBox "El registro ya existe", Box_Exclamacion, "Validación de dupliación"
                Cancel = 1

                Exit Sub

            End If
            
            mi_recordsetGridResp.Filter = ""
        End If

    End With
    
    '**************************************************************************************************
    '**************************************************************************************************
    'Verifica la existencia del registro en los catalogos
    
    With TDBGrid1(Index).Splits(0)

        Select Case ColIndex

            Case 0 'Clave articulo
                XSQL = "Execute BuscarCveArticuloCMA '" & Trim(.Columns(ColIndex).value) & "'"
                
            Case 1 'Número de almacén
                XSQL = "Execute BuscarAlmacenCMA " & Trim(.Columns(ColIndex).value) & ""
                
            Case 2 'Anaquel
                XSQL = "Execute BuscarAnaquelCMA " & Trim(.Columns(1).value) & ",'" & Trim(.Columns(ColIndex).value) & "'"
                
            Case 3 'Fila
                XSQL = "Execute BuscarFilaCMA " & Trim(.Columns(1).value) & ",'" & Trim(.Columns(2).value) & "','" & Trim(.Columns(ColIndex).value) & "'"
            
            Case 4 'Columna
                XSQL = "Execute BuscarColumnaCMA " & Trim(.Columns(1).value) & ",'" & Trim(.Columns(2).value) & "','" & Trim(.Columns(3).value) & "','" & Trim(.Columns(ColIndex).value) & "'"
                
        End Select

        Error = False
        Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)

        If mi_recordset.EOF Then

            Select Case ColIndex

                Case 0 'Clave articulo
                    MsgBox "La clave ( " & Trim(.Columns(ColIndex).value) & " ) " & "no existe en el catálogo de Artículos", Box_Exclamacion, "Validación de información"
                    Cancel = 1
                    .Columns(ColIndex).value = OldValue
                    
                Case 1 'Número de almacén
                    MsgBox "El almacén ( " & Trim(.Columns(ColIndex).value) & " ) " & "no existe en el catálogo de Mapeo de Almacenes", Box_Exclamacion, "Validación de información"
                    Cancel = 1
                    .Columns(ColIndex).value = OldValue
                    
                Case 2 'Anaquel
                    MsgBox "El anaquel ( " & Trim(.Columns(ColIndex).value) & " ) " & "no existe en el almacén ( " & Trim(.Columns(1).value) & " )", Box_Exclamacion, "Validación de información"
                    Cancel = 1
                    .Columns(ColIndex).value = OldValue
                    
                Case 3 'Fila
                    MsgBox "La fila ( " & Trim(.Columns(ColIndex).value) & " ) " & "no existe en el almacén ( " & Trim(.Columns(1).value) & " ) " & "anaquel ( " & Trim(.Columns(2).value) & " )", Box_Exclamacion, "Validación de información"
                    Cancel = 1
                    .Columns(ColIndex).value = OldValue
                    
                Case 4 'Columna
                    MsgBox "La columna ( " & Trim(.Columns(ColIndex).value) & " ) " & "no existe en el almacén ( " & Trim(.Columns(1).value) & " ) " & "anaquel ( " & Trim(.Columns(2).value) & " ) " & "fila ( " & Trim(.Columns(3).value) & " )", Box_Exclamacion, "Validación de información"
                    Cancel = 1
                    .Columns(ColIndex).value = OldValue
                    
            End Select

        End If

    End With
    
    '**************************************************************************************************
    '**************************************************************************************************
    
End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    With TDBGrid1(Index)

        Select Case KeyCode

            Case 13 'Enter

                If .col = 4 Then
                    SendKeys "{DOWN}", False
                    SendKeys "{HOME}", False
                ElseIf .col >= 0 Or .col <= 3 Then
                    .col = .col + 1
                End If

            Case 9 'TABULADOR

                If .col = 4 Then
                    SendKeys "{DOWN}", False
                    SendKeys "{HOME}", False
                End If

            Case 38, 40, 37, 39 'Abajo, Izquierda, Derecha, Arriba
            
            Case 46 'Del
                
        End Select

    End With

End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case TDBGrid1(Index).col

        Case 1 'Almacen

            If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then  'admite solo números, Back Space
                KeyAscii = Asc(Chr(KeyAscii))
            Else
                KeyAscii = 0
            End If

        Case 0, 2, 3, 4 'Cve Articulo, Anaquel, Fila, Columna

            If (KeyAscii >= 0 And KeyAscii <= 31) Or (KeyAscii >= 33 And KeyAscii <= 38) Or (KeyAscii >= 40 And KeyAscii <= 255) Then 'No permite espacios, apostrofo
                KeyAscii = Asc(UCase(Chr(KeyAscii)))
            Else
                KeyAscii = 0
            End If

    End Select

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
    
    ReDim aRegsEliminados(0)
    
    ValoresIniciales 'Inicialización de variables
    Controles1 True 'Controles Principales
    ConfiguraGrid 0
    Consultar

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
  
    Set CaptMapeoAlmArt = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = TDBGrid1.LBound To TDBGrid1.UBound
        TDBGrid1(xConta).Enabled = Activar
    Next

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    '***************************************************************************************************
    '***************************************************************************************************
    
    Dim vBookmark As Variant
    
    If mi_recordsetGrid.EOF Then
        vBookmark = 0
    Else
        vBookmark = mi_recordsetGrid.Bookmark
    End If
    
    '***************************************************************************************************
    '***************************************************************************************************
    'Eliminar logicamente los registros en la tabla TArticulosXUbicacion
    
    For xConta = LBound(aRegsEliminados) + 1 To UBound(aRegsEliminados)
        xQuery = "Execute EliminarRegCMA " & aRegsEliminados(xConta) & "," & oUsuario.UsuarioId & ""
    
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
    Next
    
    'Edita o agrega registros en la tabla TArticulosXUbicacion
    
    With mi_recordsetGrid
        .MoveFirst

        Do While Not .EOF

            If Len(Trim(.Fields("CveArticulo"))) > 0 And Len(Trim(.Fields("AlmacenId"))) > 0 And Len(Trim(.Fields("Anaquel"))) > 0 And Len(Trim(.Fields("Fila"))) > 0 And Len(Trim(.Fields("Columna"))) > 0 Then
                If Len(.Fields("ID")) > 0 Then 'Edita el registro
                    xQuery = "Execute ActualizarRegCMA "
                    xQuery = xQuery & "" & Trim(.Fields("ID")) & "," 'ID
                    xQuery = xQuery & "'" & Trim(.Fields("CveArticulo")) & "'," 'Clave Articulo
                    xQuery = xQuery & "" & Trim(.Fields("AlmacenId")) & ","   'Almacen
                    xQuery = xQuery & "'" & Trim(.Fields("Anaquel")) & "'," 'Anaquel
                    xQuery = xQuery & "'" & Trim(.Fields("Fila")) & "'," 'Fila
                    xQuery = xQuery & "'" & Trim(.Fields("Columna")) & "'," 'Columna
                    xQuery = xQuery & "" & oUsuario.UsuarioId & ""
            
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                Else 'Agrega el registro
                    xQuery = "Execute AgregarRegCMA "
                    xQuery = xQuery & "'" & Trim(.Fields("CveArticulo")) & "'," 'Clave Articulo
                    xQuery = xQuery & "" & Trim(.Fields("AlmacenId")) & ","   'Almacen
                    xQuery = xQuery & "'" & Trim(.Fields("Anaquel")) & "',"  'Anaquel
                    xQuery = xQuery & "'" & Trim(.Fields("Fila")) & "'," 'Fila
                    xQuery = xQuery & "'" & Trim(.Fields("Columna")) & "'," 'Columna
                    xQuery = xQuery & "" & oUsuario.UsuarioId & ""
            
                    Error = False
                    registro = 0
                    Set mi_comando = Nothing
                    Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
                End If
            End If
            
            .MoveNext
        Loop

    End With
    
    If registro > 0 Then
        MsgBox "Se han guardado correctamente los registros", Box_Informacion
    End If
    
    Consultar
    
    '***************************************************************************************************
    '***************************************************************************************************
    
    mi_recordsetGrid.Bookmark = vBookmark
    
    Exit Sub

EtiquetaError:

    If Err.Number = -2147217906 Then
        mi_recordsetGrid.Bookmark = vBookmark - 1
    Else
        MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    End If

    Err.Clear
End Sub

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    ReDim aRegsEliminados(0)

    'Crea un recordset desconectado que se vincularà con el grid
    
    RecordsetDesconectado
    
    'Muestra los registros en el grid
    
    Error = False
    Call usersesion.Consulta("Execute BuscarArticulosPorUbicacion", mi_conexion, mi_recordset, Error, False)
    
    With mi_recordset

        If Not .EOF Then
            MuestraInformacionGrid mi_recordset
        Else
            NuevainformacionGrid
        End If

    End With
    
    'Establece la conexion de recordset desconectado con el truedbgrid

    Set TDBGrid1(0).DataSource = mi_recordsetGrid
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Consultando Información"
    Err.Clear
End Sub

Private Sub ConfiguraGrid(pIndice As Integer, _
                          Optional pNuevo As Boolean = True, _
                          Optional pModificar As Boolean = True, _
                          Optional pEliminar As Boolean = True)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Dim vTotalColumnsSplit0 As Integer

    Dim vTotalColumnasGrid  As Integer
    
    'Indica cuantas columnas serán utilizadas en el split 0
    
    vTotalColumnsSplit0 = 1
    vTotalColumnasGrid = 6
    
    'Eliminar Columnas
    
    For xConta = (TDBGrid1(pIndice).Columns.count - 1) To 0 Step -1
        TDBGrid1(pIndice).Columns.Remove xConta
    Next
    
    'Agrega Columnas
    
    Dim vColumna As TrueOleDBGrid70.Column
    
    For xConta = 0 To (vTotalColumnasGrid - 1)
        Set vColumna = TDBGrid1(pIndice).Columns.Add(xConta)
    Next
    
    With TDBGrid1(pIndice) 'Configuración para todos los grids que se encuentren en este formulario
        .Visible = True
        .AllowAddNew = pNuevo
        .AllowArrows = True
        .AllowDelete = pEliminar
        .AllowUpdate = pModificar
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSelect = True
        .AllowRowSizing = False
        .BackColor = &HFFFFFF
        .BorderStyle = dbgFixedSingle
        .DataView = dbgNormalView
        .DeadAreaBackColor = &HDAC5AD
        .DirectionAfterEnter = dbgMoveNone
        .EditBackColor = &HC0FFFF
        .EditForeColor = &H0&
        .FooterBackColor = &HDAC5AD
        .FooterForeColor = &H0&
        .ForeColor = &H0&
        .HeadBackColor = &HDAC5AD
        .HeadForeColor = &H0&
        '.HeadLines = 2
        .InactiveBackColor = &HE0E0E0
        .InactiveForeColor = &H0&
        .InsertMode = True
        .MultiSelect = dbgMultiSelectNone
        .SelectedBackColor = &HDAC5AD
        .SelectedForeColor = &H0&
        .TabAcrossSplits = False
        .TabAction = dbgGridNavigation
        .TabStop = True
        .SelectedStyle.BackColor = &HC0FFFF
        .SelectedStyle.ForeColor = &H0&
        
        'configura la celda activa
        
        .MarqueeStyle = dbgHighlightCell
        .HighlightRowStyle.BackColor = &H80FF80 'Verde
        .HighlightRowStyle.ForeColor = &H0& 'Negro

        'Esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = True
        .EvenRowStyle.BackColor = &HE0D3C5
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'Configura la linea horizontal que aparece para el registro activo
        
        '.Splits(0).MarqueeStyle = dbgHighlightRow
        '.HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        '.HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        'activa un split dinamico
        
        .Splits(0).AllowSizing = True
        
        'Permite ampliar a 2 lineas por registro
        
        'TDBGrid1(xIndice).RowHeight = TDBGrid1(xIndice).RowHeight * 2
        .RowHeight = 0 'Pone a una sola línea por registro
        
    End With
    
    '**********************************************************************************************************
    'Configura los splits que se utilizaran en el grid
    
    With TDBGrid1(pIndice)
        'Crea el objeto Split

        '        Dim s As TrueOleDBGrid70.Split
        '        Set s = .Splits.Add(0)
        '
        'Oculta todas las columnas
        
        Dim c    As TrueOleDBGrid70.Column

        Dim Cols As TrueOleDBGrid70.Columns

        Set Cols = .Splits(0).Columns

        For Each c In Cols

            c.Visible = False
        Next c

        'split 0
        For xConta = 0 To vTotalColumnsSplit0 - 1
            Cols(xConta).Visible = True
        Next

        'Configura el split 0, inmoviliza las columnas y no permite su redimension

        '        .Splits(0).SizeMode = dbgNumberOfColumns

        'split 0
        .Splits(0).Size = vTotalColumnsSplit0 + 1

        .Splits(0).AllowSizing = False
        '
        '        'Establece que columnas no serán visibles en el split secundario
        '
        '        Set Cols = .Splits(1).Columns
        '
        '        For xConta = 0 To vTotalColumnsSplit0 - 1
        '            Cols(xConta).Visible = False
        '        Next
        '
        'Configura el icono de seleccion de registros

        .Splits(0).RecordSelectors = True
        .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
        .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
        .Splits(0).RecordSelectorWidth = 300
        '        .Splits(1).RecordSelectors = False

    End With

    '**********************************************************************************************************

    With TDBGrid1(pIndice)

        For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
            .Columns(xConta).AllowSizing = False
            .Columns(xConta).Visible = False
        Next

    End With

    '------------------------------------------------------------------------------------------------------
    'columnas del Split 0
    
    TDBGrid1(pIndice).HeadLines = 2
    
    With TDBGrid1(pIndice).Splits(0).Columns(0)
        .Caption = "Clave Artículo": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "CveArticulo": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
        '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(1)
        .Caption = "Almacén": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "AlmacenId": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
        '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(2)
        .Caption = "Anaquel": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Anaquel": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
        '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(3)
        .Caption = "Fila": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Fila": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
        '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(4)
        .Caption = "Columna": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Columna": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
        '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(5)
        .Caption = "ID": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "ID": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 50
        '            .ValueItems.Presentation = dbgComboBox: .ValueItems.Translate = True
    End With

    '**********************************************************************************************************
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "ConfiguraGrid"
    Err.Clear
End Sub

Private Sub RecordsetDesconectado()
    Set mi_recordsetGrid = New ADODB.Recordset
    
    'Define los campos utilizado en el recordset desconectado
        
    With mi_recordsetGrid.Fields
        .Append "CveArticulo", adBSTR
        .Append "AlmacenId", adBSTR
        .Append "Anaquel", adBSTR
        .Append "Fila", adBSTR
        .Append "Columna", adBSTR
        .Append "ID", adBSTR
    End With
    
    'Abre el recordset desconectado

    mi_recordsetGrid.Open
End Sub

Private Sub NuevainformacionGrid()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    mi_recordsetGrid.AddNew Array("CveArticulo", "AlmacenId", "Anaquel", "Fila", "Columna"), Array("", "", "", "", "")

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "NuevainformacionGrid"
    Err.Clear
End Sub

Private Sub MuestraInformacionGrid(ByRef pRecordsetOrigen As ADODB.Recordset)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    With pRecordsetOrigen

        If Not .EOF Then

            Do While Not .EOF
                mi_recordsetGrid.AddNew Array("CveArticulo", "AlmacenId", "Anaquel", "Fila", "Columna", "ID"), Array(.Fields("CveArticulo"), .Fields("AlmacenId"), .Fields("Anaquel"), .Fields("Fila"), .Fields("Columna"), .Fields("ArticuloXUbicacionId"))
                
                .MoveNext
            Loop

        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "MuestraInformacionGrid"
    Err.Clear
End Sub

