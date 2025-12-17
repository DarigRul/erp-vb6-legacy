VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form PedidosEntregadosP 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7965
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   10125
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   10125
   StartUpPosition =   2  'CenterScreen
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   315
      Index           =   0
      Left            =   4080
      TabIndex        =   7
      Top             =   960
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd/MM/yyyy"
      Format          =   176357379
      CurrentDate     =   41023
   End
   Begin VB.ComboBox ComboGrid 
      Height          =   315
      Index           =   0
      Left            =   5580
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   960
      Visible         =   0   'False
      Width           =   1605
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cancelar"
      Height          =   735
      Index           =   3
      Left            =   4428
      MouseIcon       =   "PedidosEntregadosP.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "PedidosEntregadosP.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   7080
      Width           =   1215
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Buscar"
      Height          =   615
      Index           =   2
      Left            =   2820
      MouseIcon       =   "PedidosEntregadosP.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "PedidosEntregadosP.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   720
      Width           =   855
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   120
      MaxLength       =   15
      TabIndex        =   0
      Top             =   1020
      Width           =   2400
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   1
      Left            =   6663
      MouseIcon       =   "PedidosEntregadosP.frx":1668
      MousePointer    =   99  'Custom
      Picture         =   "PedidosEntregadosP.frx":1972
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   2606
      MouseIcon       =   "PedidosEntregadosP.frx":263C
      MousePointer    =   99  'Custom
      Picture         =   "PedidosEntregadosP.frx":2946
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7080
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   660
      OleObjectBlob   =   "PedidosEntregadosP.frx":3610
      Top             =   7080
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   4980
      Index           =   0
      Left            =   120
      TabIndex        =   9
      Top             =   1860
      Width           =   9855
      _ExtentX        =   17383
      _ExtentY        =   8784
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
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      BackColor       =   &H00DAC5AD&
      Caption         =   "FALTANTE POR ENTREGAR"
      Height          =   255
      Left            =   1740
      TabIndex        =   10
      Top             =   1620
      Width           =   7020
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Prendas Faltantes Por Entregar Por Pedido"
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
      TabIndex        =   4
      Top             =   120
      Width           =   9915
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "No. Pedido"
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
      Left            =   180
      TabIndex        =   3
      Top             =   780
      Width           =   2295
   End
End
Attribute VB_Name = "PedidosEntregadosP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : PedidosEntregadosP
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- :
' Fechas Actualización :
' Proposito ---------- :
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

Dim vFilaActual          As Integer

Dim vColumnaActual       As Integer

Dim vOmitirControl       As Boolean

Dim vFilaValidacion      As Integer

Private Sub Boton_Click(Index As Integer)

    Select Case Index

        Case 0
            guardar

        Case 1
            Unload Me

        Case 2
            BuscaPedido

        Case 3
            cancelarcaptura
    End Select

End Sub

Private Sub ComboGrid_Click(Index As Integer)

    If vFilaValidacion = -1 Then
        TDBGrid1(0).ROW = vFilaActual
    Else
        TDBGrid1(0).ROW = vFilaValidacion
    End If

    With TDBGrid1(0).Splits(0)

        If ComboGrid(Index).ListIndex <> -1 Then
            If Index = 0 Then 'Motivo de falla de entrega
                .Columns(5).Text = ComboGrid(Index).Text
                .Columns(8).Text = ComboGrid(Index).ItemData(ComboGrid(Index).ListIndex)
            End If
        End If

    End With

End Sub

Private Sub ComboGrid_LostFocus(Index As Integer)
    vFilaValidacion = -1
End Sub

Private Sub ComboGrid_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If vFilaValidacion = -1 Then
        TDBGrid1(0).ROW = vFilaActual
    Else
        TDBGrid1(0).ROW = vFilaValidacion
    End If
    
    Select Case KeyCode

        Case 13 'Enter
            TDBGrid1(0).col = TDBGrid1(0).col + 1
            
            If ComboGrid(Index).Visible Then
                ComboGrid(Index).Visible = False
            End If

    End Select

End Sub

Private Sub DTPicker1_Change(Index As Integer)
    TDBGrid1(0).ROW = vFilaActual

    If Index = 0 Then 'Fecha Entrega
        TDBGrid1(0).Splits(0).Columns(0).Text = Format(DTPicker1(0).value, "dd/mm/yyyy")
    End If

End Sub

Private Sub DTPicker1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    TDBGrid1(0).ROW = vFilaActual
    
    Select Case KeyCode

        Case 13 'Enter
            TDBGrid1(0).col = TDBGrid1(0).col + 1
            
            If DTPicker1(Index).Visible Then
                DTPicker1(Index).Visible = False
            End If

    End Select

End Sub

Private Sub TDBGrid1_Scroll(Index As Integer, Cancel As Integer)

    If ComboGrid(0).Visible Then
        ComboGrid_KeyDown 0, 13, 0
    End If

    If DTPicker1(0).Visible Then
        DTPicker1_KeyDown 0, 13, 0
    End If

End Sub

Private Sub TDBGrid1_BeforeDelete(Index As Integer, Cancel As Integer)

    Dim nElementos
    
    '    If Len(TDBGrid1(Index).Splits(0).Columns(5).value) > 0 Then
    '        nElementos = UBound(aRegsEliminados) + 1
    '        ReDim Preserve aRegsEliminados(nElementos)
    '
    '        aRegsEliminados(nElementos) = TDBGrid1(Index).Splits(0).Columns(5).value
    '    End If
End Sub

Private Sub TDBGrid1_BeforeColUpdate(Index As Integer, _
                                     ByVal ColIndex As Integer, _
                                     OldValue As Variant, _
                                     Cancel As Integer)

    With TDBGrid1(Index).Splits(0)

        Select Case ColIndex
        
            Case 2 'Coordinado completo

                If TDBGrid1(Index).Columns(ColIndex).Text = -1 Then
                    .Columns(3).Text = ""
                End If

            Case 1, 3, 4 'Coordinado, Modelo, Clave Tela

                If ColIndex = 1 Then 'Coordinado
                    'Verifica que el Coordinado este incluido en el pedido
                    
                    XSQL = "Execute BuscarNoPedidoCoordModeloCveTela '" & Trim(T1(0).Text) & "', " & Trim(.Columns(ColIndex).Text) & ", '', ''"

                ElseIf ColIndex = 3 Then 'Modelo

                    'Si No esta seleccionada la casilla, entonces realiza el codigo
                    
                    If Not TDBGrid1(Index).Columns(2).Text = -1 Then
                    
                        'Verifica que el Coordinado haya sido capturado en el grid
                        
                        If Len(Trim(.Columns(1).Text)) <= 0 Then
                            MsgBox "Primero debes capturar el número de Coordinado ", Box_Exclamacion, "Validación de información"
                            
                            Cancel = 1
                            .Columns(ColIndex).value = OldValue
                            TDBGrid1(Index).col = 1

                            Exit Sub

                        End If
                        
                        'Verifica que el coordinado y el modelo de la prenda esten incluidos en el pedido
                        
                        XSQL = "Execute BuscarNoPedidoCoordModeloCveTela '" & Trim(T1(0).Text) & "', " & Trim(.Columns(1).Text) & ", '" & Trim(.Columns(ColIndex).Text) & "', ''"
                                               
                    End If

                ElseIf ColIndex = 4 Then 'CveTela
                    
                    'Verifica que el Coordinado de personal haya sido capturado en el grid
                    
                    If Len(Trim(.Columns(1).Text)) <= 0 Then
                        MsgBox "Primero debes capturar el número de Coordinado ", Box_Exclamacion, "Validación de información"
                        
                        Cancel = 1
                        .Columns(ColIndex).value = OldValue
                        TDBGrid1(Index).col = 1

                        Exit Sub

                    End If
                
                    'Si No esta seleccionada la casilla, entonces realiza el codigo
                    
                    If Not TDBGrid1(Index).Columns(2).Text = -1 Then
                    
                        'Verifica que el Modelo haya sido capturado en el grid
                        
                        If Len(Trim(.Columns(3).Text)) <= 0 Then
                            MsgBox "Primero debes capturar el modelo", Box_Exclamacion, "Validación de información"
    
                            Cancel = 1
                            .Columns(ColIndex).value = OldValue
                            TDBGrid1(Index).col = 3

                            Exit Sub

                        End If
                    End If
                    
                    XSQL = "Execute BuscarNoPedidoCoordModeloCveTela '" & Trim(T1(0).Text) & "', " & Trim(.Columns(1).Text) & ", '" & Trim(.Columns(3).Text) & "', '" & Trim(.Columns(ColIndex).Text) & "' "
                End If

                'Ejecuta el query previamente armado
                
                Error = False
                Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
                
                If mi_recordset.EOF Then

                    If ColIndex = 1 Then
                        MsgBox "El Coordinado ( " & Trim(.Columns(ColIndex).Text) & " ) " & "no se encuentra en el Pedido " & Trim(T1(0).Text), Box_Exclamacion, "Validación de información"
                    ElseIf ColIndex = 3 Then
                        MsgBox "El Modelo ( " & Trim(.Columns(ColIndex).Text) & " ) " & "no se encuentra en el Pedido " & Trim(T1(0).Text) & " del Coordinado " & Trim(.Columns(1).Text), Box_Exclamacion, "Validación de información"
                    ElseIf ColIndex = 4 Then
                        'Si No esta seleccionada la casilla, entonces realiza el codigo
                    
                        If Not TDBGrid1(Index).Columns(2).Text = -1 Then
                            MsgBox "La clave de tela ( " & Trim(.Columns(ColIndex).Text) & " ) " & "no se encuentra en el Pedido " & Trim(T1(0).Text) & " del Modelo " & Trim(.Columns(3).Text) & " del Coordinado " & Trim(.Columns(1).Text), Box_Exclamacion, "Validación de información"
                        Else
                            MsgBox "La clave de tela ( " & Trim(.Columns(ColIndex).Text) & " ) " & "no se encuentra en el Pedido " & Trim(T1(0).Text) & " del Coordinado " & Trim(.Columns(1).Text), Box_Exclamacion, "Validación de información"
                        End If
                    End If

                    Cancel = 1
                    .Columns(ColIndex).value = OldValue
                End If

        End Select

    End With

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    With TDBGrid1(Index)

        Select Case KeyCode

            Case 13 'Enter

                If .col = 1 Then 'Coordinado
                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar el número de coordinado", Box_Exclamacion, "Validación de columnas"

                        '.Columns(.col).Text = 0
                        Exit Sub

                    End If

                ElseIf .col = 3 Then 'Modelo

                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar el número de modelo", Box_Exclamacion, "Validación de columnas"

                        '.Columns(.col).Text = 0
                        Exit Sub

                    End If

                ElseIf .col = 4 Then 'Clave tela

                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar la clave de tela", Box_Exclamacion, "Validación de columnas"

                        '.Columns(.col).Text = 0
                        Exit Sub

                    End If

                ElseIf .col = 6 Then 'Cantidad

                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar la cantidad de prendas", Box_Exclamacion, "Validación de columnas"

                        '.Columns(.col).Text = 0
                        Exit Sub

                    End If
                
                End If
                
                If .col = 6 Then
                    SendKeys "{DOWN}", False
                    SendKeys "{HOME}", False
                ElseIf .col >= 0 Or .col <= 5 Then
                    .col = .col + 1
                End If

            Case 9 'TABULADOR

                If .col = 6 Then
                    SendKeys "{DOWN}", False
                    SendKeys "{HOME}", False
                End If
                
            Case 32 'Barra espacioadora

                If .col = 2 Then 'Coordinado completo
                    If .Columns(.col).Text = 0 Then
                        .Columns(.col).Text = -1
                        .col = 4
                    Else
                        .Columns(.col).Text = 0
                        .col = 3
                    End If
                End If

            Case 38, 40, 37, 39 'Abajo, Izquierda, Derecha, Arriba

            Case 46 'Del

        End Select

    End With

End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case TDBGrid1(Index).col

        Case 1, 3, 6 'Coordinado, Modelo, Cantidad

            If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then  'admite solo números, Back Space
                KeyAscii = Asc(Chr(KeyAscii))
            Else
                KeyAscii = 0
            End If

        Case 2 'Coordinado Completo

            If KeyAscii = 83 Or KeyAscii = 115 Or KeyAscii = 78 Or KeyAscii = 110 Or KeyAscii = 8 Then  'admite S, s, N, n, Back Space
                KeyAscii = Asc(UCase(Chr(KeyAscii)))
            Else
                KeyAscii = 0
            End If

        Case 4 'Clave Telas

            If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 8 Then 'admite números, letras, Back Space
                KeyAscii = Asc(UCase(Chr(KeyAscii)))
            Else
                KeyAscii = 0
            End If

    End Select
    
    'Si el pedido esta completo, NO se permite la captura del modelo de la prenda
    
    With TDBGrid1(Index)

        If Len(Trim(.Columns(2).Text)) > 0 Then
            If .col = 3 And .Columns(2).Text = -1 Then
                KeyAscii = 0
            End If
        End If

    End With

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)
    vFilaActual = TDBGrid1(0).ROW
  
    For xConta = ComboGrid.LBound To ComboGrid.UBound
        ComboGrid(xConta).Visible = False
    Next
  
    For xConta = DTPicker1.LBound To DTPicker1.UBound
        DTPicker1(xConta).Visible = False
    Next
  
    If TDBGrid1(0).col = 0 Then 'FechaEntrega
        If vOmitirControl Then
            'Esta trampa se hizo para evitar que se vea el control la primera vez que se muestra el formulario

            vOmitirControl = False
        Else
            Call MueveDtPicker(0) 'Fecha Entrega
        End If

    ElseIf TDBGrid1(0).col = 5 Then 'Motivo de falla de entrega
        Call MueveCombo(0)
    End If

End Sub

Private Sub T1_GotFocus(Index As Integer)

    With T1(Index)
        .SelStart = Len(.Text)
        .BackColor = FocoGanado
        .ForeColor = FocoGanadoLetra
    End With
    
    If Index = 0 Then
        T1(Index).Text = ""
    End If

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
            '            Select Case Index
            '                Case 0
            '                    T1(Index + 1).SetFocus
            '                Case 1
            '                    If (T1(0).Enabled) Then
            '                        T1(0).SetFocus
            '                    End If
            '            End Select
             
            If Index = 0 Then
                Boton_Click 2
            End If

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
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ReDim aRegsEliminados(0)
    
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    ConfiguraGrid 0, True, True, False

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
  
    If mi_conexion.State = 1 Then
        mi_conexion.Close
        Set mi_conexion = Nothing
    End If
  
    Set PedidosEntregadosP = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    vOmitirControl = True
    vFilaValidacion = -1
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    For xConta = ComboGrid.LBound To ComboGrid.UBound
        ComboGrid(xConta).Visible = False
    Next
    
    For xConta = DTPicker1.LBound To DTPicker1.UBound
        DTPicker1(xConta).Visible = False
    Next
    
    RecordsetDesconectado
    Set TDBGrid1(0).DataSource = mi_recordsetGrid
End Sub

Private Sub Controles1(Optional Activar As Boolean = True)

    For xConta = TDBGrid1.LBound To TDBGrid1.UBound
        TDBGrid1(xConta).Enabled = Activar
    Next
    
    Boton(0).Enabled = Activar
    Boton(3).Enabled = Activar
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub cancelarcaptura()
    ValoresIniciales 'Inicialización de variables
    Controles1 False 'Controles Principales
    
    T1(0).Enabled = True
    Boton(2).Enabled = True
    T1(0).SetFocus
End Sub

Private Sub BuscaPedido()

    If Len(Trim(T1(0).Text)) > 0 Then
        
        Error = False
        Call usersesion.Consulta("Execute VerificarPedidoCerradoTotalmente '" & Trim(T1(0).Text) & "'", mi_conexion, mi_recordset, Error, False)
    
        If Not mi_recordset.EOF Then
            MsgBox "No se puede realizar la captura de información debido a que el pedido ha sido cerrado totalmente", Box_Exclamacion, "Verificaciòn de pedido cerrado totalmente"
            Controles1 False
            T1(0).Text = ""
            T1(0).SetFocus

            Exit Sub

        Else
            Error = False
            Call usersesion.Consulta("Execute VerificarPedidoNoCerradoPorProd '" & Trim(T1(0).Text) & "'", mi_conexion, mi_recordset, Error, False)
        
            If mi_recordset.EOF Then
                MsgBox "No se puede realizar la captura de información debido a que el pedido NO ha sido cerrado por producción", Box_Exclamacion, "Verificaciòn de pedido cerrado por producción"

                Controles1 False
                T1(0).Text = ""
                T1(0).SetFocus

                Exit Sub

            Else
                T1(0).Enabled = False
                Boton(2).Enabled = False

                Consultar
                Controles1 True
            End If
            
        End If

    Else
        MsgBox "Debe capturar el No. de pedido", Box_Error, "Validación de captura"
        T1(0).Text = ""
        T1(0).SetFocus
    End If

End Sub

Private Sub Consultar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    Erase aRegsEliminados
    ReDim aRegsEliminados(0)

    'Crea un recordset desconectado que se vincularà con el grid
    
    RecordsetDesconectado
    
    'Muestra los registros en el grid

    Error = False
    Call usersesion.Consulta("Execute BuscarPedidosPendientes '" & Trim(T1(0).Text) & "'", mi_conexion, mi_recordset, Error, False)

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
    vTotalColumnasGrid = 9
    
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
        .Caption = "Fecha Entrega Parcial": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "FechaEntrega": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 10
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(1)
        .Caption = "Coordinado": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Coordinado": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 2
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(2)
        .Caption = "Coordinado Completo": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "CoordinadoCompleto": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 2:
        .ValueItems.Presentation = dbgCheckBox
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(3)
        .Caption = "Modelo": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Modelo": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 6
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(4)
        .Caption = "Clave Tela": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "CveTela": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 10
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(5)
        .Caption = "Motivo": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "FallaEntrega": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(6)
        .Caption = "Cantidad": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Cantidad": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 3
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(7)
        .Caption = "ID": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "ID": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 50
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(8)
        .Caption = "FallaEntregaId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "FallaEntregaId": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 50
    End With

    '**********************************************************************************************************
    'Llena los combos que se utilizaran en el grid
    
    Call LlenaComboGrid(0) 'Motivos de falla de entrega
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "ConfiguraGrid"
    Err.Clear
End Sub

Private Sub RecordsetDesconectado()
    Set mi_recordsetGrid = New ADODB.Recordset
    
    'Define los campos utilizado en el recordset desconectado
        
    With mi_recordsetGrid.Fields
        .Append "FechaEntrega", adBSTR
        .Append "Coordinado", adBSTR
        .Append "CoordinadoCompleto", adBSTR
        .Append "Modelo", adBSTR
        .Append "CveTela", adBSTR
        .Append "FallaEntrega", adBSTR
        .Append "Cantidad", adBSTR
        .Append "ID", adBSTR
        .Append "FallaEntregaId", adBSTR
    End With
    
    'Abre el recordset desconectado

    mi_recordsetGrid.Open
End Sub

Private Sub NuevainformacionGrid()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    mi_recordsetGrid.AddNew Array("FechaEntrega", "Coordinado", "CoordinadoCompleto", "Modelo", "CveTela", "FallaEntrega", "Cantidad", "FallaEntregaId"), Array(Format(Now(), "dd/mm/yyyy"), "", "0", "", "", "", "", "0")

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
                'mi_recordsetGrid.AddNew Array("FechaEntrega", "Coordinado", "CoordinadoCompleto", "Modelo", "CveTela", "FallaEntrega", "Cantidad", "ID", "FallaEntregaId"), _
                 Array(Format(.Fields("FechaEntrega"), "dd/mm/yyyy"), IIf(.Fields("Coordinado") = 1, -1, .Fields("Coordinado")), .Fields("CoordinadoCompleto"), .Fields("Modelo"), .Fields("CveTela"), .Fields("FallaEntrega"), .Fields("Cantidad"), .Fields("PedidoPendienteId"), .Fields("FallaEntregaId"))
                
                mi_recordsetGrid.AddNew Array("FechaEntrega", "Coordinado", "CoordinadoCompleto", "Modelo", "CveTela", "FallaEntrega", "Cantidad", "ID", "FallaEntregaId"), Array(Format(.Fields("FechaEntrega"), "dd/mm/yyyy"), .Fields("Coordinado"), .Fields("CoordinadoCompleto"), .Fields("Modelo"), .Fields("CveTela"), .Fields("FallaEntrega"), .Fields("Cantidad"), .Fields("PedidoPendienteId"), .Fields("FallaEntregaId"))
                
                .MoveNext
            Loop

        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "MuestraInformacionGrid"
    Err.Clear
End Sub

Private Sub guardar()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    TDBGrid1_Scroll 0, 0 'Permite ocultar los controles adicionales del grid
    
    If Not ValidaCampos Then

        Exit Sub

    End If

    registro = GuardarGrid

    If registro > 0 Then
        MsgBox "Se han guardado correctamente los registros", Box_Informacion
    End If

    Consultar
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Pedidos Entregados Parcialmente"
    Err.Clear
End Sub

Private Function GuardarGrid() As Integer

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    '***************************************************************************************************
    '***************************************************************************************************

    'Edita o agrega registros en la tabla TPedidosPendientes

    registro = 0
    
    With mi_recordsetGrid
        .MoveFirst

        Do While Not .EOF

            If Len(.Fields("ID")) > 0 Then 'Edita el registro
                xQuery = "Execute ActualizarPedidoParcialmente "
                xQuery = xQuery & "" & Trim(.Fields("ID")) & ","
                xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
                xQuery = xQuery & "'" & Format(Trim(.Fields("FechaEntrega")), "yyyymmdd") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Coordinado"))) > 0, Trim(.Fields("Coordinado")), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CoordinadoCompleto"))) > 0, Trim(.Fields("CoordinadoCompleto")), 0) & ","
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("Modelo"))) > 0, Trim(.Fields("Modelo")), "") & "',"
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("CveTela"))) > 0, Trim(.Fields("CveTela")), "") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("FallaEntregaId"))) > 0, Trim(.Fields("FallaEntregaId")), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Cantidad"))) > 0, Trim(.Fields("Cantidad")), 0) & ","
                xQuery = xQuery & "'" & oUsuario.Usuario & "'"
                
                Error = False
                '                registro = 0
                Set mi_comando = Nothing
                Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            Else 'Agrega el registro
                xQuery = "Execute AgregarPedidoParcialmente "
                xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
                xQuery = xQuery & "'" & Format(Trim(.Fields("FechaEntrega")), "yyyymmdd") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Coordinado"))) > 0, Trim(.Fields("Coordinado")), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("CoordinadoCompleto"))) > 0, Trim(.Fields("CoordinadoCompleto")), 0) & ","
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("Modelo"))) > 0, Trim(.Fields("Modelo")), "") & "',"
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("CveTela"))) > 0, Trim(.Fields("CveTela")), "") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("FallaEntregaId"))) > 0, Trim(.Fields("FallaEntregaId")), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Cantidad"))) > 0, Trim(.Fields("Cantidad")), 0) & ","
                xQuery = xQuery & "'" & oUsuario.Usuario & "'"

                Error = False
                '                registro = 0
                Set mi_comando = Nothing
                Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            End If

            .MoveNext
        Loop

    End With

    GuardarGrid = registro

    '***************************************************************************************************
    '***************************************************************************************************

    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información Grid"
    Err.Clear
    GuardarGrid = registro
End Function

Private Function ValidaCampos() As Boolean

    Dim xMsjValidacion As String

    xMsjValidacion = ""

    'Verifica que los registros del grid tengan capturada información

    With mi_recordsetGrid
        .MoveFirst

        Do While Not .EOF
            vFilaValidacion = TDBGrid1(0).ROW
            
            If Len(Trim$(.Fields("Coordinado"))) <= 0 Then 'Coordinado
                xMsjValidacion = "Falta capturar el número de coordinado"
                TDBGrid1(0).col = 1
                GoTo salto
            End If

            '            If Len(Trim$(.Fields("Modelo"))) <= 0 Then 'modelo
            '                xMsjValidacion = "Falta capturar el modelo de la prenda"
            '                TDBGrid1(0).col = 3
            '                GoTo salto
            '            End If
            If Len(Trim$(.Fields("CveTela"))) <= 0 Then 'Clave tela
                xMsjValidacion = "Falta capturar la clave de tela"
                TDBGrid1(0).col = 4
                GoTo salto
            End If

            If .Fields("FallaEntregaId") = 0 Then 'Motivo falla entrega
                xMsjValidacion = "Falta capturar el motivo de falla de entrega"
                TDBGrid1(0).col = 5
                Call MueveCombo(0)
                GoTo salto
            End If

            If Len(Trim$(.Fields("Cantidad"))) <= 0 Then 'Cantidad
                xMsjValidacion = "Falta capturar la cantidad de prendas"
                TDBGrid1(0).col = 6
                GoTo salto
            End If
            
            .MoveNext
        Loop
        
        vFilaValidacion = -1
    End With

    '    'Valida la información del formulario
    '
    '    If Len(Trim(T2(0).Text)) <= 0 Then
    '        xMsjValidacion = "Información Requerida para la cotización: " & Chr(10) & Chr(10) & "% Anticipo"
    '        If T2(0).Enabled Then
    '            T2_GotFocus 0
    '            T2(0).SetFocus
    '        End If
    '    End If
    
salto:

    If xMsjValidacion = "" Then
        ValidaCampos = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCampos = False
    End If

End Function

Private Sub LlenaComboGrid(pIndex As Integer)

    If pIndex = 0 Then 'Motivos de fallas de entrega
        xQuery = "Execute ComboFallasEntrega"
    End If

    With ComboGrid(pIndex)
        .Clear
        
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        Do While Not mi_recordset.EOF
            .AddItem Trim$(mi_recordset.Fields("Descripcion"))
            .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

            mi_recordset.MoveNext
        Loop

    End With

End Sub

Private Sub MueveCombo(pIndex As Integer)

    With TDBGrid1(0)

        If .ROW <> -1 Then
            ComboGrid(pIndex).Top = .RowTop(.ROW) + .Top + 25
        End If
    
        ComboGrid(pIndex).Left = .Splits(0).Columns(.col).Left + .Left + 25
        ComboGrid(pIndex).Width = .Splits(0).Columns(.col).Width
        ComboGrid(pIndex).Visible = True
        
        If pIndex = 0 Then
            If Len(Trim$(.Splits(0).Columns(.col).Text)) <= 0 Then
                ComboGrid(pIndex).Text = "Sin Definir"
                .Splits(0).Columns(8).Text = 0
            Else
                ComboGrid(pIndex).Text = Trim$(.Splits(0).Columns(.col).Text)
            End If
        End If
        
        ComboGrid(pIndex).SetFocus
    End With

End Sub

Private Sub MueveDtPicker(pIndex As Integer)

    With TDBGrid1(0)

        If .ROW <> -1 Then
            DTPicker1(pIndex).Top = .RowTop(.ROW) + .Top + 25
        End If
    
        DTPicker1(pIndex).Left = .Splits(0).Columns(.col).Left + .Left + 25
        DTPicker1(pIndex).Width = .Splits(0).Columns(.col).Width
        DTPicker1(pIndex).Visible = True
        
        If pIndex = 0 Then
            If Len(Trim$(.Splits(0).Columns(.col).Text)) <= 0 Then
                DTPicker1(pIndex).value = Format(Now(), "dd/mm/yyyy")
            Else
                DTPicker1(pIndex).value = Format(Trim$(.Splits(0).Columns(.col).Text), "dd/mm/yyyy")
            End If
        End If
        
        DTPicker1(pIndex).SetFocus
    End With

End Sub

