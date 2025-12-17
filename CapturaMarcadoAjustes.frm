VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form CapturaMarcadoAjustes 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7965
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   11250
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   7965
   ScaleWidth      =   11250
   StartUpPosition =   2  'CenterScreen
   Begin VB.ComboBox combo1 
      BackColor       =   &H00E0D3C5&
      Height          =   315
      Index           =   0
      ItemData        =   "CapturaMarcadoAjustes.frx":0000
      Left            =   5820
      List            =   "CapturaMarcadoAjustes.frx":0002
      TabIndex        =   5
      Top             =   900
      Width           =   4935
   End
   Begin VB.ComboBox ComboGrid 
      Height          =   315
      Index           =   1
      Left            =   9540
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   7440
      Visible         =   0   'False
      Width           =   1605
   End
   Begin MSComCtl2.DTPicker DTPicker1 
      Height          =   315
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   7020
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   556
      _Version        =   393216
      CustomFormat    =   "dd/MM/yyyy"
      Format          =   162529283
      CurrentDate     =   41023
   End
   Begin VB.ComboBox ComboGrid 
      Height          =   315
      Index           =   0
      Left            =   9540
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   7020
      Visible         =   0   'False
      Width           =   1605
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cancelar"
      Height          =   735
      Index           =   3
      Left            =   4991
      MouseIcon       =   "CapturaMarcadoAjustes.frx":0004
      MousePointer    =   99  'Custom
      Picture         =   "CapturaMarcadoAjustes.frx":030E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   7080
      Width           =   1215
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Buscar"
      Height          =   615
      Index           =   2
      Left            =   2820
      MouseIcon       =   "CapturaMarcadoAjustes.frx":0FD8
      MousePointer    =   99  'Custom
      Picture         =   "CapturaMarcadoAjustes.frx":12E2
      Style           =   1  'Graphical
      TabIndex        =   11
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
      Left            =   7226
      MouseIcon       =   "CapturaMarcadoAjustes.frx":166C
      MousePointer    =   99  'Custom
      Picture         =   "CapturaMarcadoAjustes.frx":1976
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   3169
      MouseIcon       =   "CapturaMarcadoAjustes.frx":2640
      MousePointer    =   99  'Custom
      Picture         =   "CapturaMarcadoAjustes.frx":294A
      Style           =   1  'Graphical
      TabIndex        =   6
      Top             =   7080
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   9000
      OleObjectBlob   =   "CapturaMarcadoAjustes.frx":3614
      Top             =   7020
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   5400
      Index           =   0
      Left            =   120
      TabIndex        =   4
      Top             =   1440
      Width           =   10995
      _ExtentX        =   19394
      _ExtentY        =   9525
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
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Cliente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000000&
      Height          =   195
      Left            =   5040
      TabIndex        =   12
      Top             =   960
      Width           =   600
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Marcado de Ajustes"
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
      TabIndex        =   10
      Top             =   120
      Width           =   11055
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
      TabIndex        =   9
      Top             =   780
      Width           =   2295
   End
End
Attribute VB_Name = "CapturaMarcadoAjustes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CapturaMarcadoAjustes
' Desarrollador ------ : Rogelio Maldonado Cortés
' Fecha Creación ----- : 29/04/2012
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

Dim usersesion As New Procesos
Dim mi_conexion As ADODB.Connection
Dim mi_recordset As ADODB.Recordset
Dim mi_recordsetGrid As ADODB.Recordset
Dim mi_recordsetGridResp As ADODB.Recordset
Dim Query As String
Dim mi_comando As Command
Dim Error As Boolean
Dim registro As Integer

Dim xConta As Integer
Dim XEmpresaId   As Integer
Dim aRegsEliminados() As Integer
Dim vFilaActual As Integer
Dim vColumnaActual As Integer
Dim vOmitirControl As Boolean
Dim vClienteId   As Integer
Dim vFilaValidacion As Integer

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

Private Sub combo1_Click(Index As Integer)
    If Index = 0 Then
        vClienteId = combo1(Index).ItemData(combo1(Index).ListIndex)
    End If
End Sub

Private Sub combo1_KeyPress(Index As Integer, KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub ComboGrid_Click(Index As Integer)
    If vFilaValidacion = -1 Then
        TDBGrid1(0).ROW = vFilaActual
    Else
        TDBGrid1(0).ROW = vFilaValidacion
    End If

    With TDBGrid1(0).Splits(0)

        If ComboGrid(Index).ListIndex <> -1 Then
            If Index = 0 Then 'Tipo de Ajustes
                .Columns(4).Text = ComboGrid(Index).Text
                .Columns(8).Text = ComboGrid(Index).ItemData(ComboGrid(Index).ListIndex)
            ElseIf Index = 1 Then 'Sastres
                .Columns(6).Text = ComboGrid(Index).Text
                .Columns(9).Text = ComboGrid(Index).ItemData(ComboGrid(Index).ListIndex)
            End If
        End If

    End With
End Sub

Private Sub ComboGrid_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If vFilaValidacion = -1 Then
        TDBGrid1(0).ROW = vFilaActual
    Else
        TDBGrid1(0).ROW = vFilaValidacion
    End If
    
    Select Case KeyCode

        Case 13 'Enter
            If TDBGrid1(0).col = 6 Then
                SendKeys "{DOWN}", False
                SendKeys "{HOME}", False
            Else
                TDBGrid1(0).col = TDBGrid1(0).col + 1
            End If
            
            If ComboGrid(Index).Visible Then
                ComboGrid(Index).Visible = False
            End If
    End Select
End Sub

Private Sub ComboGrid_LostFocus(Index As Integer)
    vFilaValidacion = -1
End Sub

Private Sub DTPicker1_Change(Index As Integer)
    TDBGrid1(0).ROW = vFilaActual

    If Index = 0 Then 'Marcado Fecha
        TDBGrid1(0).Splits(0).Columns(5).Text = Format(DTPicker1(0).value, "dd/mm/yyyy")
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
    
    ElseIf ComboGrid(1).Visible Then
        ComboGrid_KeyDown 1, 13, 0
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

Private Sub TDBGrid1_BeforeColUpdate(Index As Integer, ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    With TDBGrid1(Index).Splits(0)
        Select Case ColIndex
            Case 1, 2 'Tipo Prenda, Clave tela
                If ColIndex = 1 Then
                    XSQL = "Execute BuscarTipoPrenda '" & IIf(Trim(.Columns(ColIndex).Text) = "PANTALON", Replace(Trim(.Columns(ColIndex).Text), "O", "Ó"), Trim(.Columns(ColIndex).Text)) & "'"
                    
                ElseIf ColIndex = 2 Then
                    XSQL = "Execute BuscarClaveTela '" & Trim(.Columns(ColIndex).Text) & "'"
                    
                End If
        
                Error = False
                Call usersesion.Consulta(XSQL, mi_conexion, mi_recordset, Error, False)
        
                If mi_recordset.EOF Then
                    If ColIndex = 1 Then
                        MsgBox "El tipo de prenda ( " & Trim(.Columns(ColIndex).Text) & " ) " & _
                        "no existe en el catálogo de prendas", Box_Exclamacion, "Validación de información"
                    ElseIf ColIndex = 2 Then
                        MsgBox "La clave de tela ( " & Trim(.Columns(ColIndex).Text) & " ) " & _
                        "no existe en el catálogo de telas", Box_Exclamacion, "Validación de información"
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
                If .col = 0 Then 'Folio
                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar el número de folio", Box_Exclamacion, "Validación de columnas"
                        '.Columns(.col).Text = 0
                        Exit Sub
                    End If
                ElseIf .col = 1 Then 'Tipo Prenda
                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar el tipo de prenda", Box_Exclamacion, "Validación de columnas"
                        '.Columns(.col).Text = 0
                        Exit Sub
                    End If
                ElseIf .col = 2 Then 'Clave tela
                    If Len(Trim$(.Columns(.col).Text)) <= 0 Then
                        MsgBox "Debe capturar la clave de tela", Box_Exclamacion, "Validación de columnas"
                        '.Columns(.col).Text = 0
                        Exit Sub
                    End If
                ElseIf .col = 3 Then 'Cantidad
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
            
            Case 38, 40, 37, 39 'Abajo, Izquierda, Derecha, Arriba

            Case 46 'Del

        End Select

    End With

End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)
    Select Case TDBGrid1(Index).col
        Case 0, 3 'Folio, Cantidad
            If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii = 8) Then  'admite solo números, Back Space
                KeyAscii = Asc(Chr(KeyAscii))
            Else
                KeyAscii = 0
            End If
        Case 1 'Tipo Prendas
            If (KeyAscii >= 65 And KeyAscii <= 90) Or (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 8 Then 'admite letras, Back Space
                KeyAscii = Asc(UCase(Chr(KeyAscii)))
            Else
                KeyAscii = 0
            End If
        Case 2 'Clave Telas
            If (KeyAscii >= 48 And KeyAscii <= 57) Or (KeyAscii >= 65 And KeyAscii <= 90) Or _
            (KeyAscii >= 97 And KeyAscii <= 122) Or KeyAscii = 8 Then 'admite números, letras, Back Space
                KeyAscii = Asc(UCase(Chr(KeyAscii)))
            Else
                KeyAscii = 0
            End If
    End Select
End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, LastRow As Variant, ByVal LastCol As Integer)
    vFilaActual = TDBGrid1(0).ROW
  
    For xConta = ComboGrid.LBound To ComboGrid.UBound
        ComboGrid(xConta).Visible = False
    Next
  
    For xConta = DTPicker1.LBound To DTPicker1.UBound
        DTPicker1(xConta).Visible = False
    Next
  
    If TDBGrid1(0).col = 5 Then 'Marcado Fecha
        If vOmitirControl Then
            'Esta trampa se hizo para evitar que se vea el control la primera vez que se muestra el formulario

            vOmitirControl = False
        Else
            Call MueveDtPicker(0) 'Marcado Fecha
        End If
    ElseIf TDBGrid1(0).col = 4 Then 'Tipos de Ajustes
        Call MueveCombo(0)
    ElseIf TDBGrid1(0).col = 6 Then 'Sastres
        Call MueveCombo(1)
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
    LlenaCombo1 0
    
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
  
    Set CapturaMarcadoAjustes = Nothing 'Quita el formulario de la memoria  'ROGELIO
    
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
    vClienteId = 0
    vFilaValidacion = -1
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next
    
    For xConta = ComboGrid.LBound To ComboGrid.UBound 'ComboGrid
        ComboGrid(xConta).Visible = False
    Next
    
    For xConta = combo1.LBound To combo1.UBound 'Combo1
        combo1(xConta).Text = "Sin Definir"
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
    
    For xConta = combo1.LBound To combo1.UBound 'Combo1
           combo1(xConta).Enabled = Activar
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
            MsgBox "No se puede realizar la captura de información debido a que el pedido ha sido cerrado totalmente", Box_Exclamacion, "Verificación de pedido cerrado totalmente"
            Controles1 False
            T1(0).Text = ""
            T1(0).SetFocus
            Exit Sub
        Else
            Error = False
            Call usersesion.Consulta("Execute VerificarPedidoNoCerradoPorProd '" & Trim(T1(0).Text) & "'", mi_conexion, mi_recordset, Error, False)
        
            If mi_recordset.EOF Then
                MsgBox "No se puede realizar la captura de información debido a que el pedido NO ha sido cerrado por producción", Box_Exclamacion, "Verificación de pedido cerrado por producción"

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
    Call usersesion.Consulta("Execute BuscarPedidosMarcadoAjustes '" & Trim(T1(0).Text) & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        If Not .EOF Then
            vClienteId = mi_recordset.Fields("ClienteId")
            combo1(0).Text = mi_recordset.Fields("NomCliente")
            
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

Private Sub ConfiguraGrid(pIndice As Integer, Optional pNuevo As Boolean = True, Optional pModificar As Boolean = True, Optional pEliminar As Boolean = True)
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If
    
    Dim vTotalColumnsSplit0 As Integer
    Dim vTotalColumnasGrid As Integer
    
    'Indica cuantas columnas serán utilizadas en el split 0
    
    vTotalColumnsSplit0 = 1
    vTotalColumnasGrid = 10
    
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
        
        Dim c As TrueOleDBGrid70.Column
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
        .Caption = "Folio": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Folio": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 3
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(1)
        .Caption = "Prenda": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "TipoPrenda": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(2)
        .Caption = "Clave Tela": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "CveTela": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 10 ': .ValueItems.Presentation = dbgCheckBox
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(3)
        .Caption = "Cantidad": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "Cantidad": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 3
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(4)
        .Caption = "Tipo de Ajuste": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "TipoAjuste": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1500: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(5)
        .Caption = "Marcado Fecha": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "MarcadoFecha": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 10
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(6)
        .Caption = "Sastre": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "NomSastre": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = "": .Visible = True: .Locked = False: .DataWidth = 50
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(7)
        .Caption = "ID": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "ID": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 50
    End With
    
    With TDBGrid1(pIndice).Splits(0).Columns(8)
        .Caption = "TipoAjusteId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "TipoAjusteId": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 50
    End With

    With TDBGrid1(pIndice).Splits(0).Columns(9)
        .Caption = "SastreId": .HeadAlignment = dbgCenter: .HeadingStyle.VerticalAlignment = dbgVertCenter
        .DataField = "SastreId": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "": .Visible = False: .Locked = False: .DataWidth = 50
    End With

    '**********************************************************************************************************
    'Llena los combos que se utilizaran en el grid
    
    Call LlenaComboGrid(0) 'Tipo de Ajustes
    Call LlenaComboGrid(1) 'Sastres
    
    Exit Sub
EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "ConfiguraGrid"
    Err.Clear
End Sub

Private Sub RecordsetDesconectado()
    Set mi_recordsetGrid = New ADODB.Recordset
    
    'Define los campos utilizado en el recordset desconectado
        
    With mi_recordsetGrid.Fields
        .Append "Folio", adBSTR
        .Append "TipoPrenda", adBSTR
        .Append "CveTela", adBSTR
        .Append "Cantidad", adBSTR
        .Append "TipoAjuste", adBSTR
        .Append "MarcadoFecha", adBSTR
        .Append "NomSastre", adBSTR
        .Append "ID", adBSTR
        .Append "TipoAjusteId", adBSTR
        .Append "SastreId", adBSTR
    End With
    
    'Abre el recordset desconectado

    mi_recordsetGrid.Open
End Sub

Private Sub NuevainformacionGrid()
    If CompruebaError Then
        On Error GoTo EtiquetaError
    End If

    mi_recordsetGrid.AddNew Array("Folio", "TipoPrenda", "CveTela", "Cantidad", "TipoAjuste", "MarcadoFecha", "NomSastre", "TipoAjusteId", "SastreId"), _
    Array("0", "", "", "0", "", Format(Now(), "dd/mm/yyyy"), "", "0", "0")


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
                mi_recordsetGrid.AddNew Array("Folio", "TipoPrenda", "CveTela", "Cantidad", "TipoAjuste", "MarcadoFecha", "NomSastre", "ID", "TipoAjusteId", "SastreId"), _
                Array(.Fields("Folio"), .Fields("TipoPrenda"), .Fields("CveTela"), .Fields("Cantidad"), .Fields("TipoAjuste"), Format(.Fields("MarcadoFecha"), "dd/mm/yyyy"), .Fields("NomSastre"), .Fields("MarcadoAjusteId"), .Fields("TipoAjusteId"), .Fields("SastreId"))
                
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

    'Edita o agrega registros en la tabla TMarcadoAjustes

    registro = 0
    
    With mi_recordsetGrid
        .MoveFirst

        Do While Not .EOF

            If Len(.Fields("ID")) > 0 Then 'Edita el registro
                xQuery = "Execute ActualizarPedidoMarcadoAjustes "
                xQuery = xQuery & "" & Trim(.Fields("ID")) & ","
                xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(vClienteId)) > 0, Trim(vClienteId), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Folio"))) > 0, Trim(.Fields("Folio")), 0) & ","
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("TipoPrenda"))) > 0, Trim(.Fields("TipoPrenda")), "") & "',"
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("CveTela"))) > 0, Trim(.Fields("CveTela")), "") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Cantidad"))) > 0, Trim(.Fields("Cantidad")), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("TipoAjusteId"))) > 0, Trim(.Fields("TipoAjusteId")), 0) & ","
                xQuery = xQuery & "'" & Format(Trim(.Fields("MarcadoFecha")), "yyyymmdd") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("SastreId"))) > 0, Trim(.Fields("SastreId")), 0) & ","
                xQuery = xQuery & "'" & oUsuario.Usuario & "'"
                
                Error = False
                Set mi_comando = Nothing
                Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            Else 'Agrega el registro
                xQuery = "Execute AgregarPedidoMarcadoAjustes "
                xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(vClienteId)) > 0, Trim(vClienteId), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Folio"))) > 0, Trim(.Fields("Folio")), 0) & ","
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("TipoPrenda"))) > 0, Trim(.Fields("TipoPrenda")), "") & "',"
                xQuery = xQuery & "'" & IIf(Len(Trim(.Fields("CveTela"))) > 0, Trim(.Fields("CveTela")), "") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("Cantidad"))) > 0, Trim(.Fields("Cantidad")), 0) & ","
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("TipoAjusteId"))) > 0, Trim(.Fields("TipoAjusteId")), 0) & ","
                xQuery = xQuery & "'" & Format(Trim(.Fields("MarcadoFecha")), "yyyymmdd") & "',"
                xQuery = xQuery & "" & IIf(Len(Trim(.Fields("SastreId"))) > 0, Trim(.Fields("SastreId")), 0) & ","
                xQuery = xQuery & "'" & oUsuario.Usuario & "'"
                
                Error = False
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
    
    'Valida que el Cliente tenga información
    
    If (Len(Trim(combo1(0).Text)) <= 0) Or (LCase(Trim(combo1(0).Text)) = "sin definir") Then
       xMsjValidacion = "Información Requerida en el cliente "
       combo1(0).SetFocus
       GoTo salto
    End If
    

    'Verifica que los registros del grid tengan capturada información

    With mi_recordsetGrid
        .MoveFirst

        Do While Not .EOF
            vFilaValidacion = TDBGrid1(0).ROW
            
            If Len(Trim$(.Fields("Folio"))) <= 0 Then 'Folio
                xMsjValidacion = "Falta capturar el número de folio"
                TDBGrid1(0).col = 0
                GoTo salto
            End If
            If Len(Trim$(.Fields("TipoPrenda"))) <= 0 Then 'Tipo Prenda
                xMsjValidacion = "Falta capturar el tipo de prenda"
                TDBGrid1(0).col = 1
                GoTo salto
            End If
            If Len(Trim$(.Fields("CveTela"))) <= 0 Then 'Clave tela
                xMsjValidacion = "Falta capturar la clave de tela"
                TDBGrid1(0).col = 2
                GoTo salto
            End If
            If Len(Trim$(.Fields("Cantidad"))) <= 0 Then 'Cantidad
                xMsjValidacion = "Falta capturar la cantidad de prendas"
                TDBGrid1(0).col = 3
                GoTo salto
            End If
            If .Fields("TipoAjusteId") = 0 Then 'Tipo de Ajuste
                xMsjValidacion = "Falta capturar el tipo de ajuste"
                TDBGrid1(0).col = 4
                Call MueveCombo(0)
                GoTo salto
            End If
            If .Fields("SastreId") = 0 Then 'Sastre
                xMsjValidacion = "Falta capturar el nombre del sastre"
                TDBGrid1(0).col = 6
                Call MueveCombo(1)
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

    If pIndex = 0 Then 'Tipo de Ajustes
        xQuery = "Execute ComboTipoAjustes"
    ElseIf pIndex = 1 Then 'Sastres
        xQuery = "Execute ComboSastres"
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

Private Sub LlenaCombo1(pIndice As Integer)

    If pIndice = 0 Then 'Clientes
        vClienteId = 0
        xQuery = "Execute ComboClientes"
    End If

    
    With combo1(pIndice)
        .Clear

        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        .Text = "Sin Definir"

        .AddItem "Sin Definir"
        .ItemData(.NewIndex) = 0
        
        If Not mi_recordset.EOF Then

            Do While Not mi_recordset.EOF
                .AddItem Trim$(mi_recordset.Fields("Descripcion"))
                .ItemData(.NewIndex) = mi_recordset.Fields("CampoId")

                mi_recordset.MoveNext
            Loop

        End If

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
        
        If pIndex = 0 Then 'Tipo de Ajustes
            If Len(Trim$(.Splits(0).Columns(.col).Text)) <= 0 Then
                ComboGrid(pIndex).Text = "Sin Definir"
                .Splits(0).Columns(8).Text = 0
            Else
                ComboGrid(pIndex).Text = Trim$(.Splits(0).Columns(.col).Text)
            End If
        
        ElseIf pIndex = 1 Then 'Sastres
            If Len(Trim$(.Splits(0).Columns(.col).Text)) <= 0 Then
                ComboGrid(pIndex).Text = "Sin Definir"
                .Splits(0).Columns(9).Text = 0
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

