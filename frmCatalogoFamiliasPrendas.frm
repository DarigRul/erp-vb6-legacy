VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form frmCatalogoFamiliasPrendas 
   Caption         =   "Listado de Familias de Prendas"
   ClientHeight    =   5865
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11250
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
   ScaleHeight     =   5865
   ScaleWidth      =   11250
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Eliminar"
      Height          =   735
      Left            =   6510
      MouseIcon       =   "frmCatalogoFamiliasPrendas.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "frmCatalogoFamiliasPrendas.frx":0CCA
      Style           =   1  'Graphical
      TabIndex        =   7
      ToolTipText     =   "Eliminar un Registro"
      Top             =   4920
      Width           =   855
   End
   Begin VB.CommandButton cmdAccion 
      BackColor       =   &H00C8BDA8&
      Caption         =   "Editar"
      Height          =   735
      Index           =   1
      Left            =   4740
      MouseIcon       =   "frmCatalogoFamiliasPrendas.frx":1994
      MousePointer    =   99  'Custom
      Picture         =   "frmCatalogoFamiliasPrendas.frx":1C9E
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Modificar el Registro"
      Top             =   4920
      Width           =   735
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Height          =   3345
      Left            =   330
      TabIndex        =   5
      Top             =   1290
      Width           =   10635
      _ExtentX        =   18759
      _ExtentY        =   5900
      _LayoutType     =   0
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).DataField=   ""
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   2
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14215660
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=2"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   3
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=Tahoma"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      DefColWidth     =   0
      HeadLines       =   1
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   14215660
      RowDividerColor =   14215660
      RowSubDividerColor=   14215660
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=Tahoma"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(7)   =   ":id=1,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(8)   =   ":id=1,.fontname=Tahoma"
      _StyleDefs(9)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(10)  =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(11)  =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(12)  =   ":id=2,.fontname=Tahoma"
      _StyleDefs(13)  =   "FooterStyle:id=3,.parent=1,.namedParent=35,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(14)  =   ":id=3,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(15)  =   ":id=3,.fontname=Tahoma"
      _StyleDefs(16)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(17)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(18)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(19)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(20)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(21)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(22)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(23)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
      _StyleDefs(44)  =   "Named:id=33:Normal"
      _StyleDefs(45)  =   ":id=33,.parent=0"
      _StyleDefs(46)  =   "Named:id=34:Heading"
      _StyleDefs(47)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(48)  =   ":id=34,.wraptext=-1"
      _StyleDefs(49)  =   "Named:id=35:Footing"
      _StyleDefs(50)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(51)  =   "Named:id=36:Selected"
      _StyleDefs(52)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(53)  =   "Named:id=37:Caption"
      _StyleDefs(54)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(55)  =   "Named:id=38:HighlightRow"
      _StyleDefs(56)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(57)  =   "Named:id=39:EvenRow"
      _StyleDefs(58)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(59)  =   "Named:id=40:OddRow"
      _StyleDefs(60)  =   ":id=40,.parent=33"
      _StyleDefs(61)  =   "Named:id=41:RecordSelector"
      _StyleDefs(62)  =   ":id=41,.parent=34"
      _StyleDefs(63)  =   "Named:id=42:FilterBar"
      _StyleDefs(64)  =   ":id=42,.parent=33"
   End
   Begin VB.TextBox txtDescripcion 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      Left            =   2520
      TabIndex        =   4
      Top             =   840
      Width           =   2475
   End
   Begin ACTIVESKINLibCtl.SkinLabel lblClave 
      Height          =   285
      Left            =   330
      OleObjectBlob   =   "frmCatalogoFamiliasPrendas.frx":20F3
      TabIndex        =   3
      Top             =   870
      Width           =   2145
   End
   Begin VB.CommandButton cmdAccion 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Consultar"
      Height          =   735
      Index           =   0
      Left            =   3840
      MouseIcon       =   "frmCatalogoFamiliasPrendas.frx":2177
      MousePointer    =   99  'Custom
      Picture         =   "frmCatalogoFamiliasPrendas.frx":2481
      Style           =   1  'Graphical
      TabIndex        =   2
      ToolTipText     =   "Consultar Factura"
      Top             =   4920
      Width           =   825
   End
   Begin VB.CommandButton cmdAccion 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Nuevo"
      Height          =   735
      Index           =   2
      Left            =   5550
      MouseIcon       =   "frmCatalogoFamiliasPrendas.frx":314B
      MousePointer    =   99  'Custom
      Picture         =   "frmCatalogoFamiliasPrendas.frx":3455
      Style           =   1  'Graphical
      TabIndex        =   1
      ToolTipText     =   "Nueva Factura"
      Top             =   4920
      Width           =   855
   End
   Begin VB.CommandButton cmdSalir 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Left            =   10020
      MouseIcon       =   "frmCatalogoFamiliasPrendas.frx":411F
      MousePointer    =   99  'Custom
      Picture         =   "frmCatalogoFamiliasPrendas.frx":4429
      Style           =   1  'Graphical
      TabIndex        =   0
      ToolTipText     =   "Cerrar la ventana"
      Top             =   4890
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   390
      OleObjectBlob   =   "frmCatalogoFamiliasPrendas.frx":50F3
      Top             =   5040
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Catálogo de Familias de Prendas"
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
      Left            =   113
      TabIndex        =   8
      Top             =   150
      Width           =   11025
   End
End
Attribute VB_Name = "frmCatalogoFamiliasPrendas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim usersesion As New Procesos
Dim mi_conexion As ADODB.Connection
Public mi_recordset As ADODB.Recordset
Dim vsQuery As String
Dim mi_comando As Command
Dim Error As Boolean
Public vsAccion As String

Private Sub cmdAccion_Click(Index As Integer)
  Select Case Index
    Case 0 'Consultar
      vsAccion = "Consultar"
    Case 1 'Editar
      vsAccion = "Editar"
    Case 2 'Nuevo
      vsAccion = "Nuevo"
  End Select
  
  frmFamiliaPrenda.Show 1
  
  Call LlenaGrid("")
  
  vsAccion = ""
End Sub

Private Sub cmdEliminar_Click()
  Dim vResp As Integer
  Dim vRegistro As Integer
  
  vResp = MsgBox("¿Realmente desea eliminar la famila de prendas?", vbYesNo + vbExclamation, "Confirmacion")
  If vResp = vbYes Then
    vsQuery = "Execute EliminarFamiliaPrenda "
    vsQuery = vsQuery & mi_recordset.Fields("ID") & ", "
    vsQuery = vsQuery & " '" & AUsuario & "' "
    
    Call usersesion.ActualizarDatos(vsQuery, mi_conexion, mi_comando, vRegistro, Error)
    
    MsgBox "Se ha eliminado la familia de prendas.", vbOKOnly + vbInformation, "Aviso"
    
    Call LlenaGrid("")
    
  End If
End Sub

Private Sub cmdSalir_Click()
  Unload Me
End Sub

Private Sub Form_Load()
  
  Aplicar_skin Me
  
  Call LlenaGrid("")
  
End Sub

Private Sub txtDescripcion_KeyUp(KeyCode As Integer, Shift As Integer)
  
  Call LlenaGrid(txtDescripcion.Text)
  
End Sub

Private Sub LlenaGrid(vsTextoBusqueda)
  
  Call usersesion.conecta(mi_conexion, Error)
  
  Set mi_recordset = New ADODB.Recordset
  Call usersesion.Consulta("Execute BuscaFamiliasPrendas '" & vsTextoBusqueda & "', 0", mi_conexion, mi_recordset, False, False)
  
  Set TDBGrid1.DataSource = mi_recordset
  
  Call ConfigGrid
  
  Call VerificaBotones
  
End Sub

Private Sub VerificaBotones()
  If mi_recordset.EOF And mi_recordset.BOF Then
    cmdAccion(0).Enabled = False
    cmdAccion(1).Enabled = False
    cmdEliminar.Enabled = False
  Else
    cmdAccion(0).Enabled = True
    cmdAccion(1).Enabled = True
    cmdEliminar.Enabled = True
  End If
End Sub


Private Sub ConfigGrid()
    Dim vTotalColumnsSplit0 As Integer
    Dim xConta As Integer
    
    With TDBGrid1 'Configuración para todos los grids que se encuentren en este formulario
        .AllowAddNew = False
        .AllowArrows = True
        .AllowDelete = False
        .AllowUpdate = False
        .AllowColMove = False
        .AllowColSelect = False
        .AllowRowSelect = False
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
        .HeadLines = 1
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
        
        'Esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = False
        .EvenRowStyle.BackColor = &HFFC0C0 'Azul Claro
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'Configura la linea horizontal que aparece para el registro activo
        
        .Splits(0).MarqueeStyle = dbgHighlightRow
        .HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        .HighlightRowStyle.ForeColor = &H0& 'Negro
        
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
    
    vTotalColumnsSplit0 = 4

    With TDBGrid1
        'Crea el objeto Split

        .Splits(0).Columns(2).Width = 2700
        .Splits(0).Columns(3).Width = 2700


        Dim s As TrueOleDBGrid70.Split
        Set s = .Splits.Add(0)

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

        .Splits(0).SizeMode = dbgNumberOfColumns

        'split 0
        .Splits(0).Size = vTotalColumnsSplit0 + 1

        .Splits(0).AllowSizing = False

        'Establece que columnas no serán visibles en el split secundario

        Set Cols = .Splits(1).Columns

        For xConta = 0 To vTotalColumnsSplit0 - 1
            Cols(xConta).Visible = False
        Next

        'Configura el icono de seleccion de registros

        .Splits(0).RecordSelectors = True
        .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
        .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
        .Splits(0).RecordSelectorWidth = 300
        .Splits(1).RecordSelectors = False

    End With

    '**********************************************************************************************************

    With TDBGrid1

        For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
            .Columns(xConta).AllowSizing = False
        Next

    End With

End Sub



