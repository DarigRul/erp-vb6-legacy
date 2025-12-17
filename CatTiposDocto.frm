VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form CatTiposDocto 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cátalogo de Tipos de Documento"
   ClientHeight    =   5010
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   8895
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   5010
   ScaleWidth      =   8895
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      Height          =   735
      Index           =   0
      Left            =   1695
      MouseIcon       =   "CatTiposDocto.frx":0000
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":030A
      Style           =   1  'Graphical
      TabIndex        =   5
      ToolTipText     =   "Guardar Certificado"
      Top             =   4140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Modificar"
      Height          =   735
      Index           =   1
      Left            =   2895
      MouseIcon       =   "CatTiposDocto.frx":0FD4
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":12DE
      Style           =   1  'Graphical
      TabIndex        =   6
      ToolTipText     =   "Modificar Certificado"
      Top             =   4140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Nuevo"
      Height          =   735
      Index           =   2
      Left            =   5295
      MouseIcon       =   "CatTiposDocto.frx":1FA8
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":22B2
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Nuevo Certificado"
      Top             =   4140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar"
      Height          =   735
      Index           =   3
      Left            =   6480
      MouseIcon       =   "CatTiposDocto.frx":2F7C
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":3286
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Eliminar Certificado"
      Top             =   4140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Salir"
      Height          =   735
      Index           =   6
      Left            =   7680
      MouseIcon       =   "CatTiposDocto.frx":3F50
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":425A
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Cerrar la ventana"
      Top             =   4140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Cancelar"
      Height          =   735
      Index           =   4
      Left            =   4080
      MouseIcon       =   "CatTiposDocto.frx":4F24
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":522E
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   4140
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Act. Regs"
      Height          =   735
      Index           =   5
      Left            =   120
      MouseIcon       =   "CatTiposDocto.frx":5EF8
      MousePointer    =   99  'Custom
      Picture         =   "CatTiposDocto.frx":6202
      Style           =   1  'Graphical
      TabIndex        =   4
      ToolTipText     =   "Actualiza la lista de certificados"
      Top             =   4140
      Width           =   855
   End
   Begin VB.Frame Frame1 
      Caption         =   " Datos del tipo de documento "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Index           =   0
      Left            =   1260
      TabIndex        =   2
      Top             =   120
      Width           =   6375
      Begin VB.CheckBox Check1 
         Caption         =   "Activo"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Index           =   0
         Left            =   2700
         TabIndex        =   3
         Top             =   900
         Width           =   915
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   0
         Left            =   1080
         MaxLength       =   50
         TabIndex        =   0
         Top             =   480
         Width           =   5115
      End
      Begin VB.TextBox T1 
         BackColor       =   &H80000004&
         Height          =   285
         Index           =   1
         Left            =   1080
         MaxLength       =   10
         TabIndex        =   1
         Top             =   840
         Width           =   1185
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "CatTiposDocto.frx":6ECC
         TabIndex        =   12
         Top             =   540
         Width           =   915
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "CatTiposDocto.frx":6F40
         TabIndex        =   13
         Top             =   900
         Width           =   915
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1020
      OleObjectBlob   =   "CatTiposDocto.frx":6FAC
      Top             =   4020
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "CatTiposDocto.frx":71E0
      Height          =   2295
      Index           =   0
      Left            =   120
      TabIndex        =   11
      Top             =   1620
      Width           =   8655
      _ExtentX        =   15266
      _ExtentY        =   4048
      _LayoutType     =   4
      _RowHeight      =   -2147483647
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).DataField=   ""
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).DataField=   ""
      Columns(1).NumberFormat=   "Standard"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).DataField=   ""
      Columns(2).NumberFormat=   "Standard"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).DataField=   ""
      Columns(3).NumberFormat=   "Standard"
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).DataField=   ""
      Columns(4).NumberFormat=   "Standard"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).DataField=   ""
      Columns(5).NumberFormat=   "Standard"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).DataField=   ""
      Columns(6).NumberFormat=   "Standard"
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   7
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=7"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
      Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
      Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
      Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(9)=   "Column(2).Width=2725"
      Splits(0)._ColumnProps(10)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(11)=   "Column(2)._WidthInPix=2646"
      Splits(0)._ColumnProps(12)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(13)=   "Column(3).Width=2725"
      Splits(0)._ColumnProps(14)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(15)=   "Column(3)._WidthInPix=2646"
      Splits(0)._ColumnProps(16)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(17)=   "Column(4).Width=2725"
      Splits(0)._ColumnProps(18)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(19)=   "Column(4)._WidthInPix=2646"
      Splits(0)._ColumnProps(20)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(21)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(22)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(23)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(24)=   "Column(5).Order=6"
      Splits(0)._ColumnProps(25)=   "Column(6).Width=2725"
      Splits(0)._ColumnProps(26)=   "Column(6).DividerColor=0"
      Splits(0)._ColumnProps(27)=   "Column(6)._WidthInPix=2646"
      Splits(0)._ColumnProps(28)=   "Column(6).Order=7"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=70,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=67,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=68,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=69,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=66,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=63,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=64,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=65,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=62,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=59,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=60,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=61,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=58,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=55,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=56,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=57,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=54,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=51,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=52,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=53,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=50,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=47,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=48,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=49,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=46,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=43,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=44,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=45,.parent=17"
      _StyleDefs(64)  =   "Named:id=33:Normal"
      _StyleDefs(65)  =   ":id=33,.parent=0"
      _StyleDefs(66)  =   "Named:id=34:Heading"
      _StyleDefs(67)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(68)  =   ":id=34,.wraptext=-1"
      _StyleDefs(69)  =   "Named:id=35:Footing"
      _StyleDefs(70)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(71)  =   "Named:id=36:Selected"
      _StyleDefs(72)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(73)  =   "Named:id=37:Caption"
      _StyleDefs(74)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(75)  =   "Named:id=38:HighlightRow"
      _StyleDefs(76)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(77)  =   "Named:id=39:EvenRow"
      _StyleDefs(78)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(79)  =   "Named:id=40:OddRow"
      _StyleDefs(80)  =   ":id=40,.parent=33"
      _StyleDefs(81)  =   "Named:id=41:RecordSelector"
      _StyleDefs(82)  =   ":id=41,.parent=34"
      _StyleDefs(83)  =   "Named:id=42:FilterBar"
      _StyleDefs(84)  =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc Adodc 
      Height          =   330
      Index           =   0
      Left            =   600
      Top             =   4380
      Visible         =   0   'False
      Width           =   1200
      _ExtentX        =   2117
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Adodc1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
End
Attribute VB_Name = "CatTiposDocto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : CatTiposDocto
' Desarrollador ------ : Ismael Sastré Trujillo
' Fecha Creación ----- : 29/09/2010
' Fechas Actualización :
' Proposito ---------- : Cátalogo de los tipo de documentos utilizandos en en cátalogo de folios CFD (Comprobantes Fiscales
'                        Digitales), esta categoría es para control interno y no para el SAT.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados en Tipo de documento:
'     Tablas            : TTipoDocumentos
'
'     Stored Procedures : ListadoTipoDocumentos, EliminarTipoDocumento, BuscarDescripTipoDocumento, AgregarTipoDocumento,
'                         ActualizarTipoDocumento
'
'***************************************************************************************************************************

Option Explicit

Dim usersesion        As New Procesos

Dim mi_conexion       As ADODB.Connection

Dim mi_recordset      As ADODB.Recordset

Dim Query             As String

Dim mi_comando        As Command

Dim Error             As Boolean

Dim registro          As Integer

Dim xConta            As Integer

Dim xMsjValidacion    As String

Dim XEmpresaId        As Integer

Dim vAgregarDocumento As Boolean 'Verifica si la accion es de agregar o no un tipo de documento

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Grabar
            TituloMensajeError = "Guardando Registro"
            
            If Index = 0 Then 'Guardar Tipo Documento
                GuardarTipoDocumento
            End If

        Case 1 'Modificar
            TituloMensajeError = "Modificar Registro"

            If Index = 1 Then 'Modificar Tipo Documento
                ModificarTipoDocumento
            End If

        Case 2 'Nuevo
            TituloMensajeError = "Nuevo Registro"

            If Index = 2 Then 'Nuevo tipo documento
                NuevoTipoDocumento
            End If

        Case 3 'Eliminar
            TituloMensajeError = "Eliminar Registro"

            If Index = 3 Then 'Eliminar tipo de documento
                EliminarTipoDocumento
            End If

        Case 4 'Cancelar
            TituloMensajeError = "Cancelar accción"

            CancelarAccion Index

        Case 5 'Refresh
            TituloMensajeError = "Actualizar Lista de Tipo de documentos"
            
            RefreshListado Index

        Case 6 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
End Sub

Private Sub TDBGrid1_Click(Index As Integer)

    If Index = 0 Then 'Tipo Documentos

        With Adodc(0)

            If Not .Recordset.EOF Then
                ConfigLineaVerticalGrid Index
                Controles1 False
                Boton(0).Enabled = False 'Guardar
                Boton(1).Enabled = True 'Modificar
                Boton(2).Enabled = True 'Nuevo
                Boton(3).Enabled = True 'Eliminar
                Boton(4).Enabled = False 'Cancelar
                Boton(5).Enabled = True 'Refresh
                Boton(6).Enabled = True 'Salir
            Else
                InicializaCamposTipoDocumento
                Controles1 False
                Boton(0).Enabled = False 'Guardar
                Boton(1).Enabled = False 'Modificar
                Boton(2).Enabled = True 'Nuevo
                Boton(3).Enabled = False 'Eliminar
                Boton(4).Enabled = False 'Cancelar
                Boton(5).Enabled = True 'Refresh
                Boton(6).Enabled = True 'Salir
            End If

        End With

    End If

End Sub

Private Sub TDBGrid1_DblClick(Index As Integer)

    If Index = 0 Then 'Grid con los CERTIFICADOS
        If Not Adodc(0).Recordset.EOF Then
            Boton_Click 1 'Modificar Tipo Documento
        End If

    End If

End Sub

Private Sub TDBGrid1_KeyPress(Index As Integer, KeyAscii As Integer)

    If Index = 0 Then 'Grid con los Tipo de Documentos
        If KeyAscii = 13 Then
            If Not Adodc(0).Recordset.EOF Then
                Boton_Click 1 'Modificar Tipo Documento
            End If
        End If

    End If

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)

    If Index = 0 Then 'Tipo Documentos

        With Adodc(0)

            If Not .Recordset.EOF Then
                Controles1 False

                'Información del tipo de documento

                T1(0).Text = .Recordset.Fields("Descripcion")
                T1(1).Text = .Recordset.Fields("Prefijo")
                Check1(0).value = IIf(.Recordset.Fields("Activo") = "S", "1", "0")
            Else
                InicializaCamposTipoDocumento
                Controles1 False
                Boton(0).Enabled = False 'Guardar
                Boton(1).Enabled = False 'Modificar
                Boton(2).Enabled = True 'Nuevo
                Boton(3).Enabled = False 'Eliminar
                Boton(4).Enabled = False 'Cancelar
                Boton(5).Enabled = True 'Refresh
                Boton(6).Enabled = True 'Salir
            End If

        End With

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
        .Text = Trim(.Text)
    End With

End Sub

Private Sub T1_KeyPress(Index As Integer, KeyAscii As Integer)

    Select Case KeyAscii

        Case 13 'Enter

            Select Case Index

                Case 0
                    T1(Index + 1).SetFocus

                Case 1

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
    
    Ajusta Me, 1024, 768
    Aplicar_skin Me
    
    'Establece la conexion con la base de datos
    
    Error = False
    Call usersesion.conecta(mi_conexion, Error)
    
    ValoresIniciales 'Inicialización de variables
    ConfigGrid 0 'grid tipo de documentos
    Controles1 True 'Controles Principales
    CargarInformacionInicial
    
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
  
    Set CatTiposDocto = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub GuardarTipoDocumento()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If Not ValidaCamposTipoDocumento Then

        Exit Sub

    End If

    If vAgregarDocumento Then 'Agrega un tipo de documento
        xQuery = "Execute AgregarTipoDocumento "
        xQuery = xQuery & "" & XEmpresaId & ","
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
        xQuery = xQuery & "'S',"
        xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.InsertarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
        
        If registro > 0 Then
            MsgBox "Se ha agregado el tipo de documento", Box_Informacion
        End If

    Else 'Modifica un tipo de documento
        xQuery = "Execute ActualizarTipoDocumento "
        xQuery = xQuery & "" & Adodc(0).Recordset.Fields("TipoDocumentoId") & ","
        xQuery = xQuery & "" & XEmpresaId & ","
        xQuery = xQuery & "'" & Trim(T1(0).Text) & "',"
        xQuery = xQuery & "'" & Trim(T1(1).Text) & "',"
        xQuery = xQuery & "'" & IIf(Check1(0).value = 1, "S", "N") & "',"
        xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
            
        Error = False
        registro = 0
        Set mi_comando = Nothing
        Call usersesion.ActualizarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
        If registro > 0 Then
            MsgBox "El tipo de documento se ha actualizado", Box_Informacion
        End If
    End If
                
    'Verifica si hay tipo de documentos en la tabla
    
    With Adodc(0)
        .Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            Controles1 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = True 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = True 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
            .Recordset.MoveLast
        Else
            InicializaCamposTipoDocumento
            Controles1 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = False 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = False 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Guardando Información"
    Err.Clear
End Sub

Private Sub ModificarTipoDocumento()
    vAgregarDocumento = False
    Controles1 True
    Boton(0).Enabled = True 'Guardar Certificado
    Boton(1).Enabled = False 'Modificar Certificado
    Boton(2).Enabled = True 'Nuevo Certificado
    Boton(3).Enabled = True 'Eliminar Certificado
    Boton(4).Enabled = True 'Cancelar
    Boton(5).Enabled = True 'Refresh
    Boton(6).Enabled = True 'Salir
    T1(0).SetFocus
End Sub

Private Sub NuevoTipoDocumento()
    vAgregarDocumento = True
    Controles1 True
    InicializaCamposTipoDocumento
    Boton(0).Enabled = True 'Guardar Certificado
    Boton(1).Enabled = False 'Modificar Certificado
    Boton(2).Enabled = True 'Nuevo Certificado
    Boton(3).Enabled = False 'Eliminar Certificado
    Boton(4).Enabled = True 'Cancelar
    Boton(5).Enabled = True 'Refresh
    Boton(6).Enabled = True 'Salir
    Check1(0).value = 1
    T1(0).SetFocus
End Sub

Private Sub EliminarTipoDocumento()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    If MsgBox("¿ Esta seguro(a) de eliminar el Tipo de documento ?", Box_Pregunta) = vbNo Then

        Exit Sub

    End If
    
    xQuery = "Execute EliminarTipoDocumento "
    xQuery = xQuery & "" & Adodc(0).Recordset.Fields("TipoDocumentoId") & ","
    xQuery = xQuery & "'" & Trim(oUsuario.Usuario) & "'"
        
    Error = False
    registro = 0
    Set mi_comando = Nothing
    Call usersesion.EliminarDatos(xQuery, mi_conexion, mi_comando, registro, Error)
            
    If registro > 0 Then
        MsgBox "Se ha eliminado el tipo de documento", Box_Informacion
    End If
                
    With Adodc(0)
        .Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            Controles1 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = True 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = True 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        Else
            InicializaCamposTipoDocumento
            Controles1 False
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = False 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = False 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        End If

    End With
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Eliminando Información"
    Err.Clear
End Sub

Private Sub CancelarAccion(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If pIndice = 4 Then
        TDBGrid1_RowColChange 0, 0, 0
        TDBGrid1_Click 0
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Cancelación de acción"
    Err.Clear
End Sub

Private Sub RefreshListado(pIndice As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    If pIndice = 5 Then
        Adodc(0).Refresh
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Actualizacion Listado"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0
    vAgregarDocumento = False
End Sub

Private Sub ConfigGrid(xIndice As Integer)
    
    With TDBGrid1(xIndice) 'Configuración para todos los grids que se encuentren en este formulario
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
        
        'esta dos líneas sirven para cambiar el pautado en el grid
        
        .AlternatingRowStyle = False
        .EvenRowStyle.BackColor = &HFFC0C0 'Azul Claro
        .EvenRowStyle.ForeColor = &H0& 'Negro
        
        'configura la linea horizontal que aparece para el registro activo
        
        .Splits(0).MarqueeStyle = dbgHighlightRow
        .HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        .HighlightRowStyle.ForeColor = &H0& 'Negro
        
        'Configura el tipo y color de la líneas horizontales de separacion de registros
        
        .RowDividerColor = &HDAC5AD 'azul fuerte
        .RowDividerStyle = dbgLightGrayLine
        
        .FilterBar = False
    End With

    '**********************************************************************************************************
    
    Select Case xIndice 'Configura los splits que se utilizaran en el grid
    
        Case 0

            With TDBGrid1(xIndice)
                'Crea el objeto Split
            
                Dim s As TrueOleDBGrid70.Split

                Set s = .Splits.Add(0)
        
                'Oculta todas las columnas

                Dim c    As TrueOleDBGrid70.Column

                Dim Cols As TrueOleDBGrid70.Columns

                Set Cols = .Splits(0).Columns

                For Each c In Cols

                    c.Visible = False
                Next c

                If xIndice = 0 Then 'Tipo Documentos

                    For xConta = 0 To 2
                        Cols(xConta).Visible = True
                    Next

                End If

                'Configura el split 0, inmoviliza las columnas y no permite su redimension

                .Splits(0).SizeMode = dbgNumberOfColumns

                If xIndice = 0 Then 'Tipo documentos
                    .Splits(0).Size = 3
                End If

                .Splits(0).AllowSizing = False

                'Establece que columnas no serán visibles en el split secundario
        
                Set Cols = .Splits(1).Columns

                If xIndice = 0 Then 'Tipo documentos

                    For xConta = 0 To 2
                        Cols(xConta).Visible = False
                    Next

                End If

                'Configura el icono de seleccion de registros
                
                .Splits(0).RecordSelectors = True
                .Splits(0).RecordSelectorStyle.BackColor = &HDAC5AD 'rojo
                .Splits(0).RecordSelectorStyle.ForeColor = &HFF& 'negro
                .Splits(0).RecordSelectorWidth = 300
                .Splits(1).RecordSelectors = False
            End With
    
    End Select
    
    '**********************************************************************************************************
    
    If xIndice = 0 Then 'Listado de tipo de documentos

        With TDBGrid1(xIndice)

            For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
                .Columns(xConta).AllowSizing = False
            Next

        End With
        
        With TDBGrid1(xIndice).Splits(0).Columns(0) 'Campo "Activo"
            .Caption = "Activo": .HeadAlignment = dbgCenter
            .DataField = "Activo": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 600: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(1) 'Campo "Descripcion"
            .Caption = "Descripción": .HeadAlignment = dbgCenter
            .DataField = "Descripcion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2500: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(0).Columns(2) 'Campo "Prefijo"
            .Caption = "Prefijo": .HeadAlignment = dbgCenter
            .DataField = "Prefijo": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(3) 'Campo "CreadoPor"
            .Caption = "Creado Por": .HeadAlignment = dbgCenter
            .DataField = "CreadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(4) 'Campo "FechaCreacion"
            .Caption = "Fecha Creación": .HeadAlignment = dbgCenter
            .DataField = "FechaCreacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(5) 'Campo "ModificadoPor"
            .Caption = "Modificado Por": .HeadAlignment = dbgCenter
            .DataField = "ModificadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 1300: .NumberFormat = ""
        End With

        With TDBGrid1(xIndice).Splits(1).Columns(6) 'Campo "FechaModificacion"
            .Caption = "Fecha Modificación": .HeadAlignment = dbgCenter
            .DataField = "FechaModificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
            .Width = 2000: .NumberFormat = ""
        End With

    End If
    
    '**********************************************************************************************************
    
End Sub

Private Sub ConfigLineaVerticalGrid(pIndice As Integer)
    'Establece el color de la linea vertical de seleccion del grid
    
    If Adodc(pIndice).Recordset.RecordCount > 1 Then
        TDBGrid1(pIndice).HighlightRowStyle.BackColor = &H80FF80 'Verde
        TDBGrid1(pIndice).HighlightRowStyle.ForeColor = &H0& 'Negro
    Else
        TDBGrid1(pIndice).HighlightRowStyle.BackColor = &HFFFFFF 'Blanco
        TDBGrid1(pIndice).HighlightRowStyle.ForeColor = &H0& 'Negro
    End If

End Sub

Private Sub Controles1(Optional Activar As Boolean = True)
    'Controles tipo documento

    Check1(0).Enabled = Activar 'Para indicar si el registro es activo o no
  
    For xConta = T1.LBound To T1.UBound 'Informacion del tipo de documento
        T1(xConta).Enabled = Activar
        T1(xConta).BackColor = IIf(Activar = True, CampoActivo, CampoInactivo)
        T1(xConta).ForeColor = IIf(Activar = True, CampoActivoLetra, CampoInactivoLetra)
    Next

End Sub

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    'Busca los tipo de documento
    
    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoTipoDocumentos " & XEmpresaId
        Set TDBGrid1(0).DataSource = Adodc(0)

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = True 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = True 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        Else
            Boton(0).Enabled = False 'Guardar
            Boton(1).Enabled = False 'Modificar
            Boton(2).Enabled = True 'Nuevo
            Boton(3).Enabled = False 'Eliminar
            Boton(4).Enabled = False 'Cancelar
            Boton(5).Enabled = True 'Refresh
            Boton(6).Enabled = True 'Salir
        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Informacion Inicial"
    Err.Clear
End Sub

Private Sub InicializaCamposTipoDocumento()
    Check1(0).value = 0
    
    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

Private Function ValidaCamposTipoDocumento() As Boolean
    xMsjValidacion = ""
    
    'Valida la información del formulario
    
    If Len(Trim(T1(0).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Tipo de Documento: " & Chr(10) & Chr(10) & "Descripción del Tipo de Documento"
        T1_GotFocus 0
        T1(0).SetFocus
    ElseIf Len(Trim(T1(1).Text)) <= 0 Then
        xMsjValidacion = "Información Requerida en Tipo de Documento: " & Chr(10) & Chr(10) & "Prefijo del Tipo de Documento"
        T1_GotFocus 1
        T1(1).SetFocus
    
        'Evita la duplicidad de un registro por medio de su descripción
    
    ElseIf (vAgregarDocumento = True) And (BuscarDescripTipoDocumento(T1(0).Text)) Then
        xMsjValidacion = "Información Requerida en Tipo de Documento: " & Chr(10) & Chr(10) & "La descripción del tipo de documento ya existe"
        T1_GotFocus 0
        T1(0).SetFocus
    End If
    
    If xMsjValidacion = "" Then
        ValidaCamposTipoDocumento = True
    Else
        MsgBox xMsjValidacion, Box_Exclamacion, "Validación de Información"
        ValidaCamposTipoDocumento = False
    End If

End Function

Private Function BuscarDescripTipoDocumento(vDescrip As String) As Boolean

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Error = False
    Call usersesion.Consulta("Execute BuscarDescripTipoDocumento '" & Trim(vDescrip) & "'", mi_conexion, mi_recordset, Error, False)

    With mi_recordset
        BuscarDescripTipoDocumento = IIf((Not .EOF), True, False)
    End With

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    Exit Function

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Búsqueda Descripción del Tipo de Documento"
    Err.Clear
    BuscarDescripTipoDocumento = False
End Function

