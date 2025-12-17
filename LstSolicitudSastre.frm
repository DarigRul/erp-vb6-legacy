VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Object = "{1AF1F43C-1DE4-44ED-B0FD-A49A4EAA03A6}#4.0#0"; "IGResizer40.ocx"
Begin VB.Form LstSolicitudSastre 
   BorderStyle     =   1  'Fixed Single
   ClientHeight    =   7980
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   15225
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   ScaleHeight     =   7980
   ScaleWidth      =   15225
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Imprimir Solicitud de Sastre"
      Height          =   735
      Index           =   5
      Left            =   12360
      MousePointer    =   99  'Custom
      Picture         =   "LstSolicitudSastre.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   20
      Top             =   7080
      Width           =   2130
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   5
      Left            =   12240
      TabIndex        =   18
      Top             =   780
      Width           =   2100
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   4
      Left            =   9060
      TabIndex        =   16
      Top             =   780
      Width           =   3120
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   3
      Left            =   5880
      TabIndex        =   14
      Top             =   780
      Width           =   3120
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   2
      Left            =   2700
      TabIndex        =   12
      Top             =   780
      Width           =   3120
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   0
      Left            =   180
      MaxLength       =   10
      TabIndex        =   7
      Top             =   780
      Width           =   1200
   End
   Begin VB.TextBox T1 
      Height          =   285
      Index           =   1
      Left            =   1440
      TabIndex        =   6
      Top             =   780
      Width           =   1200
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Modificar"
      Height          =   735
      Index           =   1
      Left            =   6176
      MouseIcon       =   "LstSolicitudSastre.frx":0CCA
      MousePointer    =   99  'Custom
      Picture         =   "LstSolicitudSastre.frx":0FD4
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Nuevo"
      Height          =   735
      Index           =   2
      Left            =   7383
      MouseIcon       =   "LstSolicitudSastre.frx":1C9E
      MousePointer    =   99  'Custom
      Picture         =   "LstSolicitudSastre.frx":1FA8
      Style           =   1  'Graphical
      TabIndex        =   4
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Index           =   4
      Left            =   9768
      MouseIcon       =   "LstSolicitudSastre.frx":2C72
      MousePointer    =   99  'Custom
      Picture         =   "LstSolicitudSastre.frx":2F7C
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Baja"
      Height          =   735
      Index           =   3
      Left            =   8568
      MousePointer    =   99  'Custom
      Picture         =   "LstSolicitudSastre.frx":3C46
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   7080
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Act. Regs"
      Height          =   735
      Index           =   0
      Left            =   4601
      MouseIcon       =   "LstSolicitudSastre.frx":4910
      MousePointer    =   99  'Custom
      Picture         =   "LstSolicitudSastre.frx":4C1A
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   7080
      Width           =   855
   End
   Begin ActiveResizer.SSResizer SSResizer 
      Left            =   120
      Top             =   7260
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   262144
      MinFontSize     =   1
      MaxFontSize     =   100
      DesignWidth     =   15225
      DesignHeight    =   7980
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "LstSolicitudSastre.frx":58E4
      Height          =   5715
      Index           =   0
      Left            =   120
      TabIndex        =   0
      Top             =   1140
      Width           =   14955
      _ExtentX        =   26379
      _ExtentY        =   10081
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
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).DataField=   ""
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).DataField=   ""
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).DataField=   ""
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(6)._VlistStyle=   0
      Columns(6)._MaxComboItems=   5
      Columns(6).DataField=   ""
      Columns(6)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(7)._VlistStyle=   0
      Columns(7)._MaxComboItems=   5
      Columns(7).DataField=   ""
      Columns(7).NumberFormat=   "Standard"
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).DataField=   ""
      Columns(8).NumberFormat=   "Standard"
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).DataField=   ""
      Columns(9).NumberFormat=   "Standard"
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).DataField=   ""
      Columns(10).NumberFormat=   "Standard"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).DataField=   ""
      Columns(11).NumberFormat=   "Standard"
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).DataField=   ""
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).DataField=   ""
      Columns(14).NumberFormat=   "Standard"
      Columns(14)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   15
      Splits(0)._UserFlags=   0
      Splits(0).RecordSelectorWidth=   688
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).DividerColor=   14933984
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=15"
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
      Splits(0)._ColumnProps(29)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(30)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(31)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(32)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(33)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(34)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(35)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(36)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(37)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(38)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(39)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(40)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(41)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(42)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(43)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(44)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(45)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(46)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(47)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(48)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(49)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(50)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(51)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(52)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(53)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(54)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(55)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(56)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(57)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(58)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(59)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(60)=   "Column(14).Order=15"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=86,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=83,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=84,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=85,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=82,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=79,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=80,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=81,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=78,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=75,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=76,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=77,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=74,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=71,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=72,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=73,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=32,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=29,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=30,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=31,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=28,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=25,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=26,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=27,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=70,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=67,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=68,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=69,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=66,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=63,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=64,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=65,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=62,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=59,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=60,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=61,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=58,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=55,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=56,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=57,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=54,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=51,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=52,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=53,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=50,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=47,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=48,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=49,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=90,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=87,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=88,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=89,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=94,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=91,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=92,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=93,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=46,.parent=13"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=43,.parent=14"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=44,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=45,.parent=17"
      _StyleDefs(96)  =   "Named:id=33:Normal"
      _StyleDefs(97)  =   ":id=33,.parent=0"
      _StyleDefs(98)  =   "Named:id=34:Heading"
      _StyleDefs(99)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(100) =   ":id=34,.wraptext=-1"
      _StyleDefs(101) =   "Named:id=35:Footing"
      _StyleDefs(102) =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(103) =   "Named:id=36:Selected"
      _StyleDefs(104) =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(105) =   "Named:id=37:Caption"
      _StyleDefs(106) =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(107) =   "Named:id=38:HighlightRow"
      _StyleDefs(108) =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(109) =   "Named:id=39:EvenRow"
      _StyleDefs(110) =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(111) =   "Named:id=40:OddRow"
      _StyleDefs(112) =   ":id=40,.parent=33"
      _StyleDefs(113) =   "Named:id=41:RecordSelector"
      _StyleDefs(114) =   ":id=41,.parent=34"
      _StyleDefs(115) =   "Named:id=42:FilterBar"
      _StyleDefs(116) =   ":id=42,.parent=33"
   End
   Begin MSAdodcLib.Adodc Adodc 
      Height          =   330
      Index           =   0
      Left            =   120
      Top             =   6900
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
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   660
      OleObjectBlob   =   "LstSolicitudSastre.frx":58FB
      Top             =   7260
   End
   Begin VB.Label Label7 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agente"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   12840
      TabIndex        =   19
      Top             =   600
      Width           =   630
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Actividad"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   10125
      TabIndex        =   17
      Top             =   600
      Width           =   810
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Sastre(s)"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   7050
      TabIndex        =   15
      Top             =   600
      Width           =   795
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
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
      Height          =   195
      Left            =   3960
      TabIndex        =   13
      Top             =   600
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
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
      Height          =   420
      Left            =   120
      TabIndex        =   11
      Top             =   120
      Width           =   15015
   End
   Begin VB.Label TitRegs 
      BackStyle       =   0  'Transparent
      Caption         =   "Total de Registros:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   240
      Left            =   120
      TabIndex        =   10
      Top             =   6960
      Width           =   4215
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "Folio"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   225
      Left            =   420
      TabIndex        =   9
      Top             =   600
      Width           =   795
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
      Left            =   1440
      TabIndex        =   8
      Top             =   600
      Width           =   1215
   End
End
Attribute VB_Name = "LstSolicitudSastre"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : LstSolicitudSastre
' Desarrollador ------ : Lic. Rogelio Maldonado Cortés
' Fecha Creación ----- : 24/03/2012
' Fechas Actualización :
' Proposito ---------- : Muestra las Solicitudes de Sastre.
'
'***************************************************************************************************************************
'
' Tablas y Stored Procedures utilizados:
'     Tablas            : TSolicitudesSastres
'
'     Vistas            :
'
'     Stored Procedures : ListadoSolicitudSastre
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

Dim XEmpresaId   As Integer

Const vTitRegs = "Total de registros: "

Private Sub TDBGrid1_DataSourceChanged(Index As Integer)

    If Not Adodc(0).Recordset.EOF Then
        Controles1 True 'Controles Principales
        TitRegs.Caption = vTitRegs & Adodc(0).Recordset.RecordCount
        SihayRegsBotones True
    Else
        Controles1 False 'Controles Principales
        TitRegs.Caption = vTitRegs & "0"
        SihayRegsBotones False
    End If

End Sub

Private Sub TDBGrid1_DblClick(Index As Integer)

    If Not Adodc(0).Recordset.EOF Then
        Boton_Click 1 'Consultar
    End If

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If KeyCode = 13 Then
        If Not Adodc(0).Recordset.EOF Then
            Boton_Click 1 'Consultar
        End If
    End If

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)

    If Not Adodc(0).Recordset.EOF Then
        
    End If

End Sub

Private Sub T1_Change(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim xCadena As String

    xCadena = ""

    If Len(T1(0).Text) > 0 Then
        xCadena = xCadena & "NumSolicitudSastre LIKE '" & Trim(T1(0).Text) & "*' AND "
    End If

    If Len(T1(1).Text) > 0 Then
        xCadena = xCadena & "NoPedido LIKE '*" & Trim(T1(1).Text) & "*' AND "
    End If

    If Len(T1(2).Text) > 0 Then
        xCadena = xCadena & "NomCliente LIKE '*" & Trim(T1(2).Text) & "*' AND "
    End If

    If Len(T1(3).Text) > 0 Then
        xCadena = xCadena & "Sastres LIKE '*" & Trim(T1(3).Text) & "*' AND "
    End If

    If Len(T1(4).Text) > 0 Then
        xCadena = xCadena & "NomActividad LIKE '*" & Trim(T1(4).Text) & "*' AND "
    End If

    If Len(T1(5).Text) > 0 Then
        xCadena = xCadena & "NombreAgente LIKE '*" & Trim(T1(5).Text) & "*' AND "
    End If

    If Len(xCadena) > 0 Then
        xCadena = Left(xCadena, Len(xCadena) - 5)
        Adodc(0).Recordset.Filter = xCadena
        TitRegs.Caption = vTitRegs & Adodc(0).Recordset.RecordCount

        If Adodc(0).Recordset.RecordCount > 0 Then
            SihayRegsBotones True
        Else
            SihayRegsBotones False
        End If

    Else
        Adodc(0).Recordset.Filter = ""
        'RefreshListado
        T1_GotFocus (Index)
    End If

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Filtrado de registros"
    Err.Clear
    Adodc(0).Recordset.Filter = adFilterNone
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

        Case 13 'realiza los saltos entre los text´s box´s

            Select Case Index

                Case 0 To 4
                    T1(Index + 1).SetFocus

                Case 5

                    If (T1(0).Enabled) Then
                        T1(0).SetFocus
                    End If

            End Select

        Case 39 'No admite el apostrofo
            KeyAscii = 0

        Case Else

            Select Case Index

                Case 0 'Folio

                    If (KeyAscii >= 48 And KeyAscii <= 57) Or KeyAscii = 8 Then
                        KeyAscii = Asc(Chr(KeyAscii))
                    Else
                        KeyAscii = 0
                    End If

            End Select
    End Select

End Sub

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Refresh
            TituloMensajeError = "Actualizar Listado"
            'RefreshListado
            LimpiarFiltro
            Adodc(0).Refresh

        Case 1 'Consultar
            TituloMensajeError = "Consultando Registro"
            AccionBoton Index

        Case 2 'Nuevo
            TituloMensajeError = "Nuevo Registro"
            AccionBoton Index

        Case 3 'Eliminar
            TituloMensajeError = "Eliminar Registro"
            AccionBoton Index

        Case 4 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me

        Case 5 'Imprimir
            ImprimirDocumento Me, 66, Adodc(0).Recordset.Fields("SolicitudSastreId")
    End Select

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, TituloMensajeError
    Err.Clear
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
    
    Set oListado = New cListados
    
    ValoresIniciales 'Inicialización de variables
    ConfigGrid 'grid listado
    Controles1 False 'Controles Principales
    CargarInformacionInicial
    
    If UCase(vMenuSolicitudSastre) = "VENTAS" Then
        Label1.Caption = "Solicitud de Sastre(s)"
    Else
        Label1.Caption = "Asignación-Solicitud de Sastre(s)"
    End If
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Carga del Formulario"
    Err.Clear
End Sub

Private Sub Form_Resize()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
  
    'Reajusta Me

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
  
    Set oListado = Nothing 'Quita el objeto de la memoria
    Set oListado = Nothing 'Quita el formulario de la memoria

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Descarga del Formulario"
    Err.Clear
End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub ValoresIniciales()
    TituloMensajeError = ""
    XEmpresaId = 0
    
    Select Case UCase(vMenuSolicitudSastre)

        Case "VENTAS"
            Boton(5).Visible = False

        Case "SERVICIOALCLIENTE"
            Boton(5).Visible = True
    End Select

End Sub

Private Sub ConfigGrid()

    Dim vTotalColumnsSplit0 As Integer
    
    With TDBGrid1(0) 'Configuración para todos los grids que se encuentren en este formulario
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
    
    vTotalColumnsSplit0 = 5

    With TDBGrid1(0)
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

    With TDBGrid1(0)

        For xConta = 0 To .Columns.count - 1 'No permite que el usuario cambie la anchura de la columnas
            .Columns(xConta).AllowSizing = False
        Next

    End With

    '------------------------------------------------------------------------------------------------------
    'columnas del Split 0

    With TDBGrid1(0).Splits(0).Columns(0)
        .Caption = "Folio": .HeadAlignment = dbgCenter
        .DataField = "SolicitudSastreId": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(0).Columns(1)
        .Caption = "Fecha Solicitud": .HeadAlignment = dbgCenter
        .DataField = "FechaSolicitud": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1200: .NumberFormat = "Short Date"
    End With

    With TDBGrid1(0).Splits(0).Columns(2)
        .Caption = "No. Pedido": .HeadAlignment = dbgCenter
        .DataField = "NoPedido": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(0).Columns(3)
        .Caption = "Fecha Cita": .HeadAlignment = dbgCenter
        .DataField = "FechaCita": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = "Short Date"
    End With

    With TDBGrid1(0).Splits(0).Columns(4)
        .Caption = "No. Personas": .HeadAlignment = dbgCenter
        .DataField = "NumPersonas": .Alignment = dbgCenter: .DefaultValue = "": .WrapText = False
        .Width = 1100: .NumberFormat = ""
    End With

    '------------------------------------------------------------------------------------------------------
    'Columnas del Split 1

    With TDBGrid1(0).Splits(1).Columns(5)
        .Caption = "Cliente": .HeadAlignment = dbgCenter
        .DataField = "NomCliente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 4000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(6)
        .Caption = "Sastre(s)": .HeadAlignment = dbgCenter
        .DataField = "Sastres": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = "": .AllowSizing = True
    End With

    With TDBGrid1(0).Splits(1).Columns(7)
        .Caption = "Actividad": .HeadAlignment = dbgCenter
        .DataField = "NomActividad": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 4000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(8)
        .Caption = "Agente": .HeadAlignment = dbgCenter
        .DataField = "NombreAgente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(9)
        .Caption = "Creado Por": .HeadAlignment = dbgCenter
        .DataField = "CreadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(10)
        .Caption = "Fecha Creación": .HeadAlignment = dbgCenter
        .DataField = "FechaCreacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(11)
        .Caption = "Modificado Por": .HeadAlignment = dbgCenter
        .DataField = "ModificadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(12)
        .Caption = "Fecha Modificación": .HeadAlignment = dbgCenter
        .DataField = "FechaModificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(13)
        .Caption = "Asignado Por": .HeadAlignment = dbgCenter
        .DataField = "AsignadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(14)
        .Caption = "Fecha Asignación": .HeadAlignment = dbgCenter
        .DataField = "FechaAsignacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With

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

    For xConta = T1.LBound To T1.UBound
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
    
    'Obtiene los regs. para el listado

    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoSolicitudSastre " & XEmpresaId
        Set TDBGrid1(0).DataSource = Adodc(0)
        Adodc(0).Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            SihayRegsBotones True
        Else
            SihayRegsBotones False
        End If

    End With

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Informacion Inicial"
    Err.Clear
End Sub

Private Sub SihayRegsBotones(pvalor As Boolean)

    If pvalor Then
        Boton(0).Enabled = True 'Refresh
        Boton(1).Enabled = True 'Consultar
        Boton(2).Enabled = True 'Nuevo
        Boton(3).Enabled = True 'Eliminar
        Boton(4).Enabled = True 'Salir
    Else
        Boton(0).Enabled = True 'Refresh
        Boton(1).Enabled = False 'Consultar
        Boton(2).Enabled = True 'Nuevo
        Boton(3).Enabled = False 'Eliminar
        Boton(4).Enabled = True 'Salir
    End If

End Sub

'**********************************************************************************************************************
'**********************************************************************************************************************
'**********************************************************************************************************************

Private Sub AccionBoton(pvalor As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vAccionBoton As String

    Dim vBookmark    As Variant

    Select Case pvalor

        Case 1 'Consultar
            vAccionBoton = "C"

        Case 2 'Nuevo
            vAccionBoton = "N"

        Case 3 'Eliminar
            vAccionBoton = "E"
    End Select

    With oListado
        .RegistroId = IIf(Adodc(0).Recordset.EOF, 0, Adodc(0).Recordset.Fields("SolicitudSastreId"))
        .Empresa = XEmpresaId
        .Usuario = Trim(oUsuario.Usuario)
        .Boton = vAccionBoton
    End With

    If Adodc(0).Recordset.EOF Then
        vBookmark = 0
    Else
        vBookmark = Adodc(0).Recordset.Bookmark
    End If

    Load SolicitudSastre
    SolicitudSastre.Show vbModal

    RefreshListado oListado.RegistroId, vBookmark

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, ""
    Err.Clear
End Sub

Private Sub RefreshListado(pRegistroActual As Double, Optional pBookmark As Variant = 0)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    'Carga nuevamente los registros del listado y aplica un refresh el recordset
    
    CargarInformacionInicial
    
    'Permite conservar el filtro de los registros
    
    For xConta = T1.LBound To T1.UBound

        If Len(Trim(T1(xConta).Text)) > 0 Then
            Call T1_Change(xConta)
        End If

    Next

    'Si el recordset esta vacio entonces quita los filtros y muestra todo el contenido del listado
    
    If Adodc(0).Recordset.EOF Then
        LimpiarFiltro
        Adodc(0).Refresh
    Else
        'Posicionar el registro en el recordset
        
        Adodc(0).Recordset.Bookmark = pBookmark
    End If

    Exit Sub

EtiquetaError:

    If Err.Number = -2147217906 Then
        Adodc(0).Recordset.Bookmark = pBookmark - 1
    End If

    Err.Clear
End Sub

Private Sub LimpiarFiltro()

    For xConta = T1.LBound To T1.UBound
        T1(xConta).Text = ""
    Next

End Sub

