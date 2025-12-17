VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "todg7.ocx"
Begin VB.Form LstCatProspectosVenta 
   ClientHeight    =   9105
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   12150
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
   ScaleHeight     =   9105
   ScaleWidth      =   12150
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.ComboBox cmbMesFinal 
      Height          =   315
      Left            =   7710
      Style           =   2  'Dropdown List
      TabIndex        =   21
      Top             =   1740
      Width           =   1575
   End
   Begin VB.ComboBox cmbAnioFinal 
      Height          =   315
      Left            =   7680
      Style           =   2  'Dropdown List
      TabIndex        =   19
      Top             =   1020
      Width           =   1575
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Baja"
      Height          =   735
      Index           =   3
      Left            =   90
      MousePointer    =   99  'Custom
      Picture         =   "LstCatProspectosVenta.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   18
      Top             =   8250
      Visible         =   0   'False
      Width           =   855
   End
   Begin VB.ComboBox cmbEstatus 
      Height          =   315
      Left            =   9420
      Style           =   2  'Dropdown List
      TabIndex        =   16
      Top             =   990
      Width           =   2265
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Imprimir"
      Height          =   735
      Index           =   5
      Left            =   9240
      MouseIcon       =   "LstCatProspectosVenta.frx":0CCA
      MousePointer    =   99  'Custom
      Picture         =   "LstCatProspectosVenta.frx":0FD4
      Style           =   1  'Graphical
      TabIndex        =   15
      Top             =   8250
      Width           =   915
   End
   Begin VB.ComboBox cmbMesInicial 
      Height          =   315
      Left            =   5970
      Style           =   2  'Dropdown List
      TabIndex        =   13
      Top             =   1740
      Width           =   1575
   End
   Begin VB.ComboBox cmbAnioInicial 
      Height          =   315
      Left            =   5970
      Style           =   2  'Dropdown List
      TabIndex        =   11
      Top             =   1020
      Width           =   1575
   End
   Begin VB.ListBox lstAgentes 
      Height          =   1635
      Left            =   3360
      Style           =   1  'Checkbox
      TabIndex        =   9
      Top             =   960
      Width           =   2325
   End
   Begin VB.Frame FraGerente 
      Caption         =   "Clave Gerente"
      Height          =   735
      Left            =   660
      TabIndex        =   8
      Top             =   1290
      Width           =   2205
      Begin VB.TextBox txtCveGerente 
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         IMEMode         =   3  'DISABLE
         Left            =   90
         PasswordChar    =   "#"
         TabIndex        =   14
         Top             =   270
         Width           =   1965
      End
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Act. Regs"
      Height          =   735
      Index           =   0
      Left            =   2070
      MouseIcon       =   "LstCatProspectosVenta.frx":1C9E
      MousePointer    =   99  'Custom
      Picture         =   "LstCatProspectosVenta.frx":1FA8
      Style           =   1  'Graphical
      TabIndex        =   3
      Top             =   8250
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Salir"
      Height          =   735
      Index           =   4
      Left            =   6930
      MouseIcon       =   "LstCatProspectosVenta.frx":2C72
      MousePointer    =   99  'Custom
      Picture         =   "LstCatProspectosVenta.frx":2F7C
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   8250
      Width           =   795
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Nuevo"
      Height          =   735
      Index           =   2
      Left            =   5760
      MouseIcon       =   "LstCatProspectosVenta.frx":3C46
      MousePointer    =   99  'Custom
      Picture         =   "LstCatProspectosVenta.frx":3F50
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   8250
      Width           =   855
   End
   Begin VB.CommandButton Boton 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Modificar"
      Height          =   735
      Index           =   1
      Left            =   4545
      MouseIcon       =   "LstCatProspectosVenta.frx":4C1A
      MousePointer    =   99  'Custom
      Picture         =   "LstCatProspectosVenta.frx":4F24
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8250
      Width           =   855
   End
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "LstCatProspectosVenta.frx":5BEE
      Height          =   5355
      Index           =   0
      Left            =   390
      TabIndex        =   4
      Top             =   2760
      Width           =   11445
      _ExtentX        =   20188
      _ExtentY        =   9446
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
      Columns(7)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(8)._VlistStyle=   0
      Columns(8)._MaxComboItems=   5
      Columns(8).DataField=   ""
      Columns(8)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(9)._VlistStyle=   0
      Columns(9)._MaxComboItems=   5
      Columns(9).DataField=   ""
      Columns(9)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(10)._VlistStyle=   0
      Columns(10)._MaxComboItems=   5
      Columns(10).DataField=   ""
      Columns(10).NumberFormat=   "Standard"
      Columns(10)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(11)._VlistStyle=   0
      Columns(11)._MaxComboItems=   5
      Columns(11).DataField=   ""
      Columns(11)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(12)._VlistStyle=   0
      Columns(12)._MaxComboItems=   5
      Columns(12).DataField=   ""
      Columns(12).NumberFormat=   "Standard"
      Columns(12)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(13)._VlistStyle=   0
      Columns(13)._MaxComboItems=   5
      Columns(13).DataField=   ""
      Columns(13)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(14)._VlistStyle=   0
      Columns(14)._MaxComboItems=   5
      Columns(14).DataField=   ""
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
      Splits(0)._ColumnProps(29)=   "Column(6)._FootDivider=0"
      Splits(0)._ColumnProps(30)=   "Column(7).Width=2725"
      Splits(0)._ColumnProps(31)=   "Column(7).DividerColor=0"
      Splits(0)._ColumnProps(32)=   "Column(7)._WidthInPix=2646"
      Splits(0)._ColumnProps(33)=   "Column(7).Order=8"
      Splits(0)._ColumnProps(34)=   "Column(8).Width=2725"
      Splits(0)._ColumnProps(35)=   "Column(8).DividerColor=0"
      Splits(0)._ColumnProps(36)=   "Column(8)._WidthInPix=2646"
      Splits(0)._ColumnProps(37)=   "Column(8).Order=9"
      Splits(0)._ColumnProps(38)=   "Column(9).Width=2725"
      Splits(0)._ColumnProps(39)=   "Column(9).DividerColor=0"
      Splits(0)._ColumnProps(40)=   "Column(9)._WidthInPix=2646"
      Splits(0)._ColumnProps(41)=   "Column(9).Order=10"
      Splits(0)._ColumnProps(42)=   "Column(10).Width=2725"
      Splits(0)._ColumnProps(43)=   "Column(10).DividerColor=0"
      Splits(0)._ColumnProps(44)=   "Column(10)._WidthInPix=2646"
      Splits(0)._ColumnProps(45)=   "Column(10).Order=11"
      Splits(0)._ColumnProps(46)=   "Column(11).Width=2725"
      Splits(0)._ColumnProps(47)=   "Column(11).DividerColor=0"
      Splits(0)._ColumnProps(48)=   "Column(11)._WidthInPix=2646"
      Splits(0)._ColumnProps(49)=   "Column(11).Order=12"
      Splits(0)._ColumnProps(50)=   "Column(12).Width=2725"
      Splits(0)._ColumnProps(51)=   "Column(12).DividerColor=0"
      Splits(0)._ColumnProps(52)=   "Column(12)._WidthInPix=2646"
      Splits(0)._ColumnProps(53)=   "Column(12).Order=13"
      Splits(0)._ColumnProps(54)=   "Column(13).Width=2725"
      Splits(0)._ColumnProps(55)=   "Column(13).DividerColor=0"
      Splits(0)._ColumnProps(56)=   "Column(13)._WidthInPix=2646"
      Splits(0)._ColumnProps(57)=   "Column(13).Order=14"
      Splits(0)._ColumnProps(58)=   "Column(14).Width=2725"
      Splits(0)._ColumnProps(59)=   "Column(14).DividerColor=0"
      Splits(0)._ColumnProps(60)=   "Column(14)._WidthInPix=2646"
      Splits(0)._ColumnProps(61)=   "Column(14).Order=15"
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
      _StyleDefs(36)  =   "Splits(0).Columns(0).Style:id=82,.parent=13"
      _StyleDefs(37)  =   "Splits(0).Columns(0).HeadingStyle:id=79,.parent=14"
      _StyleDefs(38)  =   "Splits(0).Columns(0).FooterStyle:id=80,.parent=15"
      _StyleDefs(39)  =   "Splits(0).Columns(0).EditorStyle:id=81,.parent=17"
      _StyleDefs(40)  =   "Splits(0).Columns(1).Style:id=78,.parent=13"
      _StyleDefs(41)  =   "Splits(0).Columns(1).HeadingStyle:id=75,.parent=14"
      _StyleDefs(42)  =   "Splits(0).Columns(1).FooterStyle:id=76,.parent=15"
      _StyleDefs(43)  =   "Splits(0).Columns(1).EditorStyle:id=77,.parent=17"
      _StyleDefs(44)  =   "Splits(0).Columns(2).Style:id=74,.parent=13"
      _StyleDefs(45)  =   "Splits(0).Columns(2).HeadingStyle:id=71,.parent=14"
      _StyleDefs(46)  =   "Splits(0).Columns(2).FooterStyle:id=72,.parent=15"
      _StyleDefs(47)  =   "Splits(0).Columns(2).EditorStyle:id=73,.parent=17"
      _StyleDefs(48)  =   "Splits(0).Columns(3).Style:id=62,.parent=13"
      _StyleDefs(49)  =   "Splits(0).Columns(3).HeadingStyle:id=59,.parent=14"
      _StyleDefs(50)  =   "Splits(0).Columns(3).FooterStyle:id=60,.parent=15"
      _StyleDefs(51)  =   "Splits(0).Columns(3).EditorStyle:id=61,.parent=17"
      _StyleDefs(52)  =   "Splits(0).Columns(4).Style:id=46,.parent=13"
      _StyleDefs(53)  =   "Splits(0).Columns(4).HeadingStyle:id=43,.parent=14"
      _StyleDefs(54)  =   "Splits(0).Columns(4).FooterStyle:id=44,.parent=15"
      _StyleDefs(55)  =   "Splits(0).Columns(4).EditorStyle:id=45,.parent=17"
      _StyleDefs(56)  =   "Splits(0).Columns(5).Style:id=32,.parent=13"
      _StyleDefs(57)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=14"
      _StyleDefs(58)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=15"
      _StyleDefs(59)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=17"
      _StyleDefs(60)  =   "Splits(0).Columns(6).Style:id=94,.parent=13"
      _StyleDefs(61)  =   "Splits(0).Columns(6).HeadingStyle:id=91,.parent=14"
      _StyleDefs(62)  =   "Splits(0).Columns(6).FooterStyle:id=92,.parent=15"
      _StyleDefs(63)  =   "Splits(0).Columns(6).EditorStyle:id=93,.parent=17"
      _StyleDefs(64)  =   "Splits(0).Columns(7).Style:id=90,.parent=13"
      _StyleDefs(65)  =   "Splits(0).Columns(7).HeadingStyle:id=87,.parent=14"
      _StyleDefs(66)  =   "Splits(0).Columns(7).FooterStyle:id=88,.parent=15"
      _StyleDefs(67)  =   "Splits(0).Columns(7).EditorStyle:id=89,.parent=17"
      _StyleDefs(68)  =   "Splits(0).Columns(8).Style:id=86,.parent=13"
      _StyleDefs(69)  =   "Splits(0).Columns(8).HeadingStyle:id=83,.parent=14"
      _StyleDefs(70)  =   "Splits(0).Columns(8).FooterStyle:id=84,.parent=15"
      _StyleDefs(71)  =   "Splits(0).Columns(8).EditorStyle:id=85,.parent=17"
      _StyleDefs(72)  =   "Splits(0).Columns(9).Style:id=70,.parent=13"
      _StyleDefs(73)  =   "Splits(0).Columns(9).HeadingStyle:id=67,.parent=14"
      _StyleDefs(74)  =   "Splits(0).Columns(9).FooterStyle:id=68,.parent=15"
      _StyleDefs(75)  =   "Splits(0).Columns(9).EditorStyle:id=69,.parent=17"
      _StyleDefs(76)  =   "Splits(0).Columns(10).Style:id=66,.parent=13"
      _StyleDefs(77)  =   "Splits(0).Columns(10).HeadingStyle:id=63,.parent=14"
      _StyleDefs(78)  =   "Splits(0).Columns(10).FooterStyle:id=64,.parent=15"
      _StyleDefs(79)  =   "Splits(0).Columns(10).EditorStyle:id=65,.parent=17"
      _StyleDefs(80)  =   "Splits(0).Columns(11).Style:id=28,.parent=13"
      _StyleDefs(81)  =   "Splits(0).Columns(11).HeadingStyle:id=25,.parent=14"
      _StyleDefs(82)  =   "Splits(0).Columns(11).FooterStyle:id=26,.parent=15"
      _StyleDefs(83)  =   "Splits(0).Columns(11).EditorStyle:id=27,.parent=17"
      _StyleDefs(84)  =   "Splits(0).Columns(12).Style:id=58,.parent=13"
      _StyleDefs(85)  =   "Splits(0).Columns(12).HeadingStyle:id=55,.parent=14"
      _StyleDefs(86)  =   "Splits(0).Columns(12).FooterStyle:id=56,.parent=15"
      _StyleDefs(87)  =   "Splits(0).Columns(12).EditorStyle:id=57,.parent=17"
      _StyleDefs(88)  =   "Splits(0).Columns(13).Style:id=50,.parent=13"
      _StyleDefs(89)  =   "Splits(0).Columns(13).HeadingStyle:id=47,.parent=14"
      _StyleDefs(90)  =   "Splits(0).Columns(13).FooterStyle:id=48,.parent=15"
      _StyleDefs(91)  =   "Splits(0).Columns(13).EditorStyle:id=49,.parent=17"
      _StyleDefs(92)  =   "Splits(0).Columns(14).Style:id=54,.parent=13"
      _StyleDefs(93)  =   "Splits(0).Columns(14).HeadingStyle:id=51,.parent=14"
      _StyleDefs(94)  =   "Splits(0).Columns(14).FooterStyle:id=52,.parent=15"
      _StyleDefs(95)  =   "Splits(0).Columns(14).EditorStyle:id=53,.parent=17"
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
      Left            =   1170
      Top             =   60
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
      Left            =   60
      OleObjectBlob   =   "LstCatProspectosVenta.frx":5C05
      Top             =   660
   End
   Begin VB.Label TitCerrado 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      Caption         =   "PROSPECTO CERRADO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   240
      Left            =   480
      TabIndex        =   23
      Top             =   2280
      Visible         =   0   'False
      Width           =   2715
   End
   Begin VB.Label Label5 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mes Final"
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
      Left            =   8115
      TabIndex        =   22
      Top             =   1440
      Width           =   855
   End
   Begin VB.Label Label4 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Año Final"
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
      Left            =   8025
      TabIndex        =   20
      Top             =   750
      Width           =   825
   End
   Begin VB.Label Label2 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Estatus"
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
      Left            =   10110
      TabIndex        =   17
      Top             =   720
      Width           =   675
   End
   Begin VB.Label lblMeses 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Año Inicial"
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
      Left            =   6255
      TabIndex        =   12
      Top             =   750
      Width           =   945
   End
   Begin VB.Label lblMes 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Mes Inicial"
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
      Left            =   6330
      TabIndex        =   10
      Top             =   1440
      Width           =   945
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Agentes"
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
      Left            =   4155
      TabIndex        =   7
      Top             =   690
      Width           =   735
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
      Left            =   6330
      TabIndex        =   6
      Top             =   2280
      Width           =   3555
   End
   Begin VB.Label Label1 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Prospectos de Venta"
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
      Left            =   4020
      TabIndex        =   5
      Top             =   150
      Width           =   3375
   End
End
Attribute VB_Name = "LstCatProspectosVenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'***************************************************************************************************************************
' Modulo ------------- : LstCatProspectosVenta
' Desarrollador ------ : Luis Bernardo Gómez Galindo.
' Fecha Creación ----- : 19/05/2011
' Fechas Actualización : 18/01/2012
' Proposito ---------- : Catálogo de Prospectos de Venta
' Nota 1 ------------- : Si el usuario es gerente, se activan los botones "Modificar" y "Baja"
' Nota 2 ------------- : Si el usuario es administrador, se activan: botones "Modificar" y "Baja", Listados de agentes,
'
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

Dim usersesion              As New Procesos

Dim mi_conexion             As ADODB.Connection

Dim mi_recordset            As ADODB.Recordset

Dim Query                   As String

Dim mi_comando              As Command

Dim Error                   As Boolean

Dim registro                As Integer

Public vnAgenteID           As Integer

Public vnGerenteID          As Integer

Public vsNombreAgente       As String

Public vsNombreGerente      As String

Public vsCveGerente         As String

Public vsMesInicial         As String

Public vsMesFinal           As String

Public vsAnioInicial        As String

Public vsAnioFinal          As String

Public vnMesActual          As Integer

Public vsFechaOriginal      As String

Public vnEstatusSeguimiento As Integer

Public vsListaAgentes       As String

Dim vbFiltro                As Boolean

Dim vbAgentes               As Boolean

Public vbGerente            As Boolean

Dim vsFiltro                As String

Public xConta               As Integer

Dim XEmpresaId              As Integer

Const vTitRegs = "Total de registros: "

Private Sub cmbAnioInicial_Click()
    vsAnioInicial = Trim$(cmbAnioInicial.Text)
    Call GeneraFiltro
End Sub

Private Sub cmbAnioFinal_Click()
    vsAnioFinal = Trim$(cmbAnioFinal.Text)
    Call GeneraFiltro
End Sub

Private Sub cmbEstatus_Click()

    If Trim$(cmbEstatus.Text) = "" Then
        vnEstatusSeguimiento = 0
    Else
        vnEstatusSeguimiento = cmbEstatus.ItemData(cmbEstatus.ListIndex)
    End If

    Call GeneraFiltro
End Sub

Private Sub cmbMesInicial_Click()
    vsMesInicial = cmbMesInicial.ItemData(cmbMesInicial.ListIndex)

    If Len(Trim$(vsMesInicial)) < 2 Then vsMesInicial = "0" & vsMesInicial
    Call GeneraFiltro
End Sub

Private Sub cmbMesFinal_Click()
    vsMesFinal = cmbMesFinal.ItemData(cmbMesFinal.ListIndex)

    If Len(Trim$(vsMesFinal)) < 2 Then vsMesFinal = "0" & vsMesFinal
    Call GeneraFiltro
End Sub

Private Sub lstAgentes_ItemCheck(Item As Integer)

    Dim vCont As Integer
    
    Call MarcaAgentes(Item)
    Call GeneraListaAgentes
    Call CargarInformacionInicial
End Sub

Private Sub TDBGrid1_DataSourceChanged(Index As Integer)

    If Not Adodc(0).Recordset.EOF Then
        'Controles1 True 'Controles Principales
        TitRegs.Caption = vTitRegs & Adodc(0).Recordset.RecordCount
        SihayRegsBotones True
    Else
        'Controles1 False 'Controles Principales
        TitRegs.Caption = vTitRegs & "0"
        SihayRegsBotones False
    End If

End Sub

Private Sub TDBGrid1_DblClick(Index As Integer)

    If Not Adodc(0).Recordset.EOF Then
        If Adodc(0).Recordset.Fields("ProspectoCerrado") = "S" Then
            MsgBox "No se puede modificar un prospecto cerrado", Box_Exclamacion, "Validaciòn de registro"
        Else
            Boton_Click 1 'Consultar
        End If
    End If

End Sub

Private Sub TDBGrid1_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)

    If KeyCode = 13 Then
        If Not Adodc(0).Recordset.EOF Then
            'Boton_Click 1 'Consultar
        End If
    End If

End Sub

Private Sub TDBGrid1_RowColChange(Index As Integer, _
                                  LastRow As Variant, _
                                  ByVal LastCol As Integer)

    If Index = 0 Then 'Grid Listado
        If Not Adodc(0).Recordset.EOF Then
            Boton(1).Enabled = IIf(Adodc(0).Recordset.Fields("ProspectoCerrado") = "N", True, False)
            TitCerrado.Visible = IIf(Adodc(0).Recordset.Fields("ProspectoCerrado") = "N", False, True)
        Else
            TitCerrado.Visible = False
        End If
    End If

End Sub

Private Sub Boton_Click(Index As Integer)

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Select Case Index

        Case 0 'Refresh
            TituloMensajeError = "Actualizar Listado"
            RefreshListado

        Case 1 'Consultar
            TituloMensajeError = "Consultando Registro"
            AccionBoton Index

        Case 2 'Nuevo
            TituloMensajeError = "Nuevo Registro"
            AccionBoton Index

        Case 3 'Eliminar
            TituloMensajeError = "Eliminar"
            AccionBoton Index

        Case 4 'Salir
            TituloMensajeError = "Cerrando ventana"
            Unload Me

        Case 5
            frmImprimirProspectosVenta.Show vbModal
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
    
    Set oDatosCatalogo = New cDatosCatalogo
    
    'Obtiene los datos del usuario para definir si es agente y/o gerente; si es gerente tendra privilegios adicionales
    
    Call TraeDatosUsuario

    'Si el usuario es el administrador del sistema, entonces se le da privilegios de gerente
    
    If oUsuario.UsuarioId = 1 Then
        vbGerente = True
        FraGerente.Enabled = False
    Else
        vbGerente = False
    End If
    
    ValoresIniciales 'Inicialización de variables
    ConfigGrid 'Configura las propiedades y columnas del grid
    'Controles1 False 'Controles Principales
    
    vbFiltro = False
    vbAgentes = False
    
    Call LlenaListaAgentes
    Call LlenaAnios
    Call LlenaMeses
    Call LlenaEstatusSeguimiento
    
    vbAgentes = True
    vbFiltro = True
    
    'Concatena los Ids de los agentes seleccionados en la lista de agentes (lstAgentes), esta lista la utilizan en la
    'subrutina "CargarInformacionInicial" para mostrar los prospectos de venta en el listado.
    
    Call GeneraListaAgentes
    
    'Muestra la informacion general de los prospectos de venta en el grid
    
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
  
    Set oDatosCatalogo = Nothing 'Quita el objeto de la memoria
    Set LstCatProspectosVenta = Nothing 'Quita el formulario de la memoria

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
        
        .MarqueeStyle = dbgHighlightRow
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
        .Caption = "Cons": .HeadAlignment = dbgCenter
        .DataField = "Consecutivo": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 500: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(0).Columns(1)
        .Caption = "Agente": .HeadAlignment = dbgCenter
        .DataField = "Agente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1350: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(0).Columns(2)
        .Caption = "Mes": .HeadAlignment = dbgCenter
        .DataField = "MesLetra": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(0).Columns(3)
        .Caption = "Año": .HeadAlignment = dbgCenter
        .DataField = "Anio": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 450: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(0).Columns(4)
        .Caption = "Cliente": .HeadAlignment = dbgCenter
        .DataField = "Cliente": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 3000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(5)
        .Caption = "Monto Aprox": .HeadAlignment = dbgCenter
        .DataField = "Monto": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1200: .NumberFormat = "Currency"
    End With

    With TDBGrid1(0).Splits(1).Columns(6)
        .Caption = "Estatus": .HeadAlignment = dbgCenter
        .DataField = "EstatusSeguimiento": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1200: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(7)
        .Caption = "Contacto": .HeadAlignment = dbgCenter
        .DataField = "Contacto": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(8)
        .Caption = "Telefono": .HeadAlignment = dbgCenter
        .DataField = "Telefono": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1700: .NumberFormat = ""
    End With
  
    With TDBGrid1(0).Splits(1).Columns(9)
        .Caption = "Cerrado Por": .HeadAlignment = dbgCenter
        .DataField = "CerradoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(10)
        .Caption = "Fecha Cierre": .HeadAlignment = dbgCenter
        .DataField = "FechaCierre": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With
    
    With TDBGrid1(0).Splits(1).Columns(11)
        .Caption = "Creado Por": .HeadAlignment = dbgCenter
        .DataField = "CreadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(12)
        .Caption = "Fecha Creacion": .HeadAlignment = dbgCenter
        .DataField = "FechaCreacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 2000: .NumberFormat = ""
    End With
  
    With TDBGrid1(0).Splits(1).Columns(13)
        .Caption = "Modificado Por": .HeadAlignment = dbgCenter
        .DataField = "ModificadoPor": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
        .Width = 1300: .NumberFormat = ""
    End With

    With TDBGrid1(0).Splits(1).Columns(14)
        .Caption = "Fecha Modificacion": .HeadAlignment = dbgCenter
        .DataField = "FechaModificacion": .Alignment = dbgLeft: .DefaultValue = "": .WrapText = False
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

Private Sub CargarInformacionInicial()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If
    
    XEmpresaId = 1
    
    'Obtiene los regs. para el listado
    
    With Adodc(0)
        .ConnectionString = Cad_Conexion_DB
        .RecordSource = "Execute ListadoProspectosVenta '" & Trim$(vsListaAgentes) & "'"
        Set TDBGrid1(0).DataSource = Adodc(0)
        Adodc(0).Refresh

        If Not .Recordset.EOF Then
            ConfigLineaVerticalGrid 0
            SihayRegsBotones True
        Else
            SihayRegsBotones False
        End If

    End With
    
    Call GeneraFiltro
    
    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Informacion Inicial"
    Err.Clear
End Sub

Private Sub SihayRegsBotones(pvalor As Boolean)
    'Si el usuario es gerente, se activan los botones "Modificar" y "Baja", este último no esta visible y no se activa en ningun momento
    
    If pvalor Then
        Boton(0).Enabled = True 'Refresh
        Boton(1).Enabled = True 'Consultar
        Boton(2).Enabled = True 'Nuevo
        
        If vbGerente Then
            Boton(3).Enabled = True 'Eliminar
        Else
            Boton(3).Enabled = False 'Eliminar
        End If
        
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

    Dim Resp    As Integer

    Dim vsQuery As String

    Dim vsFecha As String
    
    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Dim vAccionBoton As String
    
    vsFechaOriginal = vsAnioInicial & vsMesInicial & "01"
    
    Select Case pvalor

        Case 1 'Consultar
            vAccionBoton = "C"

        Case 2 'Nuevo
            vAccionBoton = "N"

        Case 3 'Eliminar
            vAccionBoton = "E"
            Resp = MsgBox("¿Estás seguro de eliminar el Prospecto de venta?", vbYesNo + vbExclamation, "Aviso")

            If Resp = vbYes Then
                vsQuery = "Exec EliminarProspectoVenta " & Adodc(0).Recordset.Fields("ProspectoVentaID") & ", '" & Trim(oUsuario.Usuario) & "', " & Adodc(0).Recordset.Fields("AgenteID") & ", '" & vsFechaOriginal & "'"
                Call usersesion.EliminarDatos(vsQuery, mi_conexion, mi_comando, registro, False)
                
                GoTo RefrescarListado
            End If

            Exit Sub

    End Select
    
    '        Call LlenaAnios
    
    With oDatosCatalogo
        .RegistroId = IIf(Adodc(0).Recordset.EOF, 0, Adodc(0).Recordset.Fields("ProspectoVentaId"))
        .Empresa = XEmpresaId
        .Usuario = Trim(oUsuario.Usuario)
        .Boton = vAccionBoton
    End With

    Load CatProspectosVenta
    CatProspectosVenta.Show vbModal
        
RefrescarListado:
    
    RefreshListado

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, ""
    Err.Clear
End Sub

Public Sub RefreshListado()

    If CompruebaError Then

        On Error GoTo EtiquetaError

    End If

    Adodc(0).Refresh
    CargarInformacionInicial

    Exit Sub

EtiquetaError:
    MsgBox "Se origino en " & Err.Source & Chr(10) & Chr(10) & "Error # " & Err.Number & " " & Err.Description, Box_Error, "Actualizacion Listado"
    Err.Clear
End Sub

Private Sub LlenaListaAgentes()
    Query = "Exec ListadoAgentes"
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    lstAgentes.Clear
  
    lstAgentes.AddItem "TODOS"
    lstAgentes.ItemData(lstAgentes.NewIndex) = 0
  
    Do While Not mi_recordset.EOF
        lstAgentes.AddItem mi_recordset("NombreAgente").value
        lstAgentes.ItemData(lstAgentes.NewIndex) = mi_recordset.Fields("AgenteID")

        If mi_recordset.Fields("AgenteId") = vnAgenteID Then lstAgentes.Selected(lstAgentes.ListCount - 1) = True
        mi_recordset.MoveNext
    Loop
  
    If oUsuario.UsuarioId = 1 Then
        lstAgentes.Enabled = True
    Else
        lstAgentes.Enabled = False
    End If

End Sub

Private Sub LlenaMeses()

    Dim vnCont As Integer
  
    For vnCont = 1 To 12

        Select Case vnCont

            Case 1
                cmbMesInicial.AddItem "Enero"
                cmbMesFinal.AddItem "Enero"

            Case 2
                cmbMesInicial.AddItem "Febrero"
                cmbMesFinal.AddItem "Febrero"

            Case 3
                cmbMesInicial.AddItem "Marzo"
                cmbMesFinal.AddItem "Marzo"

            Case 4
                cmbMesInicial.AddItem "Abril"
                cmbMesFinal.AddItem "Abril"

            Case 5
                cmbMesInicial.AddItem "Mayo"
                cmbMesFinal.AddItem "Mayo"

            Case 6
                cmbMesInicial.AddItem "Junio"
                cmbMesFinal.AddItem "Junio"

            Case 7
                cmbMesInicial.AddItem "Julio"
                cmbMesFinal.AddItem "Julio"

            Case 8
                cmbMesInicial.AddItem "Agosto"
                cmbMesFinal.AddItem "Agosto"

            Case 9
                cmbMesInicial.AddItem "Septiembre"
                cmbMesFinal.AddItem "Septiembre"

            Case 10
                cmbMesInicial.AddItem "Octubre"
                cmbMesFinal.AddItem "Octubre"

            Case 11
                cmbMesInicial.AddItem "Noviembre"
                cmbMesFinal.AddItem "Noviembre"

            Case 12
                cmbMesInicial.AddItem "Diciembre"
                cmbMesFinal.AddItem "Diciembre"
        End Select

        cmbMesInicial.ItemData(cmbMesInicial.NewIndex) = vnCont
        cmbMesFinal.ItemData(cmbMesFinal.NewIndex) = vnCont
    Next vnCont
  
    cmbMesInicial.ListIndex = 0 'Muestra en el combo Enero
    cmbMesFinal.ListIndex = 11  'Muestra en el combo Diciembre
End Sub

Private Sub LlenaAnios()
    Query = "Exec ListadoAniosProspectosVenta"
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    If Not (mi_recordset.EOF And mi_recordset.BOF) Then
        vnMesActual = mi_recordset.Fields("MesActual")
    End If
  
    Do While Not mi_recordset.EOF
        cmbAnioInicial.AddItem mi_recordset("Anio").value
        cmbAnioFinal.AddItem mi_recordset("Anio").value
        
        mi_recordset.MoveNext
    Loop
  
    If cmbAnioInicial.ListCount > 0 Then
        cmbAnioInicial.ListIndex = 0
        cmbAnioFinal.ListIndex = 0
    End If

End Sub

Private Sub TraeDatosUsuario()
    'Obtiene los datos del usuario para definir si es agente y/o gerente; si es gerente tendra privilegios adicionales
    
    Query = "Exec ConsultaAgenteIDGerenteID " & oUsuario.UsuarioId
  
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False, False)
  
    If Not (mi_recordset.EOF And mi_recordset.EOF) Then
    
        vnAgenteID = mi_recordset.Fields("AgenteID")
        vsNombreAgente = mi_recordset.Fields("NombreAgente")
        vnGerenteID = mi_recordset.Fields("GerenteID")
        vsNombreGerente = mi_recordset.Fields("NombreGerente")
        vsCveGerente = DesencriptaCadena(mi_recordset.Fields("CveAutorizacion"))
    
        'Si el usuario NO es gerente, se desactiva el textbox que permite la captura de la clave de gerente
        
        If oUsuario.UsuarioId <> 1 Then
            If vsCveGerente = "" Then FraGerente.Visible = False
        End If
    End If
  
End Sub

Private Sub txtCveGerente_KeyPress(KeyAscii As Integer)

    If KeyAscii = 13 Then
        If Trim$(txtCveGerente.Text) = vsCveGerente Then
            vbGerente = True
            lstAgentes.Enabled = True
            FraGerente.Visible = False
            Call RefreshListado
        Else
            MsgBox "Clave Equivocada", vbOKOnly + vbExclamation
        End If
    End If

End Sub

Private Sub GeneraFiltro()

    Dim vCont As Integer
  
    If Trim(vsAnioInicial) = "" Or Trim(vsMesInicial) = "" Or Trim(vsAnioFinal) = "" Or Trim(vsMesFinal) = "" Then Exit Sub
  
    vsFiltro = ""
  
    vsFiltro = vsFiltro & "Anio >= " & Val(vsAnioInicial) & " AND Anio <= " & Val(vsAnioFinal) & " AND Mes >= " & Val(vsMesInicial) & " AND Mes <= " & Val(vsMesFinal)
  
    If Trim$(cmbEstatus.Text) <> "TODOS" And Trim$(cmbEstatus.Text) <> "" Then
        vsFiltro = vsFiltro & " AND EstatusSeguimientoID = " & cmbEstatus.ItemData(cmbEstatus.ListIndex)
    End If
  
    If vbFiltro Then
        Adodc(0).Recordset.Filter = vsFiltro
        TDBGrid1_DataSourceChanged (0)
    Else

        Exit Sub

    End If
  
    If Adodc(0).Recordset.RecordCount > 0 Then
        SihayRegsBotones True
    Else
        SihayRegsBotones False
    End If

End Sub

Private Sub LlenaEstatusSeguimiento()
    Query = "Exec ListadoEstatusSeguimiento " & oDatosCatalogo.Empresa
  
    Call usersesion.Consulta(Query, mi_conexion, mi_recordset, False)
  
    cmbEstatus.Clear
  
    cmbEstatus.AddItem ("TODOS")
    cmbEstatus.ItemData(cmbEstatus.NewIndex) = 0
  
    If mi_recordset.EOF And mi_recordset.BOF Then
        MsgBox "No existen estatus de seguimiento.", vbOKOnly + vbExclamation

        Exit Sub

    End If
  
    Do While Not mi_recordset.EOF
        cmbEstatus.AddItem (mi_recordset.Fields("Descripcion"))
        cmbEstatus.ItemData(cmbEstatus.NewIndex) = mi_recordset.Fields("EstatusSeguimientoID")
        
        mi_recordset.MoveNext
    Loop
  
    cmbEstatus.ListIndex = 0 'Muestra en el combo "TODOS"
End Sub

Private Sub MarcaAgentes(pnElemento As Integer)

    Dim vnCont   As Integer

    Dim vbActivo As Boolean
  
    If vbAgentes Then
        If pnElemento = 0 Then
            vbActivo = lstAgentes.Selected(0)

            For vnCont = 1 To lstAgentes.ListCount - 1
                lstAgentes.Selected(vnCont) = vbActivo
            Next vnCont

        Else
            vbActivo = True

            For vnCont = 1 To lstAgentes.ListCount - 1

                If Not (lstAgentes.Selected(vnCont)) Then
                    vbActivo = False

                    Exit For

                End If

            Next vnCont

            lstAgentes.Selected(0) = vbActivo
        End If
    End If

End Sub

Private Sub GeneraListaAgentes()

    Dim vCont As Integer

    vsListaAgentes = ""
  
    For vCont = 1 To lstAgentes.ListCount - 1

        If lstAgentes.Selected(vCont) Then vsListaAgentes = vsListaAgentes & lstAgentes.ItemData(vCont) & ","
    Next vCont
  
    If Trim$(vsListaAgentes) <> "" Then
        vsListaAgentes = Trim$(vsListaAgentes)
        vsListaAgentes = Left$(vsListaAgentes, Len(vsListaAgentes) - 1)
    Else
        vsListaAgentes = "-1"
    End If

End Sub
