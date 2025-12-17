VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CATALOGO_DE_PRENDAS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Catalogo de Prendas"
   ClientHeight    =   8490
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   11400
   BeginProperty Font 
      Name            =   "MS Serif"
      Size            =   18
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "frmprendas.frx":0000
   LinkTopic       =   "Form4"
   LockControls    =   -1  'True
   Moveable        =   0   'False
   Picture         =   "frmprendas.frx":030A
   ScaleHeight     =   8490
   ScaleWidth      =   11400
   StartUpPosition =   2  'CenterScreen
   WhatsThisHelp   =   -1  'True
   WindowState     =   2  'Maximized
   Begin VB.CommandButton cmdCopiar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Copiar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   6240
      MouseIcon       =   "frmprendas.frx":20DFB8
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":20E2C2
      Style           =   1  'Graphical
      TabIndex        =   79
      ToolTipText     =   "Copiar datos a un modelo nuevo"
      Top             =   720
      Width           =   735
   End
   Begin VB.ComboBox CboPrenda 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   315
      ItemData        =   "frmprendas.frx":20E5CC
      Left            =   1320
      List            =   "frmprendas.frx":20E5CE
      TabIndex        =   69
      Top             =   1320
      Width           =   1455
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "Cerrar"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   9600
      MouseIcon       =   "frmprendas.frx":20E5D0
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":20E8DA
      Style           =   1  'Graphical
      TabIndex        =   13
      ToolTipText     =   "Salir de la Ventana"
      Top             =   720
      Width           =   735
   End
   Begin VB.CommandButton cmdInforme 
      BackColor       =   &H00DAC5AD&
      Caption         =   " &Ficha Técnica"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   8400
      MouseIcon       =   "frmprendas.frx":20EBE4
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":20EEEE
      Style           =   1  'Graphical
      TabIndex        =   12
      ToolTipText     =   "Vista Previa del Informe"
      Top             =   720
      Width           =   855
   End
   Begin VB.CommandButton cmdEliminar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Eliminar Prenda"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   7320
      MouseIcon       =   "frmprendas.frx":20F383
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":20F68D
      Style           =   1  'Graphical
      TabIndex        =   11
      ToolTipText     =   "Eliminar un Registro"
      Top             =   720
      Width           =   735
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Guardar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   5160
      MouseIcon       =   "frmprendas.frx":20FAF9
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":20FE03
      Style           =   1  'Graphical
      TabIndex        =   10
      ToolTipText     =   "Guardar un Registro"
      Top             =   720
      Width           =   735
   End
   Begin VB.CommandButton cmdBuscar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   4080
      MouseIcon       =   "frmprendas.frx":2102CA
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":2105D4
      Style           =   1  'Graphical
      TabIndex        =   9
      ToolTipText     =   "Buscar un Registro"
      Top             =   720
      Width           =   735
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00DAC5AD&
      Caption         =   "&Agregar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   3000
      MouseIcon       =   "frmprendas.frx":210B17
      MousePointer    =   99  'Custom
      Picture         =   "frmprendas.frx":210E21
      Style           =   1  'Graphical
      TabIndex        =   8
      ToolTipText     =   "Agregar un Registro"
      Top             =   720
      Width           =   735
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   1320
      TabIndex        =   0
      Top             =   960
      Width           =   1215
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6135
      Index           =   0
      Left            =   0
      TabIndex        =   7
      Top             =   1800
      Width           =   12120
      _ExtentX        =   21378
      _ExtentY        =   10821
      _Version        =   393216
      MousePointer    =   99
      Tabs            =   4
      TabsPerRow      =   4
      TabHeight       =   520
      BackColor       =   11846864
      MouseIcon       =   "frmprendas.frx":2112BB
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      TabCaption(0)   =   "Datos Generales"
      TabPicture(0)   =   "frmprendas.frx":2115D5
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image4"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Label12"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Label11"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Label10"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "Label5"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "Label4"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "Label3"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Label2"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Label49"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "LLargo"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "LClave"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "LCveprenda"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "Label6"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).Control(13)=   "FechaBaja"
      Tab(0).Control(13).Enabled=   0   'False
      Tab(0).Control(14)=   "Picture1"
      Tab(0).Control(14).Enabled=   0   'False
      Tab(0).Control(15)=   "Picture2"
      Tab(0).Control(15).Enabled=   0   'False
      Tab(0).Control(16)=   "Text15"
      Tab(0).Control(16).Enabled=   0   'False
      Tab(0).Control(17)=   "Text14"
      Tab(0).Control(17).Enabled=   0   'False
      Tab(0).Control(18)=   "Text5"
      Tab(0).Control(18).Enabled=   0   'False
      Tab(0).Control(19)=   "Text4"
      Tab(0).Control(19).Enabled=   0   'False
      Tab(0).Control(20)=   "Text3"
      Tab(0).Control(20).Enabled=   0   'False
      Tab(0).Control(21)=   "cmdBusquedaAvanzada"
      Tab(0).Control(21).Enabled=   0   'False
      Tab(0).Control(22)=   "Text2"
      Tab(0).Control(22).Enabled=   0   'False
      Tab(0).Control(23)=   "ComboRuta"
      Tab(0).Control(23).Enabled=   0   'False
      Tab(0).Control(24)=   "Combo3"
      Tab(0).Control(24).Enabled=   0   'False
      Tab(0).Control(25)=   "CboClave"
      Tab(0).Control(25).Enabled=   0   'False
      Tab(0).Control(26)=   "Check1"
      Tab(0).Control(26).Enabled=   0   'False
      Tab(0).Control(27)=   "chkImprimirEtiquetas"
      Tab(0).Control(27).Enabled=   0   'False
      Tab(0).Control(28)=   "Text6"
      Tab(0).Control(28).Enabled=   0   'False
      Tab(0).ControlCount=   29
      TabCaption(1)   =   "Datos de Confección"
      TabPicture(1)   =   "frmprendas.frx":211AF7
      Tab(1).ControlEnabled=   0   'False
      Tab(1).Control(0)=   "Image5"
      Tab(1).Control(1)=   "Label16"
      Tab(1).Control(2)=   "Label17"
      Tab(1).Control(3)=   "Text17"
      Tab(1).Control(4)=   "Text16"
      Tab(1).ControlCount=   5
      TabCaption(2)   =   "Lista de Materiales"
      TabPicture(2)   =   "frmprendas.frx":211EFA
      Tab(2).ControlEnabled=   0   'False
      Tab(2).Control(0)=   "Frame1"
      Tab(2).Control(1)=   "Label15"
      Tab(2).Control(2)=   "Label45"
      Tab(2).Control(3)=   "Image6"
      Tab(2).ControlCount=   4
      TabCaption(3)   =   "Piezas de Patronaje"
      TabPicture(3)   =   "frmprendas.frx":212300
      Tab(3).ControlEnabled=   0   'False
      Tab(3).Control(0)=   "Frame2"
      Tab(3).Control(1)=   "Label50"
      Tab(3).Control(2)=   "Label46"
      Tab(3).Control(3)=   "Image3"
      Tab(3).ControlCount=   4
      Begin VB.TextBox Text6 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7740
         MaxLength       =   40
         TabIndex        =   88
         Top             =   1080
         Width           =   3435
      End
      Begin VB.CheckBox chkImprimirEtiquetas 
         BackColor       =   &H00E0D3C5&
         Caption         =   "ImprimirEtiquetas"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4530
         TabIndex        =   87
         Top             =   4770
         Width           =   1695
      End
      Begin VB.CheckBox Check1 
         BackColor       =   &H00E0D3C5&
         Caption         =   "Dar de baja la Prenda"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   8760
         TabIndex        =   85
         Top             =   5280
         Width           =   1695
      End
      Begin VB.ComboBox CboClave 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "frmprendas.frx":2126D8
         Left            =   4680
         List            =   "frmprendas.frx":2126DA
         Style           =   2  'Dropdown List
         TabIndex        =   71
         Top             =   5400
         Width           =   1455
      End
      Begin VB.ComboBox Combo3 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "frmprendas.frx":2126DC
         Left            =   1800
         List            =   "frmprendas.frx":2126DE
         Style           =   2  'Dropdown List
         TabIndex        =   70
         Top             =   5400
         Width           =   1455
      End
      Begin VB.ComboBox ComboRuta 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         ItemData        =   "frmprendas.frx":2126E0
         Left            =   10440
         List            =   "frmprendas.frx":21270E
         Style           =   2  'Dropdown List
         TabIndex        =   67
         Top             =   4740
         Width           =   615
      End
      Begin VB.TextBox Text2 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7740
         TabIndex        =   1
         Top             =   720
         Width           =   3435
      End
      Begin VB.CommandButton cmdBusquedaAvanzada 
         BackColor       =   &H00DAC5AD&
         Caption         =   "Consulta de Prendas dadas de Baja"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   525
         Left            =   6360
         MouseIcon       =   "frmprendas.frx":212798
         MousePointer    =   99  'Custom
         Style           =   1  'Graphical
         TabIndex        =   58
         Top             =   5400
         Width           =   1695
      End
      Begin VB.Frame Frame2 
         Caption         =   "Frame1"
         Height          =   5535
         Left            =   -73200
         TabIndex        =   39
         Top             =   720
         Width           =   8535
         Begin VB.ComboBox Combo2 
            BackColor       =   &H0093BE89&
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   240
            TabIndex        =   78
            Top             =   5040
            Width           =   855
         End
         Begin VB.TextBox Text18 
            Alignment       =   2  'Center
            BackColor       =   &H0093BE89&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1200
            MousePointer    =   3  'I-Beam
            TabIndex        =   76
            Text            =   "0"
            Top             =   5040
            Width           =   735
         End
         Begin VB.TextBox Text20 
            Alignment       =   2  'Center
            BackColor       =   &H0093BE89&
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   2160
            MousePointer    =   3  'I-Beam
            TabIndex        =   75
            Text            =   "0"
            Top             =   5040
            Width           =   855
         End
         Begin VB.TextBox Text21 
            Alignment       =   2  'Center
            BackColor       =   &H0093BE89&
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   3000
            MousePointer    =   3  'I-Beam
            TabIndex        =   74
            Text            =   "0"
            Top             =   5040
            Width           =   855
         End
         Begin MSFlexGridLib.MSFlexGrid Grid5 
            Height          =   975
            Left            =   0
            TabIndex        =   48
            Top             =   3840
            Width           =   3975
            _ExtentX        =   7011
            _ExtentY        =   1720
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Serif"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSFlexGridLib.MSFlexGrid Grid3 
            Height          =   5415
            Left            =   0
            TabIndex        =   45
            Top             =   0
            Width           =   8535
            _ExtentX        =   15055
            _ExtentY        =   9551
            _Version        =   393216
            BackColor       =   -2147483648
            BackColorSel    =   16777215
            ForeColorSel    =   0
            BackColorBkg    =   -2147483648
            GridColor       =   16761024
            GridColorFixed  =   16777215
            AllowUserResizing=   1
            MousePointer    =   99
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MouseIcon       =   "frmprendas.frx":212AA2
         End
         Begin VB.Label Label39 
            Caption         =   "Label39"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4560
            TabIndex        =   54
            Top             =   1080
            Width           =   615
         End
         Begin VB.Label Label40 
            Caption         =   "Label40"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4560
            TabIndex        =   53
            Top             =   1320
            Width           =   615
         End
         Begin VB.Label Label41 
            Caption         =   "Label41"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4560
            TabIndex        =   52
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label42 
            Caption         =   "Label42"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   4560
            TabIndex        =   51
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label33 
            Caption         =   "Label33"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   3600
            TabIndex        =   46
            Top             =   2280
            Width           =   615
         End
         Begin VB.Label Label32 
            Caption         =   "Label32"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3600
            TabIndex        =   44
            Top             =   2040
            Width           =   615
         End
         Begin VB.Label Label20 
            BackStyle       =   0  'Transparent
            Caption         =   "Label20"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3600
            TabIndex        =   43
            Top             =   1320
            Width           =   735
         End
         Begin VB.Label Label21 
            BackStyle       =   0  'Transparent
            Caption         =   "Label21"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3600
            TabIndex        =   42
            Top             =   1560
            Width           =   735
         End
         Begin VB.Label Label22 
            BackStyle       =   0  'Transparent
            Caption         =   "Label22"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3600
            TabIndex        =   41
            Top             =   1800
            Width           =   615
         End
         Begin VB.Label Label19 
            BackStyle       =   0  'Transparent
            Caption         =   "Label19"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   3600
            TabIndex        =   40
            Top             =   1080
            Width           =   615
         End
      End
      Begin VB.Frame Frame1 
         Caption         =   "Frame1"
         Height          =   5535
         Left            =   -73920
         TabIndex        =   25
         Top             =   720
         Width           =   9975
         Begin VB.ComboBox Combo1 
            BackColor       =   &H00B49A78&
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   120
            TabIndex        =   77
            Top             =   4920
            Width           =   1095
         End
         Begin MSFlexGridLib.MSFlexGrid Grid4 
            Height          =   975
            Left            =   0
            TabIndex        =   47
            Top             =   3840
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   1720
            _Version        =   393216
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Serif"
               Size            =   6
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin VB.TextBox Text19 
            Alignment       =   2  'Center
            BackColor       =   &H00B49A78&
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   1320
            MousePointer    =   3  'I-Beam
            TabIndex        =   38
            Text            =   "0"
            Top             =   4920
            Width           =   735
         End
         Begin MSFlexGridLib.MSFlexGrid Grid2 
            Height          =   5415
            Left            =   0
            TabIndex        =   33
            Top             =   0
            Width           =   9975
            _ExtentX        =   17595
            _ExtentY        =   9551
            _Version        =   393216
            BackColor       =   -2147483648
            BackColorSel    =   16777215
            ForeColorSel    =   0
            BackColorBkg    =   -2147483648
            GridColor       =   16761024
            GridColorFixed  =   16777215
            AllowUserResizing=   1
            MousePointer    =   99
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            MouseIcon       =   "frmprendas.frx":212C04
         End
         Begin VB.Label Label37 
            Caption         =   "Label37"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6120
            TabIndex        =   50
            Top             =   2160
            Width           =   735
         End
         Begin VB.Label Label38 
            Caption         =   "Label38"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6120
            TabIndex        =   49
            Top             =   1800
            Width           =   735
         End
         Begin VB.Label Label14 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Label14"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6240
            TabIndex        =   35
            Top             =   120
            Width           =   975
         End
         Begin VB.Label Label31 
            Caption         =   "Label31"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6480
            TabIndex        =   37
            Top             =   1200
            Width           =   615
         End
         Begin VB.Label Label30 
            Caption         =   "Label30"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6480
            TabIndex        =   36
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Label18"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   6360
            TabIndex        =   34
            Top             =   480
            Width           =   855
         End
         Begin VB.Label Label23 
            Caption         =   "Label23"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   32
            Top             =   120
            Width           =   615
         End
         Begin VB.Label Label24 
            Caption         =   "Label24"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   31
            Top             =   480
            Width           =   615
         End
         Begin VB.Label Label25 
            Caption         =   "Label25"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   30
            Top             =   840
            Width           =   615
         End
         Begin VB.Label Label26 
            Caption         =   "Label26"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   29
            Top             =   1200
            Width           =   735
         End
         Begin VB.Label Label27 
            Caption         =   "Label27"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   28
            Top             =   1560
            Width           =   615
         End
         Begin VB.Label Label28 
            Caption         =   "Label28"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   27
            Top             =   1920
            Width           =   735
         End
         Begin VB.Label Label29 
            Caption         =   "Label29"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   5400
            TabIndex        =   26
            Top             =   2280
            Width           =   615
         End
      End
      Begin VB.TextBox Text3 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   480
         MultiLine       =   -1  'True
         TabIndex        =   16
         Top             =   960
         Width           =   2055
      End
      Begin VB.TextBox Text4 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   3480
         TabIndex        =   15
         Top             =   960
         Width           =   2055
      End
      Begin VB.TextBox Text16 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2895
         Left            =   -74400
         MousePointer    =   3  'I-Beam
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   5
         Top             =   960
         Width           =   10455
      End
      Begin VB.TextBox Text17 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1095
         Left            =   -74400
         MousePointer    =   3  'I-Beam
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   6
         Top             =   4680
         Width           =   10335
      End
      Begin VB.TextBox Text5 
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   2205
         Left            =   6180
         MousePointer    =   3  'I-Beam
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   2
         Top             =   1740
         Width           =   4995
      End
      Begin VB.TextBox Text14 
         Alignment       =   2  'Center
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   7320
         MousePointer    =   3  'I-Beam
         TabIndex        =   3
         Text            =   "0"
         Top             =   4740
         Width           =   1335
      End
      Begin VB.TextBox Text15 
         Alignment       =   2  'Center
         BackColor       =   &H00E0D3C5&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   8760
         MousePointer    =   3  'I-Beam
         TabIndex        =   4
         Text            =   "0"
         Top             =   4740
         Width           =   1335
      End
      Begin VB.PictureBox Picture2 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00E0D3C5&
         Height          =   3015
         Left            =   3480
         ScaleHeight     =   2955
         ScaleWidth      =   1995
         TabIndex        =   56
         Top             =   960
         Width           =   2055
      End
      Begin VB.PictureBox Picture1 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00E0D3C5&
         Height          =   3015
         Left            =   480
         ScaleHeight     =   2955
         ScaleWidth      =   1995
         TabIndex        =   57
         Top             =   960
         Width           =   2055
      End
      Begin MSComCtl2.DTPicker FechaBaja 
         Height          =   285
         Left            =   9060
         TabIndex        =   86
         Top             =   5580
         Width           =   1305
         _ExtentX        =   2302
         _ExtentY        =   503
         _Version        =   393216
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   176029697
         CurrentDate     =   40696
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nota Especial:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   6180
         TabIndex        =   89
         Top             =   1080
         Width           =   1035
      End
      Begin VB.Label Label50 
         BackStyle       =   0  'Transparent
         Caption         =   "Para eliminar una(s) Pza(s) Patronajes(s) selecciona la(s) fila(s) y oprime la tecla de Supr y realiza la acción"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -74160
         TabIndex        =   84
         Top             =   360
         Width           =   11775
      End
      Begin VB.Label Label15 
         BackStyle       =   0  'Transparent
         Caption         =   "Para eliminar un(os) material(es) selecciona la(s) fila(s) y oprime la tecla de Supr y realiza la acción"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -73920
         TabIndex        =   83
         Top             =   360
         Width           =   11775
      End
      Begin VB.Label LCveprenda 
         Caption         =   "Label50"
         Height          =   255
         Left            =   4320
         TabIndex        =   73
         Top             =   5970
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label LClave 
         BackStyle       =   0  'Transparent
         Caption         =   "Cve Prenda Prod:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3360
         TabIndex        =   72
         Top             =   5400
         Width           =   1335
      End
      Begin VB.Label LLargo 
         BackStyle       =   0  'Transparent
         Caption         =   "Tipo de Largo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   480
         TabIndex        =   68
         Top             =   5400
         Width           =   1215
      End
      Begin VB.Label Label49 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Clave Ruta:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   10320
         TabIndex        =   66
         Top             =   4380
         Width           =   855
      End
      Begin VB.Label Label2 
         BackStyle       =   0  'Transparent
         Caption         =   "Descripcion Prenda:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   6180
         TabIndex        =   65
         Top             =   720
         Width           =   1455
      End
      Begin VB.Label Label46 
         Caption         =   "Label46"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73200
         TabIndex        =   61
         Top             =   6120
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label45 
         Caption         =   "Label45"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   -73920
         TabIndex        =   60
         Top             =   6000
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Frente"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1200
         TabIndex        =   22
         Top             =   720
         Width           =   615
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Espalda/Trasero"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   3720
         TabIndex        =   21
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label17 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Marcadores"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -69720
         TabIndex        =   24
         Top             =   4200
         Width           =   2055
      End
      Begin VB.Label Label16 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Detalle de Confección"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   -70920
         TabIndex        =   23
         Top             =   600
         Width           =   4935
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Detalle de la Prenda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   6240
         TabIndex        =   20
         Top             =   1500
         Width           =   4935
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Forro"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   9240
         TabIndex        =   19
         Top             =   4380
         Width           =   375
      End
      Begin VB.Label Label11 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Tela"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7800
         TabIndex        =   18
         Top             =   4380
         Width           =   375
      End
      Begin VB.Label Label12 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         Caption         =   "Consumo por Prenda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7320
         TabIndex        =   17
         Top             =   4080
         Width           =   2775
      End
      Begin VB.Image Image5 
         Height          =   10725
         Left            =   -75000
         Picture         =   "frmprendas.frx":212D66
         Top             =   360
         Width           =   15060
      End
      Begin VB.Image Image6 
         Height          =   10725
         Left            =   -75000
         Picture         =   "frmprendas.frx":420A14
         Top             =   360
         Width           =   15060
      End
      Begin VB.Image Image3 
         Height          =   10725
         Left            =   -75000
         Picture         =   "frmprendas.frx":62E6C2
         Top             =   360
         Width           =   15060
      End
      Begin VB.Image Image4 
         Height          =   10725
         Left            =   0
         Picture         =   "frmprendas.frx":83C370
         Top             =   360
         Width           =   15060
      End
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   3120
      Picture         =   "frmprendas.frx":A4A01E
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   62
      Top             =   840
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture4 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   5280
      Picture         =   "frmprendas.frx":A4A4B8
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   63
      Top             =   840
      Visible         =   0   'False
      Width           =   540
   End
   Begin VB.PictureBox Picture5 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   4080
      Picture         =   "frmprendas.frx":A4A7C2
      ScaleHeight     =   390
      ScaleWidth      =   465
      TabIndex        =   64
      Top             =   840
      Visible         =   0   'False
      Width           =   525
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmprendas.frx":A4AD05
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   82
      Top             =   8220
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "07/09/2015"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   14446
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "04:30 p.m."
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Image Image8 
      Height          =   1815
      Left            =   10560
      Picture         =   "frmprendas.frx":A4AF39
      Stretch         =   -1  'True
      Top             =   0
      Width           =   1485
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "No. Prenda:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   81
      Top             =   960
      Width           =   975
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Tipo de Prenda:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   80
      Top             =   1320
      Width           =   1215
   End
   Begin VB.Image Image1 
      Height          =   735
      Left            =   240
      Picture         =   "frmprendas.frx":A63A97
      Stretch         =   -1  'True
      Top             =   120
      Width           =   1905
   End
   Begin VB.Label Label44 
      BackStyle       =   0  'Transparent
      Caption         =   "Label44"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3000
      TabIndex        =   59
      Top             =   600
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label43 
      BackStyle       =   0  'Transparent
      Caption         =   "Label43"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3120
      TabIndex        =   55
      Top             =   960
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.Label Label13 
      BackStyle       =   0  'Transparent
      Caption         =   "Label13"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2520
      TabIndex        =   14
      Top             =   960
      Visible         =   0   'False
      Width           =   615
   End
End
Attribute VB_Name = "CATALOGO_DE_PRENDAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'******************** PROGRAMA CATALOGO DE PRENDAS ******************************'
'********************************************************************************'
'Descripción: Programa para agregar, modificar, buscar y eliminar una prenda de la
'             de la Base de datos en las tablas TPrendas, THabilitacion, TTrazo.
'
'Observaciones:
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'

Option Explicit

Private Declare Function GetSystemDirectory _
                Lib "kernel32" _
                Alias "GetSystemDirectoryA" (ByVal lpBuffer As String, _
                                             ByVal nSize As Long) As Long

Private Declare Function SendMessage _
                Lib "user32" _
                Alias "SendMessageA" (ByVal hwnd As Long, _
                                      ByVal wMsg As Long, _
                                      ByVal wParam As Long, _
                                      lParam As Any) As Long

Private Const CB_FINDSTRING = &H14C

Private Const CB_ERR = (-1)

Private m_bEditFromCode As Boolean

Dim objAccess As Access.Application

Dim usersesion         As New Procesos

Dim mi_conexion        As ADODB.Connection

Dim mi_recordset       As ADODB.Recordset

Dim Query              As String

Dim mi_comando         As Command

Dim Error              As Boolean

Dim registro           As Integer

Dim vsFechaHoy         As String

Dim NoPrenda           As String

Dim CargaDibujoFrente  As String

Dim CargaDibujoEspalda As String

Dim strNombreArchivo1  As String

Dim strNombreArchivo2  As String

Dim strDirectorio      As String

Dim objeto

Private sFicDatos      As String         ' Fichero con los datos del grid

Const cNuevaFila       As String = ">>*"  ' Para indicar que es una nueva fila

Const cNuevaFila1      As String = ">>*"  ' Para indicar que es una nueva fila

Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)

Dim nohay              As Integer, nohay1 As Integer

Dim tampocohay         As Integer

Dim vFamPrendaId       As Integer

Private Sub CboPrenda_Click()
    vFamPrendaId = CboPrenda.ItemData(CboPrenda.ListIndex) 'Familia Prenda
    CboPrenda_Validate False
End Sub

Private Sub CboPrenda_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub CboPrenda_Validate(Cancel As Boolean)

    Dim vFamTipoPrenda As String
    
    'Busca la descripcion corta de la prenda
                    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute BuscarFamiliaPrenda " & vFamPrendaId & "", mi_conexion, mi_recordset, False, False)

    If Not mi_recordset.EOF Then
        vFamTipoPrenda = Trim(mi_recordset.Fields("Descripcion"))
    Else
        vFamTipoPrenda = ""
    End If
    
    If CboPrenda.Text <> "" Then
        If Trim(CboPrenda.Text) Like "*Saco*" Or Trim(CboPrenda.Text) Like "*Chaleco*" Or Trim(CboPrenda.Text) Like "*Abrigo*" Or Trim(CboPrenda.Text) Like "*Gabardina*" Then
            Text2.Text = vFamTipoPrenda & " Modelo " & Text1.Text
            LLargo.Visible = True
            Combo3.Visible = True
            llenaComboClave
            LClave.Visible = False
            CboClave.Visible = False
        ElseIf Trim(CboPrenda.Text) Like "*Pantalón*" Or Trim(CboPrenda.Text) Like "*Falda*" Then
            Text2.Text = vFamTipoPrenda & " Modelo " & Text1.Text
            LlenaCombo3
            LLargo.Visible = False
            Combo3.Visible = False
            LClave.Visible = True
            CboClave.Visible = True
        Else
            Text2.Text = vFamTipoPrenda & " Modelo " & Text1.Text
            LlenaCombo3
            llenaComboClave
            LLargo.Visible = False
            Combo3.Visible = False
            LClave.Visible = False
            CboClave.Visible = False
        End If
    End If

End Sub

Private Sub Check1_Click()

    If Check1.value = 1 Then
        FechaBaja.Visible = True
    Else
        FechaBaja.Visible = False
        SSTab1(0).Visible = False
    End If
  
    SSTab1(0).Visible = False
    SSTab1(0).Visible = True
  
    'FechaBaja.value = vsFechaHoy
End Sub

Private Sub FechaBaja_CloseUp()
    SSTab1(0).Visible = False
    SSTab1(0).Visible = True

End Sub

Private Sub Form_Load()
    Aplicar_skin Me
    
    'Ajusta algunos controles de acuerdo a la resolucion de su pantalla
    
    Ajusta Me
    
    Set mi_conexion = New ADODB.Connection
    Call usersesion.conecta(mi_conexion, False)
      
    'Establecer la Propiedad Inicial a cada Control
    
    vFamPrendaId = 0 'Familia Prenda
    llenaCboPrenda
    LlenaCombo3
    llenaComboClave
    '20110603
    vsFechaHoy = FechaHoraActual
    vsFechaHoy = Left$(vsFechaHoy, Len(vsFechaHoy) - 9)
    vsFechaHoy = Right$(vsFechaHoy, Len(vsFechaHoy) - 6) & "/" & Mid$(vsFechaHoy, 5, 2) & "/" & Left$(vsFechaHoy, Len(vsFechaHoy) - 4)
    CboPrenda.Enabled = False
    Text3.Enabled = False
    Text3.Visible = False
    Text4.Enabled = False
    Text4.Visible = False
    Text5.Enabled = False
    Text2.Enabled = False
    Text6.Enabled = False
    Text14.Enabled = False
    Text15.Enabled = False
    Text16.Enabled = False
    Text17.Enabled = False
    Text18.Enabled = False
    Text19.Enabled = False
    Text20.Enabled = False
    Text21.Enabled = False
    Text3.Enabled = False
    Text3.Visible = False
    Text4.Enabled = False
    Text4.Visible = False
    Grid2.Enabled = False
    Grid3.Enabled = False
    Grid4.Enabled = False
    Grid4.Visible = False
    Grid5.Enabled = False
    Grid5.Visible = False
    Check1.Enabled = False
    chkImprimirEtiquetas.Enabled = False
    FechaBaja.Visible = False
    FechaBaja.value = vsFechaHoy
    Text1.MaxLength = 6
    Text2.MaxLength = 30
    Text6.MaxLength = 40
    Text14.MaxLength = 5
    Text15.MaxLength = 5
    Text19.MaxLength = 5
    Text18.MaxLength = 5
    Text20.MaxLength = 5
    Text21.MaxLength = 5
    cmdCopiar.Enabled = False
    cmdGuardar.Enabled = False
    cmdEliminar.Enabled = False
    
    With Combo1
        .Clear
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta495", mi_conexion, mi_recordset, False, False)
    End With
        
    While Not mi_recordset.EOF

        Me.Combo1.AddItem mi_recordset("NúmMat").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    'Llena combo No. de piezas
    
    With Combo2
        .Clear
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta496", mi_conexion, mi_recordset, False, False)
    End With
        
    While Not mi_recordset.EOF

        Me.Combo2.AddItem mi_recordset("NumPza").value
        mi_recordset.MoveNext

    Wend
    
    mi_recordset.Close
    Set mi_recordset = Nothing
    
    LlenaComboRuta
    ComboRuta.Enabled = False
    Combo3.Visible = False
    LLargo.Visible = False
    CboClave.Visible = False
    LClave.Visible = False
    
    OcultarControles
    OcultarControles1
    CabeceraGrid4
    CabeceraGrid5
End Sub

Private Sub Form_Resize()
    Reajusta Me
End Sub

Private Sub Form_Unload(Cancel As Integer)
    'Set CATALOGO_DE_PRENDAS = Nothing
    Unload BUSQUEDA_AVANZADA
    Set BUSQUEDA_AVANZADA = Nothing
End Sub

Sub llenaCboPrenda()
    
    With CboPrenda 'Familia Prenda
        .Clear
        vFamPrendaId = 0
        
        xQuery = "Execute ComboFamPrendas"
        Error = False
        Call usersesion.Consulta(xQuery, mi_conexion, mi_recordset, Error, False)

        '.AddItem "Sin Definir"
        '.ItemData(.NewIndex) = 0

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

Sub LlenaCombo3()
    Combo3.Clear

    With Combo3
        .AddItem "Corto"
        .AddItem "Largo"
        .AddItem "ExCorto"
        .AddItem "ExLargo"
        .AddItem "Regular"
        .AddItem "."
    End With

End Sub

Sub llenaComboClave()
    CboClave.Clear

    With CboClave
        
        .AddItem "Refilado"
        .AddItem "No Refilado"
        
    End With

End Sub

Private Sub CabeceraGrid()

    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
    Dim i As Long
    
    With Grid2
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 7                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        
        .TextArray(1) = "NúmMat"
        .ColWidth(1) = 1000
        .TextArray(2) = "Descripción"
        .ColWidth(2) = 2500
        .TextArray(3) = "Modelo"
        .ColWidth(3) = 1500
        .TextArray(4) = "Proceso"
        .ColWidth(4) = 1000
        .TextArray(5) = "Descripción Proceso"
        .ColWidth(5) = 2000
        .TextArray(6) = "Cantidad"
        .ColWidth(6) = 1000
        
        ' Mostrar los números en las filas
        
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Private Sub CabeceraGrid1()

    ' Asignar las cabeceras del grid3 y asignación de valores predeterminados
    Dim i As Long
        
    With Grid3
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 6                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 500         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Pieza"
        .ColWidth(1) = 1000
        .TextArray(2) = "Descripción de la Pieza"
        .ColWidth(2) = 2000
        .TextArray(3) = "Cantidad de Tela"
        .ColWidth(3) = 1500
        .TextArray(4) = "Cantidad De Forro"
        .ColWidth(4) = 1500
        .TextArray(5) = "Cantidad de Entretela"
        .ColWidth(5) = 1500
        
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

        ' Esto indicará que es una nueva fila
        ' (asignarla a la primera columna de la última fila)
        .TextMatrix(.Rows - 1, 0) = cNuevaFila1
    End With

End Sub

Private Sub CabeceraGrid4()

    ' Asignar las cabeceras del grid4 y asignación de valores predeterminados
    Dim i As Long
        
    With Grid4
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 3                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 300         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Material"
        .ColWidth(1) = 700
        .TextArray(2) = "Cantidad Material"
        .ColWidth(2) = 700
        
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

    End With

End Sub

Private Sub CabeceraGrid5()

    ' Asignar las cabeceras del grid5 y asignación de valores predeterminados
    Dim i As Long
        
    With Grid5
        .FixedRows = 1
        .FixedCols = 1
        .ScrollBars = flexScrollBarBoth
        .AllowUserResizing = flexResizeColumns
        .Cols = 5                  ' Número de columnas, contando la cabecera
        .Rows = 2                   ' Número de filas, contando la cabecera
        ' el número de filas se asignará dinámicamente
        .ColWidth(0) = 300         ' El ancho de la columna 0
        
        ' Asignar los nombres de las cabeceras y el ancho de las columnas
        .TextArray(1) = "Pieza"
        .ColWidth(1) = 700
        .TextArray(2) = "Tela"
        .ColWidth(2) = 700
        .TextArray(3) = "Forro"
        .ColWidth(3) = 700
        .TextArray(4) = "EntreTela"
        .ColWidth(4) = 700
        
        ' Mostrar los números en las filas
        For i = 1 To .Rows - 1
            .TextMatrix(i, 0) = i
        Next

    End With

End Sub

Sub EditKeyCode(MSFlexGrid As Control, _
                Edt As Control, _
                KeyCode As Integer, _
                Shift As Integer)

    ' Procesamiento del control de edición estándar.
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &HB49A78

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &HB49A78
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78

        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78
        
        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            MSFlexGrid.CellBackColor = &HB49A78

    End Select

End Sub

Sub MSFlexGridEdit(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If Grid2.col = 1 Then
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid2.col = 6 Then

                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            End If

    End Select
    
    If Grid2.col = 1 Then
        Edt.Move Grid2.CellLeft - Screen.TwipsPerPixelX, Grid2.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid2.CellWidth + Screen.TwipsPerPixelX * 2

    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Grid2_Click()
    Grid2.CellBackColor = &HB49A78
End Sub

Private Sub Grid2_DblClick()

    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Combo1, 32 ' Simula un espacio.
        ElseIf Grid2.col = 6 Then
            MSFlexGridEdit Grid2, Text19, 32 ' Simula un espacio.
        End If

    Else

        If Grid2.col = 1 Then
            MSFlexGridEdit Grid2, Combo1, 32 ' Simula un espacio.
        ElseIf Grid2.col = 6 Then
            MSFlexGridEdit Grid2, Text19, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid2_KeyPress(KeyAscii As Integer)

    ' Si es una nueva celda
    If Grid2.TextMatrix(Grid2.ROW, 0) = cNuevaFila Then
        
        Grid2.ROW = Grid2.ROW
        Grid2.col = Grid2.col
        
        With Grid2
            .Rows = .Rows + 1
            .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila
        End With
        
        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Combo1, KeyAscii
                
                Combo1.SelText = Right$(Combo1, Len(Combo1))
                Combo1.SelStart = 1
                Combo1.SelLength = Len(Combo1)
            End If
        
        ElseIf Grid2.col = 6 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text19, KeyAscii
            End If
            
        End If
    
    Else

        If Grid2.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit Grid2, Combo1, KeyAscii
                
                Combo1.SelText = Right$(Combo1, Len(Combo1))
                Combo1.SelStart = 1
                Combo1.SelLength = Len(Combo1)
            End If
        
        ElseIf Grid2.col = 6 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit Grid2, Text19, KeyAscii
            End If
            
        End If
    
    End If

End Sub

Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)

    'copiar y pegar en un flexgrid
    Dim s As String

    Dim i As Integer, J As Integer

    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0

            ' Paste
        Case vbKeyV And Shift = 2 'Control + V
            s = Clipboard.GetText
            s = Replace(s, vbCrLf, vbCr)
            Grid2.Clip = s
            KeyCode = 0

            ' Cut
        Case vbKeyX And Shift = 2 'Control + X
            s = ""

            With Grid2

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato de excel las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid2.TextMatrix(i, J)
                        Grid2.TextMatrix(i, J) = ""
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0
    End Select

End Sub

Private Sub Grid2_SelChange()
    Grid2.CellBackColor = &HB49A78
End Sub

Sub grid2_GotFocus()

    If Combo1.Visible = True Then
        Grid2 = Combo1
        Combo1.Visible = False
    ElseIf Text19.Visible = True Then
        Grid2 = Text19
        Text19.Visible = False
    Else

        If Combo1.Visible = False Then

            Exit Sub

        ElseIf Text19.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub grid2_LeaveCell()
    Grid2.CellBackColor = &H80000000
    
    If Combo1.Visible = True Then
        Grid2 = Combo1
        Combo1.Visible = False
    ElseIf Text19.Visible = True Then
        Grid2 = Text19
        Text19.Visible = False
    Else

        If Combo1.Visible = False Then

            Exit Sub

        ElseIf Text19.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid2_Scroll()

    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    '
    If Grid2.ColIsVisible(Grid2.col) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    If Grid2.RowIsVisible(Grid2.ROW) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    If ControlVisible Then
        'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)

    'Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        'MostrarCelda    'Instrucción de Procedimiento
    ElseIf KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas     'Instrucción de Procedimiento
        End If
    End If

End Sub

Sub EditKeyCode1(MSFlexGrid As Control, _
                 Edt As Control, _
                 KeyCode As Integer, _
                 Shift As Integer)

    ' Procesamiento del control de edición estándar.
    Select Case KeyCode

        Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
            Edt.Visible = False
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89

        Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
            SiguienteCelda1
            MSFlexGrid.SetFocus
            MSFlexGrid.CellBackColor = &H93BE89
        
        Case 38      ' Arriba.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW > MSFlexGrid.FixedRows Then
                MSFlexGrid.ROW = MSFlexGrid.ROW - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89
    
        Case 40      ' Abajo.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.ROW < MSFlexGrid.Rows - 1 Then
                MSFlexGrid.ROW = MSFlexGrid.ROW + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 37     ' Siguiente.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col > MSFlexGrid.FixedCols Then
                MSFlexGrid.col = MSFlexGrid.col - 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

        Case 39      ' Anterior.
            MSFlexGrid.SetFocus

            DoEvents

            If MSFlexGrid.col < MSFlexGrid.Cols - 1 Then
                MSFlexGrid.col = MSFlexGrid.col + 1
            End If

            MSFlexGrid.CellBackColor = &H93BE89

    End Select

End Sub

Sub MSFlexGridEdit1(MSFlexGrid As Control, Edt As Control, KeyAscii As Integer)

    ' Usar el carácter escrito.
    Select Case KeyAscii

            ' Un espacio significa modificar el texto actual.
        Case 0 To 32
            'TxtEdit.Visible = True
            Edt = MSFlexGrid
            Edt.SelStart = 1000

            ' Otro carácter reemplaza el texto actual.
        Case Else

            If Grid3.col = 1 Then
                If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = Chr(KeyAscii)
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If

            ElseIf Grid3.col = 3 Then

                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            ElseIf Grid3.col = 4 Then

                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
            
            ElseIf Grid3.col = 5 Then

                If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
                    'TxtEdit.Visible = True
                    Edt = UCase(Chr(KeyAscii))
                    Edt.SelStart = 1
                Else
                    KeyAscii = 0

                    Exit Sub

                    'Edt = Chr(KeyAscii)
                    'Edt.SelStart = 1
                End If
        
            End If

    End Select
    
    If Grid3.col = 1 Then
        Edt.Move Grid3.CellLeft - Screen.TwipsPerPixelX, Grid3.CellTop - Screen.TwipsPerPixelY
        Edt.Width = Grid3.CellWidth + Screen.TwipsPerPixelX * 2

    Else
        ' Mostrar Edt en la posición correcta.
        Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, MSFlexGrid.CellTop - Screen.TwipsPerPixelY, MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
    End If
    
    Edt.Visible = True

    ' Y hacer que funcione.
    Edt.SetFocus
End Sub

Private Sub Grid3_Click()
    Grid3.CellBackColor = &H93BE89
End Sub

Private Sub Grid3_DblClick()

    ' Si es una nueva celda
    If Grid3.TextMatrix(Grid3.ROW, 0) = cNuevaFila1 Then
        
        Grid3.ROW = Grid3.ROW
        Grid3.col = Grid3.col
        
        With Grid3
            .Rows = .Rows + 1
            .TextMatrix(Grid3.ROW, 0) = Grid3.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila1
        End With
            
        If Grid3.col = 1 Then
            MSFlexGridEdit1 Grid3, Combo2, 32 ' Simula un espacio.
        ElseIf Grid3.col = 3 Then
            MSFlexGridEdit1 Grid3, Text18, 32 ' Simula un espacio.
        ElseIf Grid3.col = 4 Then
            MSFlexGridEdit1 Grid3, Text20, 32 ' Simula un espacio.
        ElseIf Grid3.col = 5 Then
            MSFlexGridEdit1 Grid3, Text21, 32 ' Simula un espacio.
        End If

    Else

        If Grid3.col = 1 Then
            MSFlexGridEdit1 Grid3, Combo2, 32 ' Simula un espacio.
        ElseIf Grid3.col = 3 Then
            MSFlexGridEdit1 Grid3, Text18, 32 ' Simula un espacio.
        ElseIf Grid3.col = 4 Then
            MSFlexGridEdit1 Grid3, Text20, 32 ' Simula un espacio.
        ElseIf Grid3.col = 5 Then
            MSFlexGridEdit1 Grid3, Text21, 32 ' Simula un espacio.
        End If

    End If

End Sub

Private Sub Grid3_KeyPress(KeyAscii As Integer)

    ' Si es una nueva celda
    If Grid3.TextMatrix(Grid3.ROW, 0) = cNuevaFila1 Then
        
        Grid3.ROW = Grid3.ROW
        Grid3.col = Grid3.col
        
        With Grid3
            .Rows = .Rows + 1
            .TextMatrix(Grid3.ROW, 0) = Grid3.ROW
            .TextMatrix(.Rows - 1, 0) = cNuevaFila1
        End With
        
        If Grid3.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit1 Grid3, Combo2, KeyAscii
                
                Combo2.SelText = Right$(Combo2, Len(Combo2))
                Combo2.SelStart = 1
                Combo2.SelLength = Len(Combo2)
            End If
        
        ElseIf Grid3.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit1 Grid3, Text18, KeyAscii
            End If
        
        ElseIf Grid3.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit1 Grid3, Text20, KeyAscii
            End If
            
        ElseIf Grid3.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit1 Grid3, Text21, KeyAscii
            End If
            
        End If

    Else

        If Grid3.col = 1 Then
            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                'If KeyAscii = 8 Or KeyAscii = 13 Or KeyAscii = 102 Or KeyAscii = 112 Or KeyAscii = 99 Then
                MSFlexGridEdit1 Grid3, Combo2, KeyAscii
                
                Combo2.SelText = Right$(Combo2, Len(Combo2))
                Combo2.SelStart = 1
                Combo2.SelLength = Len(Combo2)
            End If
        
        ElseIf Grid3.col = 3 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit1 Grid3, Text18, KeyAscii
            End If
        
        ElseIf Grid3.col = 4 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit1 Grid3, Text20, KeyAscii
            End If
            
        ElseIf Grid3.col = 5 Then

            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
            
            Else
                MSFlexGridEdit1 Grid3, Text21, KeyAscii
            End If
            
        End If

    End If

End Sub

Private Sub Grid3_KeyUp(KeyCode As Integer, Shift As Integer)

    'copiar y pegar en un flexgrid
    Dim s As String

    Dim i As Integer, J As Integer

    Select Case KeyCode

            ' Copy
        Case vbKeyC And Shift = 2 ' Control + C
            s = ""

            With Grid3

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato del grid las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid3.TextMatrix(i, J)
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0

            ' Paste
        Case vbKeyV And Shift = 2 'Control + V
            s = Clipboard.GetText
            s = Replace(s, vbCrLf, vbCr)
            Grid3.Clip = s
            KeyCode = 0

            ' Cut
        Case vbKeyX And Shift = 2 'Control + X
            s = ""

            With Grid3

                'almacenamos la region seleecionada a un string
                'para que funcione en el formato de excel las colummas
                'van separadas por tab's y los renglones por CrLf
                For i = .ROW To .RowSel
                    For J = .col To .ColSel

                        If J > .col Then s = s & vbTab
                        s = s & Grid3.TextMatrix(i, J)
                        Grid2.TextMatrix(i, J) = ""
                    Next J

                    s = s & vbCrLf
                Next i

            End With

            Clipboard.Clear
            Clipboard.SetText s
            KeyCode = 0
    End Select

End Sub

Private Sub Grid3_SelChange()
    Grid3.CellBackColor = &H93BE89
End Sub

Sub Grid3_GotFocus()

    If Combo2.Visible = True Then
        Grid3 = Combo2
        Combo2.Visible = False
    ElseIf Text18.Visible = True Then
        Grid3 = Text18
        Text18.Visible = False
    ElseIf Text20.Visible = True Then
        Grid3 = Text20
        Text20.Visible = False
    ElseIf Text21.Visible = True Then
        Grid3 = Text21
        Text21.Visible = False
    Else

        If Combo2.Visible = False Then

            Exit Sub

        ElseIf Text18.Visible = False Then

            Exit Sub

        ElseIf Text20.Visible = False Then

            Exit Sub

        ElseIf Text21.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Sub Grid3_LeaveCell()
    Grid3.CellBackColor = &H80000000

    If Combo2.Visible = True Then
        Grid3 = Combo2
        Combo2.Visible = False
    ElseIf Text18.Visible = True Then
        Grid3 = Text18
        Text18.Visible = False
    ElseIf Text20.Visible = True Then
        Grid3 = Text20
        Text20.Visible = False
    ElseIf Text21.Visible = True Then
        Grid3 = Text21
        Text21.Visible = False
    Else

        If Combo2.Visible = False Then

            Exit Sub

        ElseIf Text18.Visible = False Then

            Exit Sub

        ElseIf Text20.Visible = False Then

            Exit Sub

        ElseIf Text21.Visible = False Then

            Exit Sub

        End If
    End If

End Sub

Private Sub Grid3_Scroll()
    ' Comprobar si la columna en la que está el control está visible
    ' si es así, ocultar los controles
    
    If Grid3.ColIsVisible(Grid3.col) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    If Grid3.RowIsVisible(Grid3.ROW) = False Then
        OcultarControles    'Instrucción de Procedimiento

        Exit Sub

    End If

    ' Comprobar si estaba visible antes de ocultarlo
    ' y posicionarlo en la misma celda
    If ControlVisible Then
        'Instrucción de Procedimiento
    End If

End Sub

Private Sub Grid3_KeyDown(KeyCode As Integer, Shift As Integer)

    ' Editar si se pulsa F2
    If KeyCode = vbKeyF2 Then
        'MostrarCelda1   'Instrucción de Procedimiento
    ElseIf KeyCode = vbKeyDelete Then

        ' Borrar las filas seleccionadas
        If MsgBox("¿Esta seguro que desea eliminar los registros seleccionados?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
            BorrarFilas1    'Instrucción de Procedimiento
        End If
    End If

End Sub

Private Sub SiguienteCelda()

    If Grid2.col < Grid2.Cols - 1 Then
        Grid2.col = Grid2.col + 5
    Else
        Grid2.col = 1

        If Grid2.ROW < Grid2.Rows - 1 Then
            Grid2.ROW = Grid2.ROW + 1
        End If
    End If

End Sub

Private Sub SiguienteCelda1()

    If Grid3.col < Grid3.Cols - 1 Then
        If Grid3.col = 1 Then
            Grid3.col = Grid3.col + 2
        Else
            Grid3.col = Grid3.col + 1
        End If

    Else
        Grid3.col = 1

        If Grid3.ROW < Grid3.Rows - 1 Then
            Grid3.ROW = Grid3.ROW + 1
        End If
    End If

End Sub

Private Sub BorrarFilas()

    ' Borrar las filas seleccionadas
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long

    Dim m As Integer
    
    ' Si está seleccionada la última fila, no borrarla
    If Grid2.RowSel = Grid2.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If
   
    If Grid2.RowSel - Grid2.ROW = Grid2.Rows - 3 Or Grid2.ROW - Grid2.RowSel = Grid2.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

        Exit Sub

    End If
        
    ' Borrar siempre desde la fila mayor a la menor
    i = Grid2.ROW
    J = Grid2.RowSel
    
    If i < J Then
        K = i
        i = J
        J = K
    End If
    
    For n = i To J Step -1
        
        If Grid2.TextMatrix(n, 1) <> "" Then
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta498 '" & Text1 & "'," & Grid2.TextMatrix(n, 1), mi_conexion, mi_recordset, False, False)
        
            Set Label45.DataSource = mi_recordset
            Label45.DataField = "NúmMat"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If Label45 = "" Then
                Grid2.RemoveItem n

                'Actualizamos el grid2
                ' Mostrar los números en las filas
                For m = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                        Grid2.TextMatrix(m, 0) = m
                    End If

                Next

            Else

                On Error Resume Next
                
                Query = "Execute Eliminar68 "
                Query = Query & "'" & Text1 & "',"
                Query = Query & "" & Grid2.TextMatrix(n, 1) & ""
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
                Grid2.RemoveItem n
                
                'Actualizamos el grid2
                ' Mostrar los números en las filas
                For m = 1 To Grid2.Rows - 1

                    If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                        Grid2.TextMatrix(m, 0) = m
                    End If

                Next

            End If
        
            Grid2.ROW = Grid2.Rows - 1
            Grid2.col = 1
            Grid2.col = Grid2.col
            Grid2.ROW = Grid2.ROW
            Grid2.RowSel = Grid2.ROW
            Grid2.ColSel = Grid2.col
        Else
            Grid2.RemoveItem n

            'Actualizamos el grid2
            ' Mostrar los números en las filas
            For m = 1 To Grid2.Rows - 1

                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                    Grid2.TextMatrix(m, 0) = m
                End If

            Next
            
            Grid2.ROW = Grid2.Rows - 1
            Grid2.col = 1
            Grid2.col = Grid2.col
            Grid2.ROW = Grid2.ROW
            Grid2.RowSel = Grid2.ROW
            Grid2.ColSel = Grid2.col
            
        End If

    Next

End Sub

Private Sub BorrarFilas1()

    ' Borrar las filas seleccionadas
    Dim i As Long

    Dim J As Long

    Dim K As Long

    Dim n As Long

    Dim m As Integer
    
    ' Si está seleccionada la última fila, no borrarla
    If Grid3.RowSel = Grid3.Rows - 1 Or Grid3.ROW = Grid3.Rows - 1 Then
        Beep
        MsgBox "No se puede eliminar la ultima fila"

        Exit Sub

    End If
    
    If Grid3.RowSel - Grid3.ROW = Grid3.Rows - 3 Or Grid3.ROW - Grid3.RowSel = Grid3.Rows - 3 Then
        Beep
        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"

        Exit Sub

    End If
    
    ' Borrar siempre desde la fila mayor a la menor
    i = Grid3.ROW
    J = Grid3.RowSel

    If i < J Then
        K = i
        i = J
        J = K
    End If
    
    For n = i To J Step -1
        
        If Grid3.TextMatrix(n, 1) <> "" Then
        
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta499 '" & Text1 & "'," & Grid3.TextMatrix(n, 1), mi_conexion, mi_recordset, False, False)
        
            Set Label46.DataSource = mi_recordset
            Label46.DataField = "NumPza"
            
            mi_recordset.Close
            Set mi_recordset = Nothing
        
            If Label46 = "" Then
                Grid3.RemoveItem n

                'Actualizamos el grid3
                ' Mostrar los números en las filas
                For m = 1 To Grid3.Rows - 1

                    If Grid3.TextMatrix(m, 0) <> cNuevaFila1 Then
                        Grid3.TextMatrix(m, 0) = m
                    End If

                Next

            Else

                On Error Resume Next
                
                Query = "Execute Eliminar69 "
                Query = Query & "'" & Text1 & "',"
                Query = Query & "" & Grid3.TextMatrix(n, 1) & ""
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                Grid3.RemoveItem n
                
                'Actualizamos el grid3
                ' Mostrar los números en las filas
                For m = 1 To Grid3.Rows - 1

                    If Grid3.TextMatrix(m, 0) <> cNuevaFila1 Then
                        Grid3.TextMatrix(m, 0) = m
                    End If

                Next

            End If
            
            Grid3.ROW = Grid3.Rows - 1
            Grid3.col = 1
            Grid3.col = Grid3.col
            Grid3.ROW = Grid3.ROW
            Grid3.RowSel = Grid3.ROW
            Grid3.ColSel = Grid3.col
        Else
            Grid3.RemoveItem n

            'Actualizamos el grid3
            ' Mostrar los números en las filas
            For m = 1 To Grid3.Rows - 1

                If Grid3.TextMatrix(m, 0) <> cNuevaFila1 Then
                    Grid3.TextMatrix(m, 0) = m
                End If

            Next
            
            Grid3.ROW = Grid3.Rows - 1
            Grid3.col = 1
            Grid3.col = Grid3.col
            Grid3.ROW = Grid3.ROW
            Grid3.RowSel = Grid3.ROW
            Grid3.ColSel = Grid3.col
        End If

    Next

End Sub

Private Sub OcultarControles()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Text19.Visible = False
    Combo1.Visible = False
End Sub

Private Sub OcultarControles1()
    ' Ocultar los controles de edición                              (17/May/01)
    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
    ' poner el código para ocultarlos)
    Combo2.Visible = False
    Text18.Visible = False
    Text20.Visible = False
    Text21.Visible = False
End Sub

Private Sub combo1_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta500 " & Combo1.Text, mi_conexion, mi_recordset, False, False)

    Set Label14.DataSource = mi_recordset
    Label14.DataField = "DesMat"
    Label14 = Label14
    Set Label18.DataSource = mi_recordset
    Label18.DataField = "Mod"
    Label18 = Label18
    Set Label30.DataSource = mi_recordset
    Label30.DataField = "CveProceso"
    Label30 = Label30
    Set Label31.DataSource = mi_recordset
    Label31.DataField = "DesProceso"
    Label31 = Label31
    Grid2.TextMatrix(Grid2.ROW, 2) = Label14
    Grid2.TextMatrix(Grid2.ROW, 3) = Label18
    Grid2.TextMatrix(Grid2.ROW, 4) = Label30
    Grid2.TextMatrix(Grid2.ROW, 5) = Label31
    nohay = 0
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub combo1_Validate(KeepFocus As Boolean)
    nohay = 0

    If Combo1 <> "" Then
        Grid2.TextMatrix(Grid2.ROW, 1) = Combo1.Text

        If Grid2.TextMatrix(Grid2.ROW, 1) <> "" Then

            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta501 " & Grid2.TextMatrix(Grid2.ROW, 1), mi_conexion, mi_recordset, False, False)

            If Not mi_recordset.EOF Then

                Set Label14.DataSource = mi_recordset
                Label14.DataField = "DesMat"
                Label14 = Label14
                Set Label18.DataSource = mi_recordset
                Label18.DataField = "Mod"
                Label18 = Label18
                Set Label30.DataSource = mi_recordset
                Label30.DataField = "CveProceso"
                Label30 = Label30
                Set Label31.DataSource = mi_recordset
                Label31.DataField = "DesProceso"
                Label31 = Label31
                Grid2.TextMatrix(Grid2.ROW, 2) = Label14
                Grid2.TextMatrix(Grid2.ROW, 3) = Label18
                Grid2.TextMatrix(Grid2.ROW, 4) = Label30
                Grid2.TextMatrix(Grid2.ROW, 5) = Label31
                nohay = 0
            Else
                MsgBox "El No. de Material que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "No. de Material no Valido"
                Grid2.TextMatrix(Grid2.ROW, 1) = ""
                Grid2.TextMatrix(Grid2.ROW, 2) = ""
                Grid2.TextMatrix(Grid2.ROW, 3) = ""
                Grid2.TextMatrix(Grid2.ROW, 4) = ""
                Grid2.TextMatrix(Grid2.ROW, 5) = ""
                nohay = 1
            
                If Combo1.Visible = True Then
                    KeepFocus = True
                End If
            
            End If

            mi_recordset.Close
            Set mi_recordset = Nothing
        Else
            MsgBox "El No. de Material que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "No. de Material no Valido"
            Grid2.TextMatrix(Grid2.ROW, 1) = ""
            Grid2.TextMatrix(Grid2.ROW, 2) = ""
            Grid2.TextMatrix(Grid2.ROW, 3) = ""
            Grid2.TextMatrix(Grid2.ROW, 4) = ""
            Grid2.TextMatrix(Grid2.ROW, 5) = ""
            nohay = 1
        
            If Combo1.Visible = True Then
                KeepFocus = True
            End If
        End If

    Else
        MsgBox "El No. de Material que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "No. de Material no Valido"
        Grid2.TextMatrix(Grid2.ROW, 1) = ""
        Grid2.TextMatrix(Grid2.ROW, 2) = ""
        Grid2.TextMatrix(Grid2.ROW, 3) = ""
        Grid2.TextMatrix(Grid2.ROW, 4) = ""
        Grid2.TextMatrix(Grid2.ROW, 5) = ""
        nohay = 1
    
        If Combo1.Visible = True Then
            KeepFocus = True
        End If
    End If

End Sub

Private Sub combo1_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Combo1_Change()

    If Combo1.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
        
        Var = SendMessage(Combo1.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo1))

        If Var >= 0 Then
            Combo1.ListIndex = Var
        Else
            Combo1.Text = ""
        End If

    Else
        'Procedimiento que sirve para que a la hora de ir escribiendo & _
         vaya buscando la informacion en el combo

        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo1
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
                    nohay = 0
                End If

            Else

                If Combo1.Visible = True Then
                    MsgBox "El Material que selecciono no existe, Seleccione uno del combo", vbCritical, "Uniformes Altima"

                    If Len(Combo1) <> 0 Then
                        Combo1.SelLength = Len(Combo1)
                        Combo1.SetFocus
                        nohay = 1
                    Else
                        Combo1.SetFocus
                        nohay = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub Combo1_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            combo1_Validate (False)

            If nohay = 0 Then
                EditKeyCode Grid2, Combo1, KeyCode, Shift
            End If

        Else
            EditKeyCode Grid2, Combo1, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo2_Click()
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta502 " & Combo2.Text, mi_conexion, mi_recordset, False, False)
    
    Set Label33.DataSource = mi_recordset
    Label33.DataField = "DesPza"
    Label33 = Label33
    Grid3.TextMatrix(Grid3.ROW, 2) = Label33
    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub Combo2_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Combo2_Change()

    If Combo2.Visible = False Then

        Dim Var As Long

        'Busca cadbusca en el combo definido por combohwnd
        
        Var = SendMessage(Combo2.hwnd, CB_FINDSTRING, -1, ByVal CStr(Combo2))

        If Var >= 0 Then
            Combo2.ListIndex = Var
        Else
            Combo2.Text = ""
        End If

    Else
        'Procedimiento que sirve para que a la hora de ir escribiendo & _
         vaya buscando la informacion en el combo

        Dim i          As Long, J As Long

        Dim strPartial As String, strTotal As String
    
        'Prevent processing as a result of changes from code
        If m_bEditFromCode Then
            m_bEditFromCode = False

            Exit Sub

        End If

        With Combo2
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
                    nohay1 = 0
                End If

            Else

                If Combo2.Visible = True Then
                    MsgBox "La pieza de Trazo que selecciono no existe, Seleccione uno del combo", vbCritical, "Uniformes Altima"

                    If Len(Combo2) <> 0 Then
                        Combo2.SelLength = Len(Combo2)
                        Combo2.SetFocus
                        nohay1 = 1
                    Else
                        Combo2.SetFocus
                        nohay1 = 1
                    End If
                End If
            End If

        End With

    End If

End Sub

Private Sub combo2_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = vbKeyDelete Then
        m_bEditFromCode = True
    ElseIf KeyCode = vbKeyBack Then
        m_bEditFromCode = True
    Else

        If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
            Combo2_Validate (False)

            If nohay1 = 0 Then
                EditKeyCode1 Grid3, Combo2, KeyCode, Shift
            End If

        Else
            EditKeyCode1 Grid3, Combo2, KeyCode, Shift
        End If
    End If

End Sub

Private Sub Combo2_Validate(KeepFocus As Boolean)
    nohay1 = 0

    If Combo2 <> "" Then
        Grid3.TextMatrix(Grid3.ROW, 1) = Combo2.Text

        If Grid3.TextMatrix(Grid3.ROW, 1) <> "" Then
    
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta503 " & Grid3.TextMatrix(Grid3.ROW, 1), mi_conexion, mi_recordset, False, False)
        
            If Not mi_recordset.EOF Then
                Set Label33.DataSource = mi_recordset
                Label33.DataField = "DesPza"
                Label33 = Label33
                Grid3.TextMatrix(Grid3.ROW, 2) = Label33
                nohay1 = 0
            Else
                MsgBox "El No. de Pza. de Patronaje que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "No. de Pza. de Patronaje no Valido"
                Grid3.TextMatrix(Grid3.ROW, 1) = ""
                Grid3.TextMatrix(Grid3.ROW, 2) = ""
            
                If Combo2.Visible = True Then
                    KeepFocus = True
                End If
            
                nohay1 = 1
            End If

            mi_recordset.Close
            Set mi_recordset = Nothing
        
        Else
            MsgBox "El No. de Pza. de Patronaje que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "No. de Pza. de Patronaje no Valido"
            Grid3.TextMatrix(Grid3.ROW, 1) = ""
            Grid3.TextMatrix(Grid3.ROW, 2) = ""
            nohay1 = 1
        
            If Combo2.Visible = True Then
                KeepFocus = True
            End If
        
        End If

    Else
        MsgBox "El No. de Pza. de Patronaje que escogio no es admitido, por favor seleccione uno valido del combo", vbCritical, "No. de Pza. de Patronaje no Valido"
        Grid3.TextMatrix(Grid3.ROW, 1) = ""
        Grid3.TextMatrix(Grid3.ROW, 2) = ""
        nohay1 = 1
    
        If Combo2.Visible = True Then
            KeepFocus = True
        End If
            
    End If

End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
    'CONVERTIR A MAYUSCULAS
    KeyAscii = Asc(UCase(Chr(KeyAscii)))

    If KeyAscii <> 39 Then 'KeyAscii >= 65 And KeyAscii <= 90 Or KeyAscii >= 48 And KeyAscii <= 57 Or KeyAscii = 45 Or KeyAscii = 8 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text19_KeyDown(KeyCode As Integer, Shift As Integer)

    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
        Text19_Validate (False)

        If tampocohay = 0 Then
            EditKeyCode Grid2, Text19, KeyCode, Shift
        End If

    Else
        EditKeyCode Grid2, Text19, KeyCode, Shift
    End If

End Sub

Private Sub Text19_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text19_Validate(KeepFocus As Boolean)

    Dim puntos   As Double

    Dim cuantos  As Double

    Dim sCuantos As Double

    Dim Inicio   As Integer
    
    tampocohay = 0
    sCuantos = 0
    Inicio = 1
    
    puntos = InStr(Inicio, Text19.Text, ".")

    Do While puntos > 0
        sCuantos = sCuantos + 1
        Inicio = puntos + 1
        puntos = InStr(Inicio, Text19.Text, ".")
    Loop

    cuantos = sCuantos
    
    ' Si se pulsa Intro, aceptar lo que se ha escrito
    If cuantos = 1 Or cuantos = 0 Then
       
    Else
        MsgBox "La cantidad que intodujiste tiene mas puntos" & vbCrLf & "¡Verifica que hayas introducido bien cantidad!", vbCritical, "Cantidad Incorrecta"

        If Text19.Visible = True Then
            KeepFocus = True
            tampocohay = 1
        End If
    End If

End Sub

Private Sub Text18_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode1 Grid3, Text18, KeyCode, Shift
End Sub

Private Sub Text18_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text20_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode1 Grid3, Text20, KeyCode, Shift
End Sub

Private Sub Text20_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub Text21_KeyDown(KeyCode As Integer, Shift As Integer)
    EditKeyCode1 Grid3, Text21, KeyCode, Shift
End Sub

Private Sub Text21_KeyPress(KeyAscii As Integer)

    If KeyAscii = Asc(vbCr) Then
        KeyAscii = 0
    Else

        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
          
        Else
            KeyAscii = 0
        End If
    End If

End Sub

Private Sub cmdAgregar_Click()

    'Si el botón de agregar no dice Cancelar
    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then

        Dim i As Integer
    
        'Consulta para saber si existe el No de Prenda
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta504 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
        Set Label43.DataSource = mi_recordset
        Label43.DataField = "NoPrenda"
    
        mi_recordset.Close
        Set mi_recordset = Nothing
    
        'Si no existe
        If Text1.Text = "" Then
            MsgBox "Introduce un numero de Prenda", vbExclamation + vbOKOnly
            Text1.SetFocus
        Else

            'Si no existe
            If Label43 = "" Then

                Dim MiArchivo  As String

                Dim extension1 As String

                Dim extension2 As String
                
                'Se crea un objeto para traer los dibujos de la prenda
                Set objeto = CreateObject("Scripting.FileSystemObject")
                
                NoPrenda = Text1.Text
                strDirectorio = Cad_imagenes 'Ruta de la carpeta donde se encuentran los dibujos
                strNombreArchivo1 = NoPrenda & "-F.*" 'Nombre del dibujo de Frente
                strNombreArchivo2 = NoPrenda & "-T.*" 'Nombre del dibujo de Espalda
                CargaDibujoFrente = strDirectorio & strNombreArchivo1 'Se une la ruta donde se encuentra el dibujo de frente
                CargaDibujoEspalda = strDirectorio & strNombreArchivo2  'Se une la ruta donde se encuentra el dibujo Trazero
        
                MiArchivo = Dir(CargaDibujoFrente)
                CargaDibujoFrente = strDirectorio & MiArchivo
                MiArchivo = Dir(CargaDibujoEspalda)
                CargaDibujoEspalda = strDirectorio & MiArchivo

                'Si existen los dos dibujos
                If (objeto.FileExists(CargaDibujoFrente)) = True And (objeto.FileExists(CargaDibujoEspalda)) = True Then
                    'cambiar de nombre este botón
                    cmdAgregar.Caption = "Cancelar"
                    cmdAgregar.Picture = Picture4.Picture
                    cmdAgregar.ToolTipText = "Cancelar"
                
                    'Se cargan los dibujos en los controles de cada Picture
                    With Picture1
                        .PaintPicture LoadPicture(CargaDibujoFrente), 0, 0, .ScaleWidth, .ScaleHeight
                        '.Picture = LoadPicture(CargaDibujoFrente)
                    End With

                    With Picture2
                        .PaintPicture LoadPicture(CargaDibujoEspalda), 0, 0, .ScaleWidth, .ScaleHeight
                    End With
                                         
                    'Cambiar las propiedades de los controles
                    Check1.Enabled = True
                    chkImprimirEtiquetas.Enabled = True
                    Check1.value = 0
                    chkImprimirEtiquetas.value = 0
                    
                    Text1.Enabled = False
                    CboPrenda.Enabled = True
                    Text5.Enabled = True
                    Text2.Enabled = False
                    Text6.Enabled = True
                    Text14.Enabled = True
                    Text15.Enabled = True
                    Text16.Enabled = True
                    Text17.Enabled = True
                    Text19.Enabled = True
                    Text18.Enabled = True
                    Text20.Enabled = True
                    Text21.Enabled = True
                    LlenaComboRuta
                    LlenaCombo3
                    llenaComboClave
                    ComboRuta.Enabled = True
                    cmdBuscar.Enabled = False
                    cmdEliminar.Enabled = False
                    cmdInforme.Enabled = False
                    cmdCerrar.Enabled = True
                    cmdGuardar.Enabled = True
                    cmdCopiar.Enabled = False
                    Grid2.Enabled = True
                    Grid3.Enabled = True
                    CabeceraGrid
                    CabeceraGrid1
                    CboPrenda.SetFocus
                Else
                    'Los dibujos no se encuentran en la ruta especifica
                    MsgBox "No hay dibujo para la prenda que selecciono, verifique que exista el dibujo", vbCritical, "Error al Agregar la Prenda"
                    Text1.Text = ""
                    Text1.SetFocus
                End If
            
                Grid2.ROW = Grid2.ROW
                Grid2.col = Grid2.col
            
                ' Mostrar los números en las filas
                For i = 1 To Grid2.Rows - 1
                    Grid2.TextMatrix(i, 0) = i
                Next

                ' Esto indicará que es una nueva fila
                ' (asignarla a la primera columna de la última fila)
                Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
        
                Grid3.ROW = Grid3.ROW
                Grid3.col = Grid3.col
        
                ' Mostrar los números en las filas
                For i = 1 To Grid3.Rows - 1
                    Grid3.TextMatrix(i, 0) = i
                Next
    
                ' Esto indicará que es una nueva fila
                ' (asignarla a la primera columna de la última fila)
                Grid3.TextMatrix(Grid3.Rows - 1, 0) = cNuevaFila1
                                   
            Else
                'La prenda ya esta dada de alta
                MsgBox "La prenda ya existe, no se puede agregar", vbCritical, "Error al Agregar la Prenda"
                Text1.Text = ""
                Text1.SetFocus
            End If
        End If

        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambiar de nombre este botón y la imagen
        cmdAgregar.Caption = "&Agregar"
        cmdAgregar.Picture = Picture3.Picture
        cmdAgregar.ToolTipText = "Agregar un Registro"
        
        Check1.Enabled = False
        chkImprimirEtiquetas.Enabled = False
        Check1.value = 0
        chkImprimirEtiquetas.value = 0

        Text1.Text = ""
        llenaCboPrenda
        LlenaCombo3
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        Text2.Text = ""
        Text6.Text = ""
        Text14.Text = 0
        Text15.Text = 0
        Text16.Text = ""
        Text17.Text = ""
        Text18.Text = 0
        Text19.Text = 0
        Text20.Text = 0
        Text21.Text = 0
        Picture1 = Nothing
        Picture2 = Nothing
        Text1.Enabled = True
        CboPrenda.Enabled = False
        Text3.Enabled = False
        Text3.Visible = False
        Text4.Enabled = False
        Text4.Visible = False
        Text5.Enabled = False
        Text2.Enabled = False
        Text6.Enabled = False
        Text14.Enabled = False
        Text15.Enabled = False
        Text16.Enabled = False
        Text17.Enabled = False
        Text18.Enabled = False
        Text19.Enabled = False
        Text20.Enabled = False
        Text21.Enabled = False
        Combo3.Visible = False
        LLargo.Visible = False
        CboClave.Visible = False
        LClave.Visible = False
        LlenaComboRuta
        llenaComboClave
        ComboRuta.Enabled = False
        OcultarControles
        OcultarControles1
        cmdBuscar.Enabled = True
        cmdEliminar.Enabled = True
        cmdInforme.Enabled = True
        cmdCopiar.Enabled = False
        cmdCerrar.Enabled = True
        Text1.SetFocus
        i = 1

        For i = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Then
                Grid2.Clear
                Grid2.TextMatrix(0, 1) = "NúmMat"
                Grid2.TextMatrix(0, 2) = "Descripción"
                Grid2.TextMatrix(0, 3) = "Modelo"
                Grid2.TextMatrix(0, 4) = "Cantidad"
                Grid2.TextMatrix(0, 5) = "Cve. Proceso"
                Grid2.TextMatrix(0, 6) = "Descripcion Proceso"
            End If

        Next
    
        i = 1

        For i = 1 To Grid3.Rows - 1

            If Grid3.TextMatrix(i, 1) <> "" Or Grid3.TextMatrix(i, 2) <> "" Or Grid3.TextMatrix(i, 3) <> "" Or Grid3.TextMatrix(i, 4) <> "" Or Grid3.TextMatrix(i, 5) <> "" Then
                Grid3.Clear
                Grid3.TextMatrix(0, 1) = "Pieza"
                Grid3.TextMatrix(0, 2) = "Descripcion de la Pieza"
                Grid3.TextMatrix(0, 3) = "Cantidad Tela"
                Grid3.TextMatrix(0, 4) = "Cantidad Forro"
                Grid3.TextMatrix(0, 5) = "Cantidad Entretela"
            End If

        Next

        Grid2.Enabled = False
        Grid3.Enabled = False
    End If

End Sub

Private Sub cmdBuscar_Click()

    If Left(cmdBuscar.Caption, 7) = "&Buscar" Then
        'Consulta para buscar datos de la prenda especifica
        
        NoPrenda = Text1.Text
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute Consulta505 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
        
        'Si el registro no existe
        If mi_recordset.BOF Then
            MsgBox "La prenda" & " " & NoPrenda & " " & "que busca no existe", vbCritical, "Error al buscar la Prenda"
            Text1.SetFocus
        Else
            'Si el registro existe
            
            '            cmdBuscar.Caption = "Cancelar"
            '            cmdBuscar.Picture = Picture4.Picture
            '            cmdBuscar.ToolTipText = "Cancelar"
            
            '            Text1.Enabled = False
            '            CboPrenda.Enabled = True
            '            Text5.Enabled = True
            '            Text2.Enabled = False
            '            Text6.Enabled = True
            '            Text14.Enabled = True
            '            Text15.Enabled = True
            '            Text16.Enabled = True
            '            Text17.Enabled = True
            Text18.Enabled = True
            Text19.Enabled = True
            Text20.Enabled = True
            Text21.Enabled = True
            Grid2.Enabled = True
            Grid3.Enabled = True
            '            Check1.Enabled = True
            '            chkImprimirEtiquetas.Enabled = True
            '            FechaBaja.value = vsFechaHoy
            '            ComboRuta.Enabled = True
            '            cmdAgregar.Enabled = False
            '            cmdGuardar.Enabled = True
            '            cmdInforme.Enabled = False
            '            cmdCopiar.Enabled = True
            '            cmdCerrar.Enabled = True
            '            cmdEliminar.Enabled = True
            CabeceraGrid
            CabeceraGrid1
        
            'Llena los datos de la consulta en cada control
            
            '            Text2 = mi_recordset("DesPrenda").value
            '            Text6 = mi_recordset("NotaEspecial").value
            '            Text5 = mi_recordset("DetPrenda").value
            '            CboPrenda.Text = mi_recordset.Fields("FamPrenda")
            '            vFamPrendaId = mi_recordset.Fields("FamPrendaId")
            '            Text14 = mi_recordset("ConsTela").value
            '            Text15 = mi_recordset("ConsForro").value
            '            ComboRuta.Text = mi_recordset("CveRuta").value
            '            CargaDibujoFrente = mi_recordset("DibujoFrente").value

            '            With Picture1
            '                .PaintPicture LoadPicture(CargaDibujoFrente), 0, 0, .ScaleWidth, .ScaleHeight
            '            End With
            '
            '            CargaDibujoEspalda = mi_recordset("DibujoEspalda").value
            '
            '            With Picture2
            '                .PaintPicture LoadPicture(CargaDibujoEspalda), 0, 0, .ScaleWidth, .ScaleHeight
            '            End With

            '            Text16 = mi_recordset("DetConfec").value
            '            Text17 = mi_recordset("Marcadores").value
            '            Combo3 = mi_recordset("TipoLargo").value
            '            Set Label44.DataSource = mi_recordset
            '            Label44.DataField = ("FechaBaja")
            '            Set LCveprenda.DataSource = mi_recordset
            '            LCveprenda.DataField = ("CvePrenda")
            '20110603
                
            '            If mi_recordset.Fields("ImprimirEtiquetas") = "S" Then
            '              chkImprimirEtiquetas.value = vbChecked
            '            Else
            '              chkImprimirEtiquetas.value = vbUnchecked
            '            End If
            
            '            If Label44 <> "0" Then
            '                Check1 = 1
            '                'FechaBaja = Right$(mi_recordset.Fields("FechaBaja"), Len(mi_recordset.Fields("FechaBaja")) - 6) & "/" & Mid$(mi_recordset.Fields("FechaBaja"), 5, 2) & "/" & Left$(mi_recordset.Fields("FechaBaja"), Len(mi_recordset.Fields("FechaBaja")) - 4)
            '                FechaBaja = mi_recordset.Fields("FechaBaja")
            '                FechaBaja.Visible = True
            '            Else
            '                Check1 = 0
            '                FechaBaja.Visible = False
            '                FechaBaja.value = vsFechaHoy
            '            End If
        
            '            If Trim(CboPrenda.Text) Like "*Saco*" Or Trim(CboPrenda.Text) Like "*Chaleco*" Or Trim(CboPrenda.Text) Like "*Abrigo*" Or Trim(CboPrenda.Text) Like "*Gabardina*" Then
            '                LLargo.Visible = True
            '                Combo3.Visible = True
            '            Else
            '                LlenaCombo3
            '                LLargo.Visible = False
            '                Combo3.Visible = False
            '            End If
        
            '            If CboPrenda.Text Like "*Pantalón*" Or CboPrenda.Text Like "*Pantalon*" Then
            '                If LCveprenda = 6 Then
            '                    CboClave = "Refilado"
            '                    LClave.Visible = True
            '                    CboClave.Visible = True
            '                ElseIf LCveprenda = 7 Then
            '                    CboClave = "No Refilado"
            '                    LClave.Visible = True
            '                    CboClave.Visible = True
            '                Else
            '                    CboClave = "Refilado"
            '                    LClave.Visible = True
            '                    CboClave.Visible = True
            '                End If
            '
            '            ElseIf CboPrenda.Text Like "*Falda*" Then
            '
            '                If LCveprenda = 8 Then
            '                    CboClave = "Refilado"
            '                    LClave.Visible = True
            '                    CboClave.Visible = True
            '                ElseIf LCveprenda = 9 Then
            '                    CboClave = "No Refilado"
            '                    LClave.Visible = True
            '                    CboClave.Visible = True
            '                Else
            '                    CboClave = "Refilado"
            '                    LClave.Visible = False
            '                    CboClave.Visible = False
            '                End If
            '
            '            Else
            '
            '            End If
            '
            '            mi_recordset.Close
            '            Set mi_recordset = Nothing
    
            'Entra al procedimiento
            CargaGrid2
            CargaGrid3
            CboPrenda.SetFocus
        End If

        'Si se desea Cancelar se cambian las propiedades de los controles
    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
        'Se cambiar de nombre este botón y la imagen
        cmdBuscar.Caption = "&Buscar"
        cmdBuscar.Picture = Picture5.Picture
        cmdBuscar.ToolTipText = "Buscar un Registro"
        Text1.Text = ""
        Text2.Text = ""
        Text6.Text = ""
        Text3.Text = ""
        Text4.Text = ""
        Text5.Text = ""
        llenaCboPrenda
        LlenaCombo3
        Text14.Text = 0
        Text15.Text = 0
        Text16.Text = ""
        Text17.Text = ""
        Text18.Text = 0
        Text19.Text = 0
        Text20.Text = 0
        Text21.Text = 0
        Check1 = 0
        chkImprimirEtiquetas = 0
        FechaBaja.Visible = False
        FechaBaja.value = vsFechaHoy
        Picture1 = Nothing
        Picture2 = Nothing
        Text1.Enabled = True
        Text2.Enabled = False
        Text3.Enabled = False
        Text3.Visible = False
        Text4.Enabled = False
        Text4.Visible = False
        Text5.Enabled = False
        Text6.Enabled = False
        CboPrenda.Enabled = False
        Text14.Enabled = False
        Text15.Enabled = False
        Text16.Enabled = False
        Text17.Enabled = False
        Text18.Enabled = False
        Text19.Enabled = False
        Text20.Enabled = False
        Text21.Enabled = False
        Combo3.Visible = False
        LLargo.Visible = False
        LlenaComboRuta
        CboClave.Visible = False
        LClave.Visible = False
        llenaComboClave
        ComboRuta.Enabled = False
        OcultarControles
        OcultarControles1
        cmdAgregar.Enabled = True
        cmdGuardar.Enabled = False
        cmdEliminar.Enabled = False
        cmdCopiar.Enabled = False
        cmdInforme.Enabled = True
        cmdCerrar.Enabled = True
        Text1.SetFocus

        Dim i As Integer

        i = 1

        For i = 1 To Grid2.Rows - 1

            If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Then
                Grid2.Clear
                Grid2.TextMatrix(0, 1) = "NúmMat"
                Grid2.TextMatrix(0, 2) = "Descripción"
                Grid2.TextMatrix(0, 3) = "Modelo"
                Grid2.TextMatrix(0, 4) = "Cantidad"
                Grid2.TextMatrix(0, 5) = "Cve. Proceso"
                Grid2.TextMatrix(0, 6) = "Descripcion Proceso"
            End If

        Next
    
        i = 1

        For i = 1 To Grid3.Rows - 1

            If Grid3.TextMatrix(i, 1) <> "" Or Grid3.TextMatrix(i, 2) <> "" Or Grid3.TextMatrix(i, 3) <> "" Or Grid3.TextMatrix(i, 4) <> "" Or Grid3.TextMatrix(i, 5) <> "" Then
                Grid3.Clear
                Grid3.TextMatrix(0, 1) = "Pieza"
                Grid3.TextMatrix(0, 2) = "Descripcion de la Pieza"
                Grid3.TextMatrix(0, 3) = "Cantidad Tela"
                Grid3.TextMatrix(0, 4) = "Cantidad Forro"
                Grid3.TextMatrix(0, 5) = "Cantidad Entretela"
            End If

        Next

        Grid2.Enabled = False
        Grid3.Enabled = False
    End If

End Sub

Public Sub CargaGrid2()

    'Carga los datos de toda la lista de materiales que le corresponda a la prenda
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta506 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
        
    Set Label23.DataSource = mi_recordset
    Label23.DataField = "NúmMat"
    Set Label24.DataSource = mi_recordset
    Label24.DataField = "DesMat"
    Set Label25.DataSource = mi_recordset
    Label25.DataField = "Mod"
    Set Label26.DataSource = mi_recordset
    Label26.DataField = "CanMat"
    Set Label27.DataSource = mi_recordset
    Label27.DataField = "CveProceso"
    Set Label28.DataSource = mi_recordset
    Label28.DataField = "DesProceso"
    
    Grid2.Rows = mi_recordset.RecordCount + 1
    
    i = 1
        
    While Not mi_recordset.EOF

        Grid2.TextMatrix(i, 1) = Label23  'NúmMat
        Grid2.TextMatrix(i, 2) = Label24  'Descripción
        Grid2.TextMatrix(i, 3) = Label25  'Modelo
        Grid2.TextMatrix(i, 4) = Label27  'Proceso
        Grid2.TextMatrix(i, 5) = Label28  'DesProceso
        Grid2.TextMatrix(i, 6) = Label26  'Cantidad
            
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing

    ' Mostrar los números en las filas
    For i = 1 To Grid2.Rows - 1
        Grid2.TextMatrix(i, 0) = i
    Next
        
    Grid2.ROW = Grid2.ROW
    Grid2.col = Grid2.col
    
    ' Si es una nueva celda
    With Grid2
        .Rows = .Rows + 1
        .TextMatrix(Grid2.ROW, 0) = Grid2.ROW
        .TextMatrix(.Rows - 1, 0) = cNuevaFila
    End With

End Sub

Public Sub CargaGrid3()

    'Carga los datos de toda la lista de las Pzas. de Trazo que le corresponda a la prenda
    Dim i As Integer
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta507 '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label19.DataSource = mi_recordset
    Label19.DataField = "NumPza"
    Label19 = Label19
    Set Label20.DataSource = mi_recordset
    Label20.DataField = "DesPza"
    Label20 = Label20
    Set Label21.DataSource = mi_recordset
    Label21.DataField = "CanTel"
    Set Label22.DataSource = mi_recordset
    Label22.DataField = "CanFor"
    Set Label32.DataSource = mi_recordset
    Label32.DataField = "CanEnt"
    
    Grid3.Rows = mi_recordset.RecordCount + 1
    
    i = 1

    While Not mi_recordset.EOF

        Grid3.TextMatrix(i, 1) = Label19  'NumPza
        Grid3.TextMatrix(i, 2) = Label20  'Descripción Pza
        Grid3.TextMatrix(i, 3) = Label21  'Cantidad Tela
        Grid3.TextMatrix(i, 4) = Label22  'Cantidad Forro
        Grid3.TextMatrix(i, 5) = Label32  'Cantidad Entretela
            
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
    
    ' Mostrar los números en las filas
    For i = 1 To Grid3.Rows - 1
        Grid3.TextMatrix(i, 0) = i
    Next
        
    Grid3.ROW = Grid3.ROW
    Grid3.col = Grid3.col
    
    ' Si es una nueva celda
    With Grid3
        .Rows = .Rows + 1
        .TextMatrix(Grid3.ROW, 0) = Grid3.col
        .TextMatrix(.Rows - 1, 0) = cNuevaFila1
    End With

End Sub

Private Sub cmdBusquedaAvanzada_Click()
    'Muestra la ventana de Aquellas prendas que estan dadas de baja
    
    BUSQUEDA_AVANZADA.Show vbModal
End Sub

Private Sub cmdGuardar_Click()

    Dim i              As Integer

    Dim CvePrendaProd  As Integer

    Dim vFamTipoPrenda As String

    'Si el botón agregar esta editable
    If cmdAgregar.Enabled = True Then
    
        If Text1.Text = "" Or cmdBuscar.Enabled = True Then
            MsgBox "Verifique que ha ingresado todos los datos", vbExclamation, "Aviso"
            Text1.SetFocus
        Else
        
            'Consulta para saber que la prenda no este dada de alta
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta508 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
        
            Set Label13.DataSource = mi_recordset
            Label13.DataField = "NoPrenda"
            
            'Si la prenda ya existe
            If Label13 <> "" Then
                MsgBox ("La prenda ya existe, no se puede Guardar"), vbCritical, "Error al Guardar la Prenda"
            Else
                'Si la prenda no existe
                NoPrenda = Text1.Text
                strDirectorio = Cad_imagenes
                strNombreArchivo1 = NoPrenda & "-F.jpg"
                strNombreArchivo2 = NoPrenda & "-T.jpg"
                CargaDibujoFrente = strDirectorio & strNombreArchivo1
                CargaDibujoEspalda = strDirectorio & strNombreArchivo2
                Text3 = CargaDibujoFrente
                Text4 = CargaDibujoEspalda
            
                If Combo1.Visible = True Then
                    If Combo1.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo1.Text
                    End If
                
                ElseIf Text19.Visible = True Then

                    If Text19.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text19.Text
                    End If
                End If
                
                If Combo2.Visible = True Then
                    If Combo2.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo2.Text
                    End If
                
                ElseIf Text18.Visible = True Then

                    If Text18.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text18.Text
                    End If
                
                ElseIf Text20.Visible = True Then

                    If Text20.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
                    End If
                    
                ElseIf Text21.Visible = True Then

                    If Text21.Text = "" Then
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                    Else
                        Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text21.Text
                    End If
                    
                End If
                
                'Entrar a los procedimientos
                OcultarControles
                OcultarControles1
                
                If Text2.Text = "" Then
                    MsgBox "Proporcione la Descripcion de la Prenda", vbCritical + vbOKOnly

                    Exit Sub
                
                ElseIf (Len(Trim(CboPrenda.Text)) <= 0) Or (LCase(Trim(CboPrenda.Text)) = "sin definir") Then
                    MsgBox "Proporcione el Tipo de Prenda", vbCritical + vbOKOnly
                    CboPrenda.SetFocus

                    Exit Sub
                
                ElseIf Text5.Text = "" Then
                    MsgBox "Proporcione el Detalle de la Prenda", vbCritical + vbOKOnly
                    Text5.SetFocus

                    Exit Sub
                    
                ElseIf Text16.Text = "" Then
                    MsgBox "Proporcione el Detalle de la Confección", vbCritical + vbOKOnly
                    Text16.SetFocus

                    Exit Sub
                    
                ElseIf Text17.Text = "" Then
                    MsgBox "Proporcione Marcadores", vbCritical + vbOKOnly
                    Text17.SetFocus

                    Exit Sub
                    
                ElseIf Grid2.TextMatrix(1, 1) = "" Then
                    MsgBox "Proporcione Un Numero de Material para la Prenda", vbCritical + vbOKOnly

                    Exit Sub
                    
                ElseIf Grid2.TextMatrix(1, 6) = "" Then
                    MsgBox "Proporcione la Cantidad de Material deseada", vbCritical + vbOKOnly

                    Exit Sub
                
                ElseIf Grid3.TextMatrix(1, 1) = "" And Grid3.TextMatrix(1, 2) = "" Then
                    MsgBox "Proporcione Un Numero de Pieza para la Prenda", vbCritical + vbOKOnly

                    Exit Sub
                
                Else
                    
                    Dim m As Integer
                    
                    If Combo3.Visible = True Then
                        If Combo3 = "" Then
                            MsgBox "Proporcione el tipo de largo de la prenda", vbCritical + vbOKOnly

                            Exit Sub

                        End If
                    End If
                    
                    'Ciclo para saber si hay materiales que no sean llenado correctamente

                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 6) = "" Then
                                If MsgBox("La Fila " & i & " de la pestaña Lista de Materiales no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                    Exit Sub

                                Else
                                    Grid2.RemoveItem i

                                    'Actualizamos el grid2
                                    ' Mostrar los números en las filas
                                    For m = 1 To Grid2.Rows - 1

                                        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
                                            Grid2.TextMatrix(m, 0) = m
                                        End If

                                    Next

                                    Grid2.ROW = Grid2.Rows - 1
                                    Grid2.col = 1
                                    Grid2.col = Grid2.col
                                    Grid2.ROW = Grid2.ROW
                                    Grid2.RowSel = Grid2.ROW
                                    Grid2.ColSel = Grid2.col
                                    MsgBox "Se ha eliminado la fila deseada de la pestaña Lista de Materiales, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                                    Exit Sub

                                End If
                            End If
                        End If

                    Next i
                
                    'Ciclo para saber si hay Pzas de Trazo que no han sido llenado correctamente

                    For i = 1 To Grid3.Rows - 1

                        If Grid3.TextMatrix(i, 0) <> cNuevaFila1 Then
                            If Grid3.TextMatrix(i, 1) = "" Or Grid3.TextMatrix(i, 2) = "" Then 'Or Grid3.TextMatrix(i, 3) = "" Or Grid3.TextMatrix(i, 4) = "" Or Grid3.TextMatrix(i, 5) = ""
                                If MsgBox("La Fila " & i & " en la pestaña de Pzas. de Patronaje no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                    Exit Sub

                                Else
                                    Grid3.RemoveItem i

                                    'Actualizamos el grid3
                                    ' Mostrar los números en las filas
                                    For m = 1 To Grid3.Rows - 1

                                        If Grid3.TextMatrix(m, 0) <> cNuevaFila Then
                                            Grid3.TextMatrix(m, 0) = m
                                        End If

                                    Next

                                    Grid3.ROW = Grid3.Rows - 1
                                    Grid3.col = 1
                                    Grid3.col = Grid3.col
                                    Grid3.ROW = Grid3.ROW
                                    Grid3.RowSel = Grid3.ROW
                                    Grid3.ColSel = Grid3.col
                                    MsgBox "Se ha eliminado la fila deseada en la pestaña de Pzas. de Patronaje, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                                    Exit Sub

                                End If
                            End If
                        End If

                    Next i
                    
                    If ComboRuta.Text = "" Then
                        ComboRuta.Text = 1
                    End If
                    
                    If Trim(CboPrenda.Text) Like "*Saco*" Or Trim(CboPrenda.Text) Like "*Chaleco*" Or Trim(CboPrenda.Text) Like "*Abrigo*" Or Trim(CboPrenda.Text) Like "*Gabardina*" Then
                        LLargo.Visible = True
                        Combo3.Visible = True
                    Else
                        LlenaCombo3
                        LLargo.Visible = False
                        Combo3.Visible = False
                    End If
                    
                    If Combo3 = "" Then
                        Combo3 = "."
                    End If
                    
                    If CboPrenda.Text Like "*Saco*" Then
                        CvePrendaProd = 1
                    ElseIf CboPrenda.Text Like "*Chaleco*" Then
                        CvePrendaProd = 3
                    ElseIf CboPrenda.Text Like "*Blusa*" Then
                        CvePrendaProd = 5
                    ElseIf CboPrenda.Text Like "*Pantalón*" Or CboPrenda.Text Like "*Pantalon*" Then
                        
                        If CboClave = "Refilado" Then
                            CvePrendaProd = 6
                        ElseIf CboClave = "No Refilado" Then
                            CvePrendaProd = 7
                        Else
                            CvePrendaProd = 6
                        End If
                        
                    ElseIf CboPrenda.Text Like "*Falda*" Then
                        
                        If CboClave = "Refilado" Then
                            CvePrendaProd = 8
                        ElseIf CboClave = "No Refilado" Then
                            CvePrendaProd = 9
                        Else
                            CvePrendaProd = 8
                        End If
                        
                    ElseIf CboPrenda.Text Like "*Abrigo*" Then
                        CvePrendaProd = 10
                    ElseIf CboPrenda.Text = "Camisa" Then
                        CvePrendaProd = 12
                    Else
                        CvePrendaProd = 0
                    End If
                    
                    'Busca la descripcion de la prenda
                    
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute BuscarFamiliaPrenda " & vFamPrendaId & "", mi_conexion, mi_recordset, False, False)

                    If Not mi_recordset.EOF Then
                        vFamTipoPrenda = Trim(mi_recordset.Fields("Descripcion"))
                    Else
                        vFamTipoPrenda = ""
                    End If
                    
                    'Comando que inserta un registro
                    Set mi_comando = New ADODB.Command

                    On Error Resume Next
                    
                    Query = "Execute Agregar90 "
                    Query = Query & "'" & Text1.Text & "',"
                    Query = Query & "'" & Text2.Text & "',"
                    Query = Query & "'" & Text6.Text & "',"
                    Query = Query & "'" & Text3.Text & "',"
                    Query = Query & "'" & Text4.Text & "',"
                    Query = Query & "'" & Text5.Text & "',"
                    Query = Query & "" & Text14.Text & ","
                    Query = Query & "" & Text15.Text & ","
                    Query = Query & "'" & Text16.Text & "',"
                    Query = Query & "'" & Text17.Text & "',"
                    Query = Query & "" & ComboRuta.Text & ","
                    Query = Query & "'" & Combo3.Text & "',"
                    Query = Query & "" & CvePrendaProd & ","
                    Query = Query & "" & vFamPrendaId & ","
                    Query = Query & "'" & vFamTipoPrenda & "',"

                    If chkImprimirEtiquetas = vbChecked Then
                        Query = Query & "'S'"
                    Else
                        Query = Query & "'N'"
                    End If
                    
                    registro = 0
                    Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    'Ciclo que inserta registros
                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 6) <> "" Then

                                'Comando que inserta un registro
                                On Error Resume Next
                                 
                                Query = "Execute Agregar91 "
                                Query = Query & "'" & Text1.Text & "',"
                                Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid2.TextMatrix(i, 6) & ""
                                 
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                 
                            End If
                        End If

                    Next
                    
                    'Ciclo para insertar registros
                    For i = 1 To Grid3.Rows - 1

                        If Grid3.TextMatrix(i, 0) <> cNuevaFila1 Then
                            If Grid3.TextMatrix(i, 1) <> "" Then
                                
                                If Grid3.TextMatrix(i, 3) = "" Then
                                    Grid3.TextMatrix(i, 3) = 0
                                End If
                                
                                If Grid3.TextMatrix(i, 4) = "" Then
                                    Grid3.TextMatrix(i, 4) = 0
                                End If
                                
                                If Grid3.TextMatrix(i, 5) = "" Then
                                    Grid3.TextMatrix(i, 5) = 0
                                End If
                                
                                'Comando que inserte un registro
                                On Error Resume Next
                                
                                Query = "Execute Agregar92 "
                                Query = Query & "'" & Text1.Text & "',"
                                Query = Query & "" & Grid3.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 3) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 4) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 5) & ""
                                
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                
                            End If
                        End If

                    Next
                    
                    If registro > 0 Then
                        cmdAgregar.Caption = "&Agregar"
                        cmdAgregar.Picture = Picture3.Picture
                        cmdAgregar.ToolTipText = "Agregar un Registro"
                        cmdAgregar.Enabled = False
                        'Si el registro existe
                        'Se cambiar de nombre este botón y la imagen
                        cmdBuscar.Caption = "Cancelar"
                        cmdBuscar.Picture = Picture4.Picture
                        cmdBuscar.ToolTipText = "Cancelar"
                        cmdBuscar.Enabled = True
                        cmdEliminar.Enabled = True
                        cmdInforme.Enabled = False
                        cmdCopiar.Enabled = True
                        cmdCerrar.Enabled = True
                        MsgBox "El registro se ha guardado", vbInformation + vbOKOnly
                    End If
                End If
            End If
        End If
    
    ElseIf cmdBuscar.Enabled = True Then
    
        If Text1.Text = "" Or cmdAgregar.Enabled = True Then
            MsgBox "Verifique que exista la Prenda y que contenga datos", vbCritical, "Aviso"
        Else

            Dim Fecha As String

            'Si el check(Dar de baja una prenda) no esta seleccionada
            If Check1 = False Then
            
                If Text2.Text = "" Then
                    MsgBox "Proporcione la Descripcion de la Prenda", vbCritical + vbOKOnly

                    Exit Sub
                
                ElseIf (Len(Trim(CboPrenda.Text)) <= 0) Or (LCase(Trim(CboPrenda.Text)) = "sin definir") Then
                    MsgBox "Proporcione el Tipo de Prenda", vbCritical + vbOKOnly
                    CboPrenda.SetFocus

                    Exit Sub
                    
                ElseIf Text5.Text = "" Then
                    MsgBox "Proporcione el Detalle de la Prenda", vbCritical + vbOKOnly
                    Text5.SetFocus

                    Exit Sub
                    
                ElseIf Text16.Text = "" Then
                    MsgBox "Proporcione el Detalle de la Confección", vbCritical + vbOKOnly
                    Text16.SetFocus

                    Exit Sub
                    
                ElseIf Text17.Text = "" Then
                    MsgBox "Proporcione Marcadores", vbCritical + vbOKOnly
                    Text17.SetFocus

                    Exit Sub
                    
                ElseIf Grid2.TextMatrix(1, 1) = "" Then
                    MsgBox "Proporcione Un Numero de Material para la Prenda", vbCritical + vbOKOnly

                    Exit Sub
                    
                ElseIf Grid2.TextMatrix(1, 6) = "" Then
                    MsgBox "Proporcione la Cantidad de Material deseada", vbCritical + vbOKOnly

                    Exit Sub
                
                ElseIf Grid3.TextMatrix(1, 1) = "" And Grid3.TextMatrix(1, 2) = "" Then
                    MsgBox "Proporcione Un Numero de Pieza para la Prenda", vbCritical + vbOKOnly

                    Exit Sub
                
                Else

                    If Combo3.Visible = True Then
                        If Combo3 = "" Then
                            MsgBox "Proporcione el tipo de largo de la prenda", vbCritical + vbOKOnly

                            Exit Sub

                        End If
                    End If
                    
                    If Combo1.Visible = True Then
                        If Combo1.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo1.Text
                        End If
                    
                    ElseIf Text19.Visible = True Then

                        If Text19.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text19.Text
                        End If
                    End If
                
                    If Combo2.Visible = True Then
                        If Combo2.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Combo2.Text
                        End If
                
                    ElseIf Text18.Visible = True Then

                        If Text18.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text18.Text
                        End If
                    
                    ElseIf Text20.Visible = True Then

                        If Text20.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text20.Text
                        End If
                        
                    ElseIf Text21.Visible = True Then

                        If Text21.Text = "" Then
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = ""
                        Else
                            Grid2.TextMatrix(Grid2.ROW, Grid2.col) = Text21.Text
                        End If
                        
                    End If
                    
                    'entrar a los procedimientos
                    OcultarControles
                    OcultarControles1
                    
                    'Reemplazar si hay comas x puntos
                    Text14.Text = Replace(Text14.Text, ",", ".")
                    Text15.Text = Replace(Text15.Text, ",", ".")
                    Fecha = 0
                    
                    'Ciclo para saber si la lista de material se ha llenado correctamente

                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
                            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 6) = "" Then
                                If MsgBox("La Fila " & i & " de la pestaña Lista de Materiales no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                    Exit Sub

                                Else
                                    Eliminafilas (i)
                                    Grid2.ROW = Grid2.Rows - 1
                                    Grid2.col = 1
                                    Grid2.col = Grid2.col
                                    Grid2.ROW = Grid2.ROW
                                    Grid2.RowSel = Grid2.ROW
                                    Grid2.ColSel = Grid2.col
                                    MsgBox "Se ha eliminado la fila deseada en la pestaña Lista de Materiales, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                                    Exit Sub

                                End If
                            End If
                        End If

                    Next i
                    
                    'Ciclo para saber si la lista de Pzas de Trazo se ha llenado correctamente

                    For i = 1 To Grid3.Rows - 1

                        If Grid3.TextMatrix(i, 0) <> cNuevaFila1 Then
                            If Grid3.TextMatrix(i, 1) = "" Then
                                If MsgBox("La Fila " & i & " de la pestaña Pzas. de Patronaje no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then

                                    Exit Sub

                                Else
                                    Eliminafilas1 (i)
                                    Grid3.ROW = Grid3.Rows - 1
                                    Grid3.col = 1
                                    Grid3.col = Grid3.col
                                    Grid3.ROW = Grid3.ROW
                                    Grid3.RowSel = Grid3.ROW
                                    Grid3.ColSel = Grid3.col
                                    MsgBox "Se ha eliminado la fila deseada, si deseas eliminar mas filas solo seleccionalas y oprime la tecla suprimir, despues vuelve a guardar los datos", vbInformation

                                    Exit Sub

                                End If
                            End If
                        End If

                    Next i
                    
                    If ComboRuta.Text = "" Then
                        ComboRuta.Text = 1
                    End If
                    
                    If Trim(CboPrenda.Text) Like "*Saco*" Or Trim(CboPrenda.Text) Like "*Chaleco*" Or Trim(CboPrenda.Text) Like "*Abrigo*" Or Trim(CboPrenda.Text) Like "*Gabardina*" Then
                        LLargo.Visible = True
                        Combo3.Visible = True
                    Else
                        LlenaCombo3
                        LLargo.Visible = False
                        Combo3.Visible = False
                    End If
                    
                    If Combo3 = "" Then
                        Combo3 = "."
                    End If
                        
                    If CboPrenda.Text Like "*Saco*" Then
                        CvePrendaProd = 1
                    ElseIf CboPrenda.Text Like "*Chaleco*" Then
                        CvePrendaProd = 3
                    ElseIf CboPrenda.Text Like "*Blusa*" Then
                        CvePrendaProd = 5
                    ElseIf CboPrenda.Text Like "*Pantalón*" Or CboPrenda.Text Like "*Pantalon*" Then
                        
                        If CboClave = "Refilado" Then
                            CvePrendaProd = 6
                        ElseIf CboClave = "No Refilado" Then
                            CvePrendaProd = 7
                        Else
                            CvePrendaProd = 6
                        End If
                        
                    ElseIf CboPrenda.Text Like "*Falda*" Then
                        
                        If CboClave = "Refilado" Then
                            CvePrendaProd = 8
                        ElseIf CboClave = "No Refilado" Then
                            CvePrendaProd = 9
                        Else
                            CvePrendaProd = 8
                        End If
                        
                    ElseIf CboPrenda.Text Like "*Abrigo*" Then
                        CvePrendaProd = 10
                    ElseIf CboPrenda.Text Like "*Camisa*" Then
                        CvePrendaProd = 12
                    Else
                        CvePrendaProd = 0
                    End If
                    
                    'Busca la descripcion corta de la prenda
                    
                    Set mi_recordset = New ADODB.Recordset
                    Call usersesion.Consulta("Execute BuscarFamiliaPrenda " & vFamPrendaId & "", mi_conexion, mi_recordset, False, False)

                    If Not mi_recordset.EOF Then
                        vFamTipoPrenda = Trim(mi_recordset.Fields("Descripcion"))
                    Else
                        vFamTipoPrenda = ""
                    End If
                    
                    'Comando para actualizar un registro
                    Set mi_comando = New ADODB.Command
                    
                    Query = "Execute Actualizar101 "
                    Query = Query & "'" & Text1.Text & "',"
                    Query = Query & "'" & Text2.Text & "',"
                    Query = Query & "'" & Text6.Text & "',"
                    Query = Query & "'" & Text5.Text & "',"
                    Query = Query & "" & Text14.Text & ","
                    Query = Query & "" & Text15.Text & ","
                    Query = Query & "'" & Text16.Text & "',"
                    Query = Query & "'" & Text17.Text & "',"
                    Query = Query & "" & ComboRuta.Text & ","
                    Query = Query & "'" & Combo3.Text & "',"
                    Query = Query & "'" & Fecha & "',"
                    Query = Query & "" & CvePrendaProd & ","
                    Query = Query & "" & vFamPrendaId & ","
                    Query = Query & "'" & vFamTipoPrenda & "',"

                    If chkImprimirEtiquetas = vbChecked Then
                        Query = Query & "'S'"
                    Else
                        Query = Query & "'N'"
                    End If
                    
                    registro = 0
                    Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                    
                    'Entra al procedimiento
                    llenaGrid4
                    
                    Grid4.Rows = Grid4.Rows
                        
                    'Ciclo para actualizar
                    For i = 1 To Grid2.Rows - 1

                        If Grid4.Rows > i Then
                            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then

                                'Comando que actualiza un registro
                                On Error Resume Next
                                    
                                Query = "Execute Actualizar102 "
                                Query = Query & "'" & Text1.Text & "',"
                                Query = Query & "" & Grid4.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid4.TextMatrix(i, 2) & ","
                                Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid2.TextMatrix(i, 6) & ""
                                    
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                            End If

                        Else

                            'Comando que inserta un registro
                            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then

                                On Error Resume Next
                                    
                                Query = "Execute Agregar93 "
                                Query = Query & "'" & Text1.Text & "',"
                                Query = Query & "" & Grid2.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid2.TextMatrix(i, 6) & ""
                                    
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                    
                            End If
                        End If

                    Next i
                        
                    llenaGrid5
                    Grid5.Rows = Grid5.Rows
                        
                    'Ciclo para actualizar
                    For i = 1 To Grid3.Rows - 1

                        If Grid5.Rows > i Then
                            If Grid3.TextMatrix(i, 0) <> cNuevaFila1 Then
                                
                                If Grid3.TextMatrix(i, 3) = "" Then
                                    Grid3.TextMatrix(i, 3) = 0
                                End If
                                    
                                If Grid3.TextMatrix(i, 4) = "" Then
                                    Grid3.TextMatrix(i, 4) = 0
                                End If
                                    
                                If Grid3.TextMatrix(i, 5) = "" Then
                                    Grid3.TextMatrix(i, 5) = 0
                                End If
                                    
                                'Comando para actualizar un registro
                                On Error Resume Next
                                    
                                Query = "Execute Actualizar103 "
                                Query = Query & "'" & Text1.Text & "',"
                                Query = Query & "" & Grid5.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid5.TextMatrix(i, 2) & ","
                                Query = Query & "" & Grid5.TextMatrix(i, 3) & ","
                                Query = Query & "" & Grid5.TextMatrix(i, 4) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 3) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 4) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 5) & ""
                                    
                                registro = 0
                                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                                    
                            End If

                        Else

                            If Grid3.TextMatrix(i, 0) <> cNuevaFila1 Then
                                    
                                If Grid3.TextMatrix(i, 3) = "" Then
                                    Grid3.TextMatrix(i, 3) = 0
                                End If
                                    
                                If Grid3.TextMatrix(i, 4) = "" Then
                                    Grid3.TextMatrix(i, 4) = 0
                                End If
                                    
                                If Grid3.TextMatrix(i, 5) = "" Then
                                    Grid3.TextMatrix(i, 5) = 0
                                End If
                                        
                                'Comando para insertar un registro
                                On Error Resume Next
                                    
                                Query = "Execute Agregar94 "
                                Query = Query & "'" & Text1.Text & "',"
                                Query = Query & "" & Grid3.TextMatrix(i, 1) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 3) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 4) & ","
                                Query = Query & "" & Grid3.TextMatrix(i, 5) & ""
                                    
                                registro = 0
                                Call usersesion.InsertarDatos(Query, mi_conexion, mi_comando, registro, False)
                                    
                            End If
                        End If

                    Next i
                
                    If registro > 0 Then
                        MsgBox "El registro se ha guardado", vbInformation + vbOKOnly
                        
                    End If
                End If

            Else

                'Si el check(Dar de baja una prenda) esta seleccionada
                On Error Resume Next

                Fecha = Format(FechaBaja.value, "dd/mm/yyyy")
                'Comando que actualiza un registro
                
                Query = "Execute Actualizar104 " 'aqui me quede
                Query = Query & "'" & Text1.Text & "',"
                Query = Query & "'" & Fecha & "'"
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.ActualizarDatos(Query, mi_conexion, mi_comando, registro, False)
                
                If registro > 0 Then
                    Grid4.Clear
                    Grid5.Clear
                    MsgBox "La Prenda" & " " & Text1 & " " & "ha sido dada de baja", vbInformation + vbOKOnly
                    Text1.Text = ""
                    Text2.Text = ""
                    Text3.Text = ""
                    Text4.Text = ""
                    Text5.Text = ""
                    Text6.Text = ""
                    llenaCboPrenda
                    LlenaCombo3
                    Text14.Text = 0
                    Text15.Text = 0
                    Text16.Text = ""
                    Text17.Text = ""
                    Text18.Text = 0
                    Text19.Text = 0
                    Text20.Text = 0
                    Text21.Text = 0
                    Check1 = False
                    chkImprimirEtiquetas = False
                    FechaBaja.Visible = False
                    FechaBaja.value = vsFechaHoy
                    LlenaComboRuta
                    llenaComboClave
                    ComboRuta.Enabled = False
                    Picture1 = Nothing
                    Picture2 = Nothing
                    Text1.Enabled = True
                    Text2.Enabled = False
                    Text3.Enabled = False
                    Text3.Visible = False
                    Text4.Enabled = False
                    Text4.Visible = False
                    Text5.Enabled = False
                    Text6.Enabled = False
                    CboPrenda.Enabled = False
                    Text14.Enabled = False
                    Text15.Enabled = False
                    Text16.Enabled = False
                    Text17.Enabled = False
                    Text18.Enabled = False
                    Text19.Enabled = False
                    Text20.Enabled = False
                    Text21.Enabled = False
                    
                    If Trim(CboPrenda.Text) Like "*Saco*" Or Trim(CboPrenda.Text) Like "*Chaleco*" Or Trim(CboPrenda.Text) Like "*Abrigo*" Or Trim(CboPrenda.Text) Like "*Gabardina*" Then
                        LLargo.Visible = True
                        Combo3.Visible = True
                    Else
                        LlenaCombo3
                        LLargo.Visible = False
                        Combo3.Visible = False
                    End If
                    
                    CboClave.Visible = False
                    LClave.Visible = False
                    
                    i = 1

                    For i = 1 To Grid2.Rows - 1

                        If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Then
                            Grid2.Clear
                            Me.Grid2.TextMatrix(0, 1) = "NúmMat"
                            Me.Grid2.TextMatrix(0, 2) = "Descripción"
                            Me.Grid2.TextMatrix(0, 3) = "Modelo"
                            Me.Grid2.TextMatrix(0, 4) = "Cantidad"
                            Me.Grid2.TextMatrix(0, 5) = "Cve. Proceso"
                            Me.Grid2.TextMatrix(0, 6) = "Descripcion Proceso"
                        End If

                    Next

                    '
                    i = 1

                    For i = 1 To Grid3.Rows - 1

                        If Grid3.TextMatrix(i, 1) <> "" Or Grid3.TextMatrix(i, 2) <> "" Or Grid3.TextMatrix(i, 3) <> "" Or Grid3.TextMatrix(i, 4) <> "" Or Grid3.TextMatrix(i, 5) <> "" Then
                            Grid3.Clear
                            Me.Grid3.TextMatrix(0, 1) = "Pieza"
                            Me.Grid3.TextMatrix(0, 2) = "Descripcion de la Pieza"
                            Me.Grid3.TextMatrix(0, 3) = "Cantidad Tela"
                            Me.Grid3.TextMatrix(0, 4) = "Cantidad Forro"
                            Me.Grid3.TextMatrix(0, 5) = "Cantidad Entretela"
                        End If

                    Next
                    
                    Grid2.Enabled = False
                    Grid3.Enabled = False
                    cmdBuscar.Caption = "&Buscar"
                    cmdBuscar.Picture = Picture5.Picture
                    cmdBuscar.ToolTipText = "Buscar un Registro"
                    cmdAgregar.Enabled = True
                    cmdEliminar.Enabled = False
                    cmdCopiar.Enabled = False
                    cmdGuardar.Enabled = False
                    cmdInforme.Enabled = True
                    cmdCerrar.Enabled = True
                    Text1.SetFocus
                End If
            End If
        End If
    
    End If

End Sub

Public Sub llenaGrid4()
    Set mi_recordset = New ADODB.Recordset

    Dim i As Integer

    Call usersesion.Consulta("Execute Consulta509 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)

    Set Label37.DataSource = mi_recordset
    Label37.DataField = "NúmMat"
    Label37 = Label37
    Set Label38.DataSource = mi_recordset
    Label38.DataField = "CanMat"
    Label38 = Label38
    
    Grid4.Rows = mi_recordset.RecordCount + 1
    
    i = 1

    While Not mi_recordset.EOF

        Grid4.TextMatrix(i, 1) = Label37  'NumMaterial almacenada
        Grid4.TextMatrix(i, 2) = Label38  'Cantidad Almacenada
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Public Sub llenaGrid5()
    Set mi_recordset = New ADODB.Recordset

    Dim i As Integer

    Call usersesion.Consulta("Execute Consulta510 '" & Text1.Text & "'", mi_conexion, mi_recordset, False, False)
    
    Set Label39.DataSource = mi_recordset
    Label39.DataField = "NumPza"
    Label39 = Label39
    Set Label40.DataSource = mi_recordset
    Label40.DataField = "CanTel"
    Label40 = Label40
    Set Label41.DataSource = mi_recordset
    Label41.DataField = "CanFor"
    Label41 = Label41
    Set Label42.DataSource = mi_recordset
    Label42.DataField = "CanEnt"
    Label42 = Label42

    Grid5.Rows = mi_recordset.RecordCount + 1

    i = 1

    While Not mi_recordset.EOF

        Grid5.TextMatrix(i, 1) = Label39  'NumPza almacenada
        Grid5.TextMatrix(i, 2) = Label40  'Cantidad Almacenada
        Grid5.TextMatrix(i, 3) = Label41  'Cantidad Almacenada
        Grid5.TextMatrix(i, 4) = Label42  'Cantidad Almacenada
        mi_recordset.MoveNext
        i = i + 1

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Public Sub Eliminafilas(ByVal i As Integer)

    Dim m As Integer
    
    'Procedimiento que sirve para eliminar un material de la tabla
    On Error Resume Next
    
    Query = "Execute Eliminar70 "
    Query = Query & "'" & Text1 & "',"
    Query = Query & "" & Grid2.TextMatrix(i, 1) & ""
    
    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
    
    Grid2.RemoveItem Grid2.TextMatrix(i, 0)
    
    'Actualizamos el grid2
    ' Mostrar los números en las filas
    For m = 1 To Grid2.Rows - 1

        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
            Grid2.TextMatrix(m, 0) = m
        End If

    Next

End Sub

Public Sub Eliminafilas1(ByVal i As Integer)

    Dim m As Integer

    'Procedimiento que sirve para eliminar una pza de trazo de la tabla
    On Error Resume Next
    
    Query = "Execute Eliminar71 "
    Query = Query & "'" & Text1 & "',"
    Query = Query & "" & Grid3.TextMatrix(i, 1) & ""
    
    Set mi_comando = New ADODB.Command
    registro = 0
    Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
    
    Grid3.RemoveItem Grid3.TextMatrix(i, 0)
    
    'Actualizamos el grid3
    ' Mostrar los números en las filas
    For m = 1 To Grid3.Rows - 1

        If Grid3.TextMatrix(m, 0) <> cNuevaFila1 Then
            Grid3.TextMatrix(m, 0) = m
        End If

    Next

End Sub

Private Sub cmdCopiar_Click()

    Dim NoModelo       As String, RutaOrigen As String, RutaFinal As String

    Dim vFamTipoPrenda As String
    
    If MsgBox("¿Al confirmar esta opción crearas la copia de la prenda?", vbExclamation + vbYesNo, "Advertencia") = vbYes Then
        
        NoModelo = InputBox("Introduce el No. de prenda Nuevo", "Uniformes Altima")
        
        If NoModelo <> "" Then
            
            'Consulta para saber que la prenda no este dada de alta
            
            Set mi_recordset = New ADODB.Recordset
            Call usersesion.Consulta("Execute Consulta511 '" & NoModelo & "'", mi_conexion, mi_recordset, False, False)
            
            If mi_recordset.RecordCount > 0 Then
                mi_recordset.Close
                Set mi_recordset = Nothing
                MsgBox "El No. de Prenda que desea copiar ya existe en la Base de datos", vbCritical, "Uniformes Altima"
                
            Else
                mi_recordset.Close
                Set mi_recordset = Nothing
                           
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture5.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                cmdBuscar.Enabled = False
                cmdEliminar.Enabled = False
                RutaOrigen = Cad_imagenes & Text1.Text & "-T.jpg"
                RutaFinal = Cad_imagenes & NoModelo & "-T.jpg"
                
                'Se crea un objeto para traer los dibujos de la prenda
                Set objeto = CreateObject("Scripting.FileSystemObject")
                
                If (objeto.FileExists(RutaFinal)) = False Then
                    FileCopy RutaOrigen, RutaFinal
                End If
                
                RutaOrigen = Cad_imagenes & Text1.Text & "-F.jpg"
                RutaFinal = Cad_imagenes & NoModelo & "-F.jpg"
                
                If (objeto.FileExists(RutaFinal)) = False Then
                    
                    FileCopy RutaOrigen, RutaFinal
                End If
                
                Set objeto = Nothing
    
                'Busca la descripcion corta de la prenda
                                
                Set mi_recordset = New ADODB.Recordset
                Call usersesion.Consulta("Execute BuscarFamiliaPrenda " & vFamPrendaId & "", mi_conexion, mi_recordset, False, False)
            
                If Not mi_recordset.EOF Then
                    vFamTipoPrenda = Trim(mi_recordset.Fields("Descripcion"))
                Else
                    vFamTipoPrenda = ""
                End If
                
                'cambiar de nombre este botón
                cmdAgregar.Enabled = True
                cmdGuardar.Enabled = True
                cmdAgregar.Caption = "Cancelar"
                cmdAgregar.Picture = Picture4.Picture
                cmdAgregar.ToolTipText = "Cancelar"
                Text1.Enabled = True
                Text1.Text = NoModelo
                Text2.Text = vFamTipoPrenda & " Modelo " & Text1.Text
                
                ' filecopy
                cmdGuardar_Click
                
            End If
            
        Else
            MsgBox "Si deseas realizar una copia del modelo, ingresa un No. de Modelo Nuevo", vbCritical, "Uniformes Altima"
        End If
    
    End If

End Sub

Private Sub cmdEliminar_Click()

    If Text1.Text = "" Or cmdAgregar.Enabled = True Then
        MsgBox "No se puede eliminar el registro, selecciona un No. de Prenda", vbExclamation, "Aviso"
    Else
        NoPrenda = Text1.Text

        'Verifica si la prenda existe en la captura de pedidos
        
        Set mi_recordset = New ADODB.Recordset
        Call usersesion.Consulta("Execute ValidarPrendaCapturaPedido '" & Text1 & "'", mi_conexion, mi_recordset, False, False)
        
        If Not mi_recordset.EOF Then
            MsgBox "No se puede eliminar el No. de Prenda " & Text1 & " porque esta asociada con un pedido.", Box_Error, "Eliminación de prenda"
        Else
        
            If MsgBox("¿Al confirmar esta opción eliminaras por completo la prenda?", vbExclamation + vbYesNo, "Advertencia") = vbYes Then
                'Procedimiento que sirve para eliminar el registro de la prenda
                'Primero se eliminan los datos de la tabla Habilitacion
                'Despues se eliminan los datos de la tabla Trazo
                'Por ultimo se eliminan los datos de la tabla Prendas
                
                On Error Resume Next
                
                Query = "Execute Eliminar72 '" & Text1 & "'"
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
                On Error Resume Next
                
                Query = "Execute Eliminar73 '" & Text1 & "'"
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
                On Error Resume Next
                
                Query = "Execute Eliminar74 '" & Text1 & "'"
                
                Set mi_comando = New ADODB.Command
                registro = 0
                Call usersesion.EliminarDatos(Query, mi_conexion, mi_comando, registro, False)
            
                MsgBox "El registro ha sido eliminado", vbInformation + vbOKOnly
                Text1.Text = ""
                Text2.Text = ""
                Text3.Text = ""
                Text4.Text = ""
                Text5.Text = ""
                Text6.Text = ""
                vFamPrendaId = 0 'Familia Prenda
                llenaCboPrenda
                LlenaCombo3
                Text14.Text = 0
                Text15.Text = 0
                Text16.Text = ""
                Text17.Text = ""
                Text18.Text = 0
                Text19.Text = 0
                Text20.Text = 0
                Text21.Text = 0
                LlenaComboRuta
                llenaComboClave
                ComboRuta.Enabled = False
                Picture1 = Nothing
                Picture2 = Nothing
                Text1.Enabled = True
                Text2.Enabled = False
                Text3.Enabled = False
                Text3.Visible = False
                Text4.Enabled = False
                Text4.Visible = False
                Text5.Enabled = False
                Text6.Enabled = False
                CboPrenda.Enabled = False
                Text14.Enabled = False
                Text15.Enabled = False
                Text16.Enabled = False
                Text17.Enabled = False
                Text18.Enabled = False
                Text19.Enabled = False
                Text20.Enabled = False
                Text21.Enabled = False
                Combo3.Visible = False
                LLargo.Visible = False
                OcultarControles
                OcultarControles1
          
                Dim i As Integer

                i = 1
    
                For i = 1 To Grid2.Rows - 1
    
                    If Grid2.TextMatrix(i, 1) <> "" Or Grid2.TextMatrix(i, 2) <> "" Or Grid2.TextMatrix(i, 3) <> "" Or Grid2.TextMatrix(i, 4) <> "" Or Grid2.TextMatrix(i, 5) <> "" Or Grid2.TextMatrix(i, 6) <> "" Then
                        Grid2.Clear
                        Me.Grid2.TextMatrix(0, 1) = "NúmMat"
                        Me.Grid2.TextMatrix(0, 2) = "Descripción"
                        Me.Grid2.TextMatrix(0, 3) = "Modelo"
                        Me.Grid2.TextMatrix(0, 4) = "Cantidad"
                        Me.Grid2.TextMatrix(0, 5) = "Cve. Proceso"
                        Me.Grid2.TextMatrix(0, 6) = "Descripcion Proceso"
                    End If
    
                Next
               
                i = 1
    
                For i = 1 To Grid3.Rows - 1
    
                    If Grid3.TextMatrix(i, 1) <> "" Or Grid3.TextMatrix(i, 2) <> "" Or Grid3.TextMatrix(i, 3) <> "" Or Grid3.TextMatrix(i, 4) <> "" Or Grid3.TextMatrix(i, 5) <> "" Then
                        Grid3.Clear
                        Me.Grid3.TextMatrix(0, 1) = "Pieza"
                        Me.Grid3.TextMatrix(0, 2) = "Descripcion de la Pieza"
                        Me.Grid3.TextMatrix(0, 3) = "Cantidad Tela"
                        Me.Grid3.TextMatrix(0, 4) = "Cantidad Forro"
                        Me.Grid3.TextMatrix(0, 5) = "Cantidad Entretela"
                    End If
    
                Next
                
                CboClave.Visible = False
                LClave.Visible = False
                Grid2.Enabled = False
                Grid3.Enabled = False
                Check1.value = 0
                chkImprimirEtiquetas.value = 0
                FechaBaja.Visible = False
                FechaBaja.value = vsFechaHoy
                Check1.Enabled = False
                chkImprimirEtiquetas.Enabled = False
                cmdBuscar.Caption = "&Buscar"
                cmdBuscar.Picture = Picture5.Picture
                cmdBuscar.ToolTipText = "Buscar un Registro"
                cmdAgregar.Enabled = True
                cmdGuardar.Enabled = False
                cmdEliminar.Enabled = False
                cmdCopiar.Enabled = False
                cmdInforme.Enabled = True
                cmdCerrar.Enabled = True
                Text1.SetFocus
            End If
        End If
    End If

End Sub

Private Sub cmdinforme_Click()

    Dim prendainicial As String

    Dim prendafinal   As String

    'Abre los reportes de las prendas

    'Ingresa el No de Prenda para el reporte
    
    prendainicial = InputBox("Ingresa  el No. de Prenda inicial", Space(22) & "¡Uniformes Altima ! ")
    prendafinal = InputBox("Ingresa  el No. de Prenda final", Space(22) & "¡Uniformes Altima ! ")

    If Trim(prendainicial) = "" Or Trim(prendafinal) = "" Then
        MsgBox "Se ha cancelado la acción para abrir el reporte", vbInformation, "Uniformes Altima"
    Else

        Set objAccess = New Access.Application

        On Error Resume Next

        With objAccess
            .OpenCurrentDatabase (Path_BD_Reportes), False
            .Visible = False
            .DoCmd.OpenReport "IFichaTecnica", acViewPreview, , "[TPrendas.NoPrenda] Between '" & prendainicial & "' AND '" & prendafinal & "'"
            .DoCmd.Maximize
            .Application.Visible = True
        End With

        Set objAccess = Nothing

    End If

End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text5_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text14_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 46 Or KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text15_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii = 46 Or KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text16_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Private Sub Text17_KeyPress(KeyAscii As Integer)

    Dim car As String * 1

    car = Chr(KeyAscii)

    If KeyAscii <> 39 Then
    Else
        KeyAscii = 0
    End If

End Sub

Sub LlenaComboRuta()
    'Consulta para traer los datos de acuerdo a los procesos que haya en la BD
    
    Set mi_recordset = New ADODB.Recordset
    Call usersesion.Consulta("Execute Consulta512", mi_conexion, mi_recordset, False, False)
    
    ComboRuta.Clear

    While Not mi_recordset.EOF

        ComboRuta.AddItem mi_recordset("Ruta").value
        mi_recordset.MoveNext

    Wend

    mi_recordset.Close
    Set mi_recordset = Nothing
End Sub

Private Sub cmdCerrar_Click()
    mi_conexion.Close
    Unload Me
End Sub

