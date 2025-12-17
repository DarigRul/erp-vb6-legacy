VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form CALCULAHORAS 
   BackColor       =   &H00E0E0E0&
   Caption         =   "Calculo de Horas Corte"
   ClientHeight    =   8520
   ClientLeft      =   60
   ClientTop       =   390
   ClientWidth     =   11850
   Icon            =   "calculahoras.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8520
   ScaleWidth      =   11850
   StartUpPosition =   2  'CenterScreen
   WindowState     =   2  'Maximized
   Begin VB.CommandButton TestRestaHoras 
      Caption         =   "Command1"
      Height          =   375
      Left            =   4320
      TabIndex        =   40
      Top             =   120
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.ComboBox ComboCortador 
      BackColor       =   &H00E0D3C5&
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   330
      ItemData        =   "calculahoras.frx":9F8A
      Left            =   3120
      List            =   "calculahoras.frx":9F8C
      Style           =   2  'Dropdown List
      TabIndex        =   32
      Top             =   720
      Width           =   2295
   End
   Begin VB.TextBox Text2 
      Height          =   285
      Left            =   2760
      TabIndex        =   19
      Top             =   0
      Visible         =   0   'False
      Width           =   615
   End
   Begin VB.CommandButton cmdCerrar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "Cerrar"
      Height          =   735
      Left            =   11040
      MouseIcon       =   "calculahoras.frx":9F8E
      MousePointer    =   99  'Custom
      Picture         =   "calculahoras.frx":A298
      Style           =   1  'Graphical
      TabIndex        =   16
      ToolTipText     =   "Salir de la Ventana"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdGuardar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Guardar"
      Height          =   735
      Left            =   9960
      MouseIcon       =   "calculahoras.frx":A5A2
      MousePointer    =   99  'Custom
      Picture         =   "calculahoras.frx":A8AC
      Style           =   1  'Graphical
      TabIndex        =   15
      ToolTipText     =   "Guardar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin VB.CommandButton cmdAgregar 
      BackColor       =   &H00C0C0C0&
      Caption         =   "&Agregar"
      Height          =   735
      Left            =   8880
      MouseIcon       =   "calculahoras.frx":AD73
      MousePointer    =   99  'Custom
      Picture         =   "calculahoras.frx":B07D
      Style           =   1  'Graphical
      TabIndex        =   14
      ToolTipText     =   "Agregar un Registro"
      Top             =   480
      Width           =   855
   End
   Begin TabDlg.SSTab SSTab1 
      Height          =   6375
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   11895
      _ExtentX        =   20981
      _ExtentY        =   11245
      _Version        =   393216
      Tabs            =   1
      TabsPerRow      =   1
      TabHeight       =   520
      BackColor       =   -2147483631
      TabCaption(0)   =   "Pedidos"
      TabPicture(0)   =   "calculahoras.frx":B517
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "Image1"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "Grid2"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "Frame1"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "Text1"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "FProceso"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "MEHora"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "MEHoraT"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text3"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "Text4"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).ControlCount=   9
      Begin VB.TextBox Text4 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   360
         TabIndex        =   39
         Top             =   3960
         Width           =   855
      End
      Begin VB.TextBox Text3 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   360
         TabIndex        =   38
         Top             =   3480
         Width           =   855
      End
      Begin MSMask.MaskEdBox MEHoraT 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "HH.mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   31
         Top             =   3000
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "hh:mm"
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MEHora 
         BeginProperty DataFormat 
            Type            =   0
            Format          =   "HH.mm"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   375
         Left            =   360
         TabIndex        =   30
         Top             =   2400
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   661
         _Version        =   393216
         MaxLength       =   5
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Format          =   "hh:mm"
         Mask            =   "##:##"
         PromptChar      =   "_"
      End
      Begin VB.Frame FProceso 
         BackColor       =   &H00CE9611&
         Caption         =   "            ¡ Uniformes Altima !                "
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00E0E0E0&
         Height          =   1935
         Left            =   4800
         TabIndex        =   22
         Top             =   600
         Visible         =   0   'False
         Width           =   3135
         Begin VB.PictureBox lblBarra 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H00C00000&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "calculahoras.frx":B533
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   25
            Top             =   1320
            Width           =   2670
            Begin VB.Label lblPercentUp 
               Alignment       =   2  'Center
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00FFFFFF&
               Height          =   255
               Left            =   960
               TabIndex        =   26
               Top             =   0
               Width           =   735
            End
         End
         Begin VB.PictureBox lblfondo 
            Appearance      =   0  'Flat
            AutoSize        =   -1  'True
            BackColor       =   &H80000005&
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   210
            Left            =   240
            Picture         =   "calculahoras.frx":D2C5
            ScaleHeight     =   210
            ScaleWidth      =   2670
            TabIndex        =   23
            Top             =   1320
            Width           =   2670
            Begin VB.Label lblPercentDown 
               Alignment       =   2  'Center
               Appearance      =   0  'Flat
               BackColor       =   &H80000005&
               BackStyle       =   0  'Transparent
               BeginProperty Font 
                  Name            =   "MS Sans Serif"
                  Size            =   8.25
                  Charset         =   0
                  Weight          =   700
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               ForeColor       =   &H00800000&
               Height          =   255
               Left            =   960
               TabIndex        =   24
               Top             =   0
               Width           =   735
            End
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbProceso 
            Height          =   615
            Left            =   240
            OleObjectBlob   =   "calculahoras.frx":F057
            TabIndex        =   27
            Top             =   360
            Width           =   2655
         End
         Begin ACTIVESKINLibCtl.SkinLabel LbCaso 
            Height          =   255
            Left            =   240
            OleObjectBlob   =   "calculahoras.frx":F0C3
            TabIndex        =   28
            Top             =   1080
            Width           =   2775
         End
      End
      Begin VB.TextBox Text1 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H006A6A6A&
         Height          =   285
         Left            =   360
         TabIndex        =   20
         Top             =   1560
         Width           =   855
      End
      Begin VB.Frame Frame1 
         BackColor       =   &H80000011&
         Caption         =   "Frame1"
         Height          =   4215
         Left            =   9120
         TabIndex        =   1
         Top             =   1920
         Visible         =   0   'False
         Width           =   1935
         Begin VB.Label Label33 
            Caption         =   "Label33"
            Height          =   255
            Left            =   720
            TabIndex        =   13
            Top             =   4320
            Visible         =   0   'False
            Width           =   615
         End
         Begin VB.Label Label42 
            Alignment       =   2  'Center
            Caption         =   "Label42"
            Height          =   255
            Left            =   600
            TabIndex        =   12
            Top             =   480
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label15 
            Alignment       =   2  'Center
            Caption         =   "Label15"
            Height          =   255
            Left            =   600
            TabIndex        =   11
            Top             =   720
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label16 
            Caption         =   "Label16"
            Height          =   255
            Left            =   600
            TabIndex        =   10
            Top             =   960
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label17 
            Caption         =   "Label17"
            Height          =   255
            Left            =   600
            TabIndex        =   9
            Top             =   1200
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label18 
            Alignment       =   2  'Center
            Caption         =   "Label18"
            Height          =   255
            Left            =   2280
            TabIndex        =   8
            Top             =   1440
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label19 
            Caption         =   "Label19"
            Height          =   255
            Left            =   600
            TabIndex        =   7
            Top             =   1680
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label4 
            Caption         =   "Label4"
            Height          =   255
            Left            =   600
            TabIndex        =   6
            Top             =   2040
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label14 
            Caption         =   "Label14"
            Height          =   255
            Left            =   600
            TabIndex        =   5
            Top             =   2280
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label20 
            Caption         =   "Label20"
            Height          =   255
            Left            =   600
            TabIndex        =   4
            Top             =   2520
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label21 
            Caption         =   "Label21"
            Height          =   255
            Left            =   600
            TabIndex        =   3
            Top             =   2760
            Visible         =   0   'False
            Width           =   855
         End
         Begin VB.Label Label22 
            Caption         =   "Label22"
            Height          =   255
            Left            =   600
            TabIndex        =   2
            Top             =   3000
            Visible         =   0   'False
            Width           =   855
         End
      End
      Begin MSFlexGridLib.MSFlexGrid Grid2 
         Height          =   6375
         Left            =   0
         TabIndex        =   21
         Top             =   0
         Width           =   11895
         _ExtentX        =   20981
         _ExtentY        =   11245
         _Version        =   393216
         Rows            =   4
         FixedRows       =   3
         BackColor       =   9682569
         ForeColor       =   6974058
         BackColorFixed  =   12632256
         ForeColorFixed  =   4210752
         BackColorSel    =   13538833
         ForeColorSel    =   16777215
         BackColorBkg    =   14737632
         GridColor       =   4868682
         GridColorFixed  =   4868682
         HighLight       =   2
         AllowUserResizing=   1
         MousePointer    =   99
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         MouseIcon       =   "calculahoras.frx":F129
      End
      Begin VB.Image Image1 
         BorderStyle     =   1  'Fixed Single
         Height          =   6375
         Left            =   0
         Picture         =   "calculahoras.frx":F28B
         Stretch         =   -1  'True
         Top             =   0
         Width           =   11895
      End
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      Height          =   450
      Left            =   8880
      Picture         =   "calculahoras.frx":3797C
      ScaleHeight     =   390
      ScaleWidth      =   450
      TabIndex        =   17
      Top             =   600
      Visible         =   0   'False
      Width           =   510
   End
   Begin VB.PictureBox Picture3 
      AutoSize        =   -1  'True
      Height          =   540
      Left            =   10080
      Picture         =   "calculahoras.frx":37E16
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   18
      Top             =   600
      Visible         =   0   'False
      Width           =   540
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "calculahoras.frx":38120
      Top             =   0
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   270
      Left            =   0
      TabIndex        =   29
      Top             =   8250
      Width           =   11850
      _ExtentX        =   20902
      _ExtentY        =   476
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   3
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   6
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "28/01/2018"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   15266
            Text            =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
            TextSave        =   "* * * * *   UNIFORMES ALTIMA    * * * * *"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Style           =   5
            Alignment       =   1
            Bevel           =   2
            TextSave        =   "11:18 a.m."
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComCtl2.DTPicker dt2 
      Height          =   255
      Left            =   6720
      TabIndex        =   33
      Top             =   840
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   16384001
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin MSComCtl2.DTPicker dt1 
      Height          =   255
      Left            =   6720
      TabIndex        =   34
      Top             =   480
      Width           =   1695
      _ExtentX        =   2990
      _ExtentY        =   450
      _Version        =   393216
      Format          =   16384001
      CurrentDate     =   39204
      MinDate         =   39083
   End
   Begin VB.Label Label8 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Inicial:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   5520
      TabIndex        =   37
      Top             =   480
      Width           =   1455
   End
   Begin VB.Label Label23 
      BackStyle       =   0  'Transparent
      Caption         =   "Fecha Final:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   5520
      TabIndex        =   36
      Top             =   840
      Width           =   1215
   End
   Begin VB.Label Label24 
      BackStyle       =   0  'Transparent
      Caption         =   "Cortador:"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00404040&
      Height          =   255
      Left            =   2280
      TabIndex        =   35
      Top             =   720
      Width           =   855
   End
   Begin VB.Image Image7 
      Height          =   975
      Left            =   0
      Picture         =   "calculahoras.frx":38354
      Stretch         =   -1  'True
      Top             =   240
      Width           =   2145
   End
End
Attribute VB_Name = "CALCULAHORAS"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
''********************************************************************************'
''************************** PROGRAMA CALCULO DE HORAS CORTE ********************************'
''********************************************************************************'
''Descripción: Programa que sirve para el calculo de horas que un cortador
''             realizo durante el dia, esto con la finalidad de especificar
''             el total de horas que trabajo
''
''Observaciones: La información capturada se almacena en las tablas TCalculoHorasCorte
''
''Autor: J. Pablo Castillo Sánchez
''********************************************************************************'
''********************************************************************************'
'
'Option Explicit
'Dim objAccess As Access.Application
'Dim mi_comando As Command
'Dim mi_conexion As Connection
'Dim mi_recordset As Recordset
'Dim rst As Recordset
'Dim Query As String
'Dim Color As String
'Dim registro As Integer, fila As Integer
'Dim objeto
'Private sFicDatos As String         ' Fichero con los datos del grid
'Const cNuevaFila As String = ">>*"  ' Para indicar que es una nueva fila
'Private ControlVisible As Boolean   ' Si el control está o no visible (editándose)
'Dim dias As Integer
'Dim Año As Integer
'Dim Año1 As Integer
'Dim Cambio As Integer
'Dim RegTot As Double
'Dim NFila As Integer, seleccion As Integer
'Dim nohay As Integer, nohay1 As Integer
'Dim cantidad As Integer, cantidadAdic As Integer, total As Double
'Dim stringfecha1 As String, stringfecha2 As String
'Dim NoCortadores As String, NombreCortador As String
''Const Pi As Double = 3.14159265358979
'Dim estado As Integer
'Dim minutosplan As Integer, Calcula As String
'Dim cantidadentera As String, cantidaddecimal As String, cantidadreal As String
'Dim sumaenteros As Double, sumadecimales As Double
'Dim CEntero As Double, CDecimal As Double, HrsDiferencia As Double
'
'Private Sub Form_Load()
'
'    Ajusta Me
'    Aplicar_skin Me
'    'Abrir Conexion a la Base de datos
'    Set mi_conexion = New ADODB.Connection
'    mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
'    mi_conexion.Open
'
'    'Establecer la Propiedad Inicial a cada Control
'    Me.Caption = "Calculo de Horas"
'    LlenaComboCortador
'    dt1.Enabled = True
'    dt1 = Date
'    dt2.Enabled = True
'    dt2 = Date
'    Text2 = ""
'    Grid2.Enabled = False
'    Grid2.Visible = False
'    Grid2.CellBackColor = &H93BE89
'    Color = 0
'    seleccion = 0
'    cmdGuardar.Enabled = False
'   ' cmdEliminar.Enabled = False
'   ' ExportarExcel.Enabled = False
'    OcultarControles    'Instrucción de Procedimiento
'End Sub
'
'Private Sub Form_Resize()
''Vuelve a reajustar cada control de acuerdo & _
'    a las propiedades de la pantalla
'    Reajusta Me
'End Sub
'
'Private Sub Form_Unload(Cancel As Integer)
'    ' Siempre es recomendable asignar Nothing al formulario...
'    Set CALCULAHORAS = Nothing
'End Sub
'
'Private Sub CabeceraGrid()
'    ' Asignar las cabeceras del grid2 y asignación de valores predeterminados
'    Dim i As Integer
'
'    With Grid2
'        .FixedRows = 2
'        .FixedCols = 1
'        .ScrollBars = flexScrollBarBoth
'        .AllowUserResizing = flexResizeColumns
'        .Cols = 7                   ' Número de columnas, contando la cabecera
'        .Rows = 3                   ' Número de filas, contando la cabecera
'                                    ' el número de filas se asignará dinámicamente
'        .ColWidth(0) = 900          ' El ancho de la columna 0
'        .ColWidth(1) = 2000
'        .ColWidth(2) = 2000
'        .ColWidth(3) = 2000
'        .ColWidth(4) = 2000
'        .ColWidth(5) = 2000
'        .ColWidth(6) = 2000
'        '.ColWidth(7) = 1500
'        '.ColWidth(8) = 1500
'
'        .TextMatrix(0, 0) = ""
'        .TextMatrix(0, 1) = ""
'        .TextMatrix(0, 2) = "Hora(s)"
'        .TextMatrix(0, 3) = "Hora(s)"
'        .TextMatrix(0, 4) = "Hora(s)"
'        .TextMatrix(0, 5) = "Hora(s)"
'        .TextMatrix(0, 6) = "Hora(s)"
'        '.TextMatrix(0, 7) = "Hora(s)"
'        '.TextMatrix(0, 8) = ""
'        .TextMatrix(1, 0) = "Consec"
'        .TextMatrix(1, 1) = "Día"
'        .TextMatrix(1, 2) = "Hábiles"
'        .TextMatrix(1, 3) = "Corte Necesarias"
'        .TextMatrix(1, 4) = "Inicio Corte"
'        .TextMatrix(1, 5) = "Inicio Labores"
'        .TextMatrix(1, 6) = "Term. Plan"
'        '.TextMatrix(1, 7) = "Corte Real"
'        '.TextMatrix(1, 8) = "Desviación"
'
'        .MergeCells = flexMergeFree
'        .MergeRow(0) = True
'        '.MergeRow(4) = True
'
'        .ColAlignment(0) = flexAlignCenterCenter
'        .ColAlignment(1) = flexAlignCenterCenter
'        .ColAlignment(2) = flexAlignCenterCenter
'        .ColAlignment(3) = flexAlignCenterCenter
'        .ColAlignment(4) = flexAlignCenterCenter
'        .ColAlignment(5) = flexAlignCenterCenter
'        .ColAlignment(6) = flexAlignCenterCenter
'        '.ColAlignment(7) = flexAlignCenterCenter
'        '.ColAlignment(8) = flexAlignCenterCenter
'        .Redraw = True
'
'
'        ' Asignar los nombres de las cabeceras y el ancho de las columnas
'
'        ' Mostrar los números en las filas
'        fila = 1
'        For i = 2 To Grid2.Rows - 1
'            If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
'                Grid2.TextMatrix(i, 0) = fila
'            End If
'            fila = fila + 1
'        Next
'
'        ' Esto indicará que es una nueva fila
'        ' (asignarla a la primera columna de la última fila)
'        .TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
'    End With
'End Sub
'
'Sub EditKeyCode(MSFlexGrid As Control, Edt As _
'Control, KeyCode As Integer, Shift As Integer)
'
'   ' Procesamiento del control de edición estándar.
'   Select Case KeyCode
'
'   Case 27   ' ESC: ocultar, devuelve el enfoque a    'MSFlexGrid.
'      Edt.Visible = False
'      MSFlexGrid.SetFocus
'      If Grid2.TextMatrix(1, Grid2.Col) = "Horas Real" Then
'
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H5563DD
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        Else
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H93BE89
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        End If
'
'   Case 13   ' ENTRAR devuelve el enfoque a MSHFlexGrid.
'      SiguienteCelda
'      MSFlexGrid.SetFocus
'      If MSFlexGrid.TextMatrix(1, MSFlexGrid.Col) = "Hora Plan" Then
'            MSFlexGrid.CellBackColor = &H5563DD
'            Color = MSFlexGrid.CellBackColor
'            MSFlexGrid.CellBackColor = &HFFFFFF
'            Cambio = 0
'     Else
'            MSFlexGrid.CellBackColor = &H93BE89
'            Color = MSFlexGrid.CellBackColor
'            MSFlexGrid.CellBackColor = &HFFFFFF
'            Cambio = 0
'     End If
'
'   Case 38      ' Arriba.
'      MSFlexGrid.SetFocus
'      DoEvents
'      If MSFlexGrid.Row > MSFlexGrid.FixedRows Then
'         MSFlexGrid.Row = MSFlexGrid.Row - 1
'      End If
'
'      If Grid2.TextMatrix(1, Grid2.Col) = "Horas Real" Then
'
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H5563DD
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        Else
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H93BE89
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        End If
'
'   Case 40      ' Abajo.
'      MSFlexGrid.SetFocus
'      DoEvents
'      If MSFlexGrid.Row < MSFlexGrid.Rows - 1 Then
'         MSFlexGrid.Row = MSFlexGrid.Row + 1
'      End If
'
'      If Grid2.TextMatrix(1, Grid2.Col) = "Horas Real" Then
'
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H5563DD
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        Else
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H93BE89
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        End If
'
'    Case 37     ' Siguiente.
'      MSFlexGrid.SetFocus
'      DoEvents
'      If MSFlexGrid.Col > MSFlexGrid.FixedCols Then
'         MSFlexGrid.Col = MSFlexGrid.Col - 1
'      End If
'
'      If Grid2.TextMatrix(1, Grid2.Col) = "Horas Real" Then
'
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H5563DD
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        Else
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H93BE89
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        End If
'
'   Case 39      ' Anterior.
'      MSFlexGrid.SetFocus
'      DoEvents
'      If MSFlexGrid.Col < MSFlexGrid.Cols - 1 Then
'         MSFlexGrid.Col = MSFlexGrid.Col + 1
'      End If
'
'      If Grid2.TextMatrix(1, Grid2.Col) = "Horas Real" Then
'
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H5563DD
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        Else
'            If Grid2.CellBackColor <> &HFFFFFF Then
'                Grid2.CellBackColor = &H93BE89
'                Color = Grid2.CellBackColor
'                Grid2.CellBackColor = &HFFFFFF
'                Cambio = 0
'            End If
'        End If
'
'   End Select
'End Sub
'
'Sub MSFlexGridEdit(MSFlexGrid As Control, _
'Edt As Control, KeyAscii As Integer)
'   ' Usar el carácter escrito.
'   Select Case KeyAscii
'
'   ' Un espacio significa modificar el texto actual.
'   Case 0 To 32
'
'        If Grid2.Col = 4 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col) = "" Then
'
'                Edt.SelStart = 0
'            Else
'                Edt.Text = MSFlexGrid
'                Edt.SelStart = 0
'            End If
'
'        ElseIf Grid2.Col = 5 Then
'
'           If Grid2.TextMatrix(Grid2.Row, Grid2.Col) = "" Then
'
'                Edt.SelStart = 0
'            Else
'                Edt.Text = MSFlexGrid
'                Edt.SelStart = 0
'            End If
'        Else
'            Edt = MSFlexGrid
'            Edt.SelStart = 1000
'        End If
'
'   ' Otro carácter reemplaza el texto actual.
'   Case Else
'
'        If Grid2.Col = 1 Then
'
'            If KeyAscii <> 39 Then
'                'TxtEdit.Visible = True
'                Edt = Chr(KeyAscii)
'                Edt.SelStart = 1
'            Else
'                KeyAscii = 0
'                Exit Sub
'                'Edt = Chr(KeyAscii)
'                'Edt.SelStart = 1
'            End If
'
'        ElseIf Grid2.Col = 2 Then
'            If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
'                'TxtEdit.Visible = True
'                Edt = Chr(KeyAscii)
'                Edt.SelStart = 1
'            Else
'                KeyAscii = 0
'                Exit Sub
'                'Edt = Chr(KeyAscii)
'                'Edt.SelStart = 1
'            End If
'
'        ElseIf Grid2.Col = 3 Then
'            If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then  'KeyAscii <> 39 Then
'                'TxtEdit.Visible = True
'                Edt = Chr(KeyAscii)
'                Edt.SelStart = 1
'            Else
'                KeyAscii = 0
'                Exit Sub
'                'Edt = Chr(KeyAscii)
'                'Edt.SelStart = 1
'            End If
'
'        End If
'
'   End Select
'
'    ' Mostrar Edt en la posición correcta.
'    Edt.Move MSFlexGrid.CellLeft - Screen.TwipsPerPixelX, _
'    MSFlexGrid.CellTop - Screen.TwipsPerPixelY, _
'    MSFlexGrid.CellWidth + Screen.TwipsPerPixelX * 2, _
'    MSFlexGrid.CellHeight + Screen.TwipsPerPixelY * 2
'
'    Edt.Visible = True
'
'   ' Y hacer que funcione.
'   Edt.SetFocus
'
'End Sub
'
'Private Sub Grid2_DblClick()
'    Dim a As Integer, FilaA As Integer, ColumnaA As Integer
'    Dim c As Integer, r As Integer
'
'    ' Si es una nueva celda
'    If Grid2.TextMatrix(Grid2.Row, 0) = cNuevaFila Then
'
'        FilaA = Grid2.Row
'        ColumnaA = Grid2.Col
'
'        With Grid2
'            .Rows = .Rows + 1
'            .TextMatrix(Grid2.Row, 0) = Grid2.Row - 1
'            .TextMatrix(.Rows - 1, 0) = cNuevaFila
'        End With
'
'        Grid2.Row = FilaA
'        Grid2.Col = ColumnaA
'
'
'        If Grid2.Col = 1 Then
'
'            MSFlexGridEdit Grid2, Text1, 32 ' Simula un espacio.
'
'        ElseIf Grid2.Col = 2 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar el día.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
'            End If
'
'        ElseIf Grid2.Col = 3 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar las horas hábiles.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, Text4, 32 ' Simula un espacio.
'
'            End If
'
'        ElseIf Grid2.Col = 4 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar el día.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, MEHora, 32 ' Simula un espacio
'
'            End If
'
'        ElseIf Grid2.Col = 5 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar la hora de Inicio de corte.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, MEHoraT, 32 ' Simula un espacio
'
'            End If
'
'        End If
'    Else
'
'        If Grid2.Col = 1 Then
'
'            MSFlexGridEdit Grid2, Text1, 32 ' Simula un espacio.
'
'        ElseIf Grid2.Col = 2 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar el día.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, Text3, 32 ' Simula un espacio.
'            End If
'
'        ElseIf Grid2.Col = 3 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar las horas hábiles.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, Text4, 32 ' Simula un espacio.
'
'            End If
'
'        ElseIf Grid2.Col = 4 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar el día.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, MEHora, 32 ' Simula un espacio
'
'            End If
'
'        ElseIf Grid2.Col = 5 Then
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'
'                MsgBox "Antes de editar esta columna, debes ingresar la hora de Inicio de corte.", vbCritical, "Uniformes Altima"
'
'            Else
'
'                MSFlexGridEdit Grid2, MEHoraT, 32 ' Simula un espacio
'
'            End If
'
'        End If
'
'    End If
'
'End Sub
'
'Private Sub Grid2_KeyPress(KeyAscii As Integer)
'    Dim a As Integer, FilaA As Integer, ColumnaA As Integer
'    Dim c As Integer, r As Integer
'
'    ' Si es una nueva celda
'    If Grid2.TextMatrix(Grid2.Row, 0) = cNuevaFila Then
'
'        FilaA = Grid2.Row
'        ColumnaA = Grid2.Col
'
'        With Grid2
'            .Rows = .Rows + 1
'            .TextMatrix(Grid2.Row, 0) = Grid2.Row - 1
'            .TextMatrix(.Rows - 1, 0) = cNuevaFila
'        End With
'
'        Grid2.Row = FilaA
'        Grid2.Col = ColumnaA
'
'
'        If Grid2.Col = 1 Then
'
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
'                MSFlexGridEdit Grid2, Text1, KeyAscii ' Simula un espacio.
'            End If
'
'        ElseIf Grid2.Col = 2 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
'
'                MSFlexGridEdit Grid2, Text3, KeyAscii ' Simula un espacio.
'
'            End If
'
'        ElseIf Grid2.Col = 3 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
''                If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) = "" Or Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
''                    MsgBox "Primero ingresa la(s) Hora(s) Plan y la Hora Inicial de la fila", vbCritical, "Uniformes Altima"
''                Else
'                    MSFlexGridEdit Grid2, Text4, KeyAscii ' Simula un espacio.
''                End If
'            End If
'
'        ElseIf Grid2.Col = 4 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
''                If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) = "" Or Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
''                    MsgBox "Primero ingresa la(s) Hora(s) Plan y la Hora Inicial de la fila", vbCritical, "Uniformes Altima"
''                Else
'                    MSFlexGridEdit Grid2, MEHora, 32 ' Simula un espacio.
''                End If
'            End If
'
'        ElseIf Grid2.Col = 5 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
''                If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) = "" Or Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
''                    MsgBox "Primero ingresa la(s) Hora(s) Plan y la Hora Inicial de la fila", vbCritical, "Uniformes Altima"
''                Else
'                    MSFlexGridEdit Grid2, MEHoraT, 32 ' Simula un espacio.
''                End If
'            End If
'
'        End If
'
'    Else
'        If Grid2.Col = 1 Then
'
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
'                MSFlexGridEdit Grid2, Text1, KeyAscii ' Simula un espacio.
'            End If
'
'        ElseIf Grid2.Col = 2 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
'
'                MSFlexGridEdit Grid2, Text3, KeyAscii ' Simula un espacio.
'
'            End If
'
'        ElseIf Grid2.Col = 3 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
''                If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) = "" Or Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
''                    MsgBox "Primero ingresa la(s) Hora(s) Plan y la Hora Inicial de la fila", vbCritical, "Uniformes Altima"
''                Else
'                    MSFlexGridEdit Grid2, Text4, KeyAscii ' Simula un espacio.
''                End If
'            End If
'
'        ElseIf Grid2.Col = 4 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
''                If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) = "" Or Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
''                    MsgBox "Primero ingresa la(s) Hora(s) Plan y la Hora Inicial de la fila", vbCritical, "Uniformes Altima"
''                Else
'                    MSFlexGridEdit Grid2, MEHora, 32 ' Simula un espacio.
''                End If
'            End If
'
'        ElseIf Grid2.Col = 5 Then
'
'            If KeyAscii = 3 Or KeyAscii = 22 Or KeyAscii = 24 Then
'
'            Else
''                If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) = "" Or Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) = "" Then
''                    MsgBox "Primero ingresa la(s) Hora(s) Plan y la Hora Inicial de la fila", vbCritical, "Uniformes Altima"
''                Else
'                    MSFlexGridEdit Grid2, MEHoraT, 32 ' Simula un espacio.
''                End If
'            End If
'
'        End If
'
'    End If
'
'End Sub
'
'Private Sub Grid2_KeyUp(KeyCode As Integer, Shift As Integer)
'    'copiar y pegar en un flexgrid
'    Dim s As String
'    Dim i As Integer, j As Integer
'    'Dim a As Integer, b As Integer
'
'    Select Case KeyCode
'      ' Copy
'      Case vbKeyC And Shift = 2 ' Control + C
'        s = ""
'        With Grid2
'            'almacenamos la region seleecionada a un string
'            'para que funcione en el formato del grid las colummas
'            'van separadas por tab's y los renglones por CrLf
'            For i = .Row To .RowSel
'                For j = .Col To .ColSel
'                    If j > .Col Then s = s & vbTab
'                    s = s & Grid2.TextMatrix(i, j)
'                Next j
'                s = s & vbCrLf
'            Next i
'        End With
'        Clipboard.Clear
'        Clipboard.SetText s
'        KeyCode = 0
'
'      ' Paste
'      Case vbKeyV And Shift = 2 'Control + V
'       s = Clipboard.GetText
'       s = Replace(s, vbCrLf, vbCr)
'       Grid2.Clip = s
'       KeyCode = 0
'
'      ' Cut
'      Case vbKeyX And Shift = 2 'Control + X
'        s = ""
'         With Grid2
'             'almacenamos la region seleecionada a un string
'             'para que funcione en el formato de excel las colummas
'             'van separadas por tab's y los renglones por CrLf
'             For i = .Row To .RowSel
'                 For j = .Col To .ColSel
'                     If j > .Col Then s = s & vbTab
'                     s = s & Grid2.TextMatrix(i, j)
'                     Grid2.TextMatrix(i, j) = ""
'                 Next j
'                 s = s & vbCrLf
'             Next i
'         End With
'
'        Clipboard.Clear
'        Clipboard.SetText s
'        KeyCode = 0
'    End Select
'End Sub
'
'Sub grid2_GotFocus()
'
'    If Text1.Visible = True Then
'        Grid2 = Text1
'        Text1.Visible = False
'        'CalculaSumaHorasTotales
'    ElseIf MEHora.Visible = True Then
'
'        If MEHora = "__:__" Then
'            Grid2.Text = ""
'        Else
'            Grid2.Text = MEHora
'             MEHora = "__:__"
'        End If
'
'        MEHora.Visible = False
'        'dtInicio = "12:00:00a.m."
'    ElseIf MEHoraT.Visible = True Then
'
'        If MEHoraT = "__:__" Then
'            Grid2.Text = ""
'        Else
'            Grid2.Text = MEHoraT
'            MEHoraT = "__:__"
'        End If
'
'        MEHoraT.Visible = False
'    Else
'        If Text1.Visible = False Then
'            Exit Sub
'        ElseIf MEHora.Visible = False Then
'            Exit Sub
'        ElseIf MEHoraT.Visible = False Then
'            Exit Sub
'        End If
'    End If
'
'End Sub
'
'Sub grid2_LeaveCell()
'
'
'    If Color <> &HFFFFFF Then
'       ' Grid2.CellBackColor = Color
'        'Color = Grid2.CellBackColor
'        'Color = &HFFFFFF
'        'Cambio = 0
'    End If
'
'
''    If Color <> 0 Then
''
''        If Grid2.TextMatrix(1, Grid2.Col) = "Horas Plan" Then
'''            Grid2.CellBackColor = Color
'''            Color = Grid2.CellBackColor
'''            Cambio = 0
''            Grid2.CellBackColor = &H5563DD
''            Color = Grid2.CellBackColor
''            'Grid2.CellBackColor = &HFFFFFF
''            Cambio = 0
''        Else
'''            Grid2.CellBackColor = Color
'''            Color = Grid2.CellBackColor
'''            Cambio = 0
''            Grid2.CellBackColor = &H93BE89
''            Color = Grid2.CellBackColor
''            'Grid2.CellBackColor = &HFFFFFF
''            Cambio = 0
''        End If
''
''    End If
'
'    If Text1.Visible = True Then
'        Grid2 = Text1
'        Text1.Visible = False
'        'CalculaSumaHorasTotales
'
'    ElseIf Text3.Visible = True Then
'        Grid2 = Text3
'        Text3.Visible = False
'
'    ElseIf Text4.Visible = True Then
'        Grid2 = Text4
'        Text4.Visible = False
'
'    ElseIf MEHora.Visible = True Then
'
'        If MEHora = "__:__" Then
'            Grid2.Text = ""
'        Else
'            Grid2.Text = MEHora
'            MEHora = "__:__"
'        End If
'
'        MEHora.Visible = False
'        'dtInicio = "12:00:00a.m."
'        'CalculaSumaHorasDTInicio
'    ElseIf MEHoraT.Visible = True Then
'
'        If MEHoraT = "__:__" Then
'            Grid2.Text = ""
'        Else
'            Grid2.Text = MEHoraT
'            MEHoraT = "__:__"
'        End If
'        MEHoraT.Visible = False
'    Else
'        If Text1.Visible = False Then
'            Exit Sub
'        ElseIf Text3.Visible = False Then
'            Exit Sub
'        ElseIf Text4.Visible = False Then
'            Exit Sub
'        ElseIf MEHora.Visible = False Then
'            Exit Sub
'        ElseIf MEHoraT.Visible = False Then
'            Exit Sub
'        End If
'    End If
'
'End Sub
'
'Private Sub Grid2_Scroll()
'    ' Comprobar si la columna en la que está el control está visible
'    ' si es así, ocultar los controles
'    '
'    If Grid2.ColIsVisible(Grid2.Col) = False Then
'        OcultarControles    'Instrucción de Procedimiento
'        Exit Sub
'    End If
'    If Grid2.RowIsVisible(Grid2.Row) = False Then
'        OcultarControles    'Instrucción de Procedimiento
'        Exit Sub
'    End If
'    ' Comprobar si estaba visible antes de ocultarlo
'    ' y posicionarlo en la misma celda
'    If ControlVisible Then
'           'Instrucción de Procedimiento
'    End If
'End Sub
'
'Private Sub Grid2_KeyDown(KeyCode As Integer, Shift As Integer)
'    If Cambio = 1 Then
'        If Grid2.CellBackColor <> &HFFFFFF Then
'            Color = Grid2.CellBackColor
'            Grid2.CellBackColor = &HFFFFFF
'            Cambio = 0
'        End If
'   End If
'End Sub
'
'Private Sub Grid2_SelChange()
'    If Cambio = 0 Then
'        Cambio = 1
'    End If
'End Sub
'
'Private Sub SiguienteCelda()
'    If Grid2.Col < Grid2.Cols - 2 Then
'
'        If Grid2.TextMatrix(2, Grid2.Col) = "Hora Final" Then
'            Grid2.Col = Grid2.Col + 2
'        Else
'            Grid2.Col = Grid2.Col + 1
'        End If
'    Else
'        Grid2.Col = 1
'        If Grid2.Row < Grid2.Rows - 1 Then
'            Grid2.Row = Grid2.Row + 1
'        End If
'    End If
'End Sub
'
'Private Sub BorrarFilas()
''    ' Borrar las filas seleccionadas
''    Dim i As Long
''    Dim j As Long
''    Dim k As Long
''    Dim n As Long
''    Dim m As Integer
''
''    ' Si está seleccionada la última fila, no borrarla
''    If Grid2.RowSel = Grid2.Rows - 1 Then
''        Beep
''        MsgBox "No se puede eliminar la ultima fila"
''        Exit Sub
''    End If
''
''    If Grid2.RowSel - Grid2.Row = Grid2.Rows - 3 Or Grid2.Row - Grid2.RowSel = Grid2.Rows - 3 Then
''        Beep
''        MsgBox "No se pueden eliminar todos los registros, ya que la tabla debe tener al menos un registro relacionado"
''        Exit Sub
''    End If
''
''    ' Borrar siempre desde la fila mayor a la menor
''    i = Grid2.Row
''    j = Grid2.RowSel
''
''    If i < j Then
''        k = i
''        i = j
''        j = k
''    End If
''
''    For n = i To j Step -1
''
''        Set mi_recordset = New ADODB.Recordset
''
''        query = "Select Consec FROM TPedXMod WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
''        mi_recordset.ActiveConnection = mi_conexion
''        mi_recordset.CursorLocation = adUseClient
''        mi_recordset.CursorType = adOpenStatic
''        mi_recordset.LockType = adLockReadOnly
''        mi_recordset.Source = query
''        mi_recordset.Open Options:=adCmdText
''
''        Set Label36.DataSource = mi_recordset
''        Label36.DataField = "Consec"
''
''        mi_recordset.Close
''        Set mi_recordset = Nothing
''
''        If Label36 = "" Then
''            Grid2.RemoveItem n
''            'Actualizamos el grid2
''            ' Mostrar los números en las filas
''            For m = 1 To Grid2.Rows - 1
''                If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
''                    Grid2.TextMatrix(m, 0) = m
''                End If
''            Next
''        Else
''            Set mi_recordset = New ADODB.Recordset
''
''            query = "Select Consec FROM TPersonalXCan WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
''            mi_recordset.ActiveConnection = mi_conexion
''            mi_recordset.CursorLocation = adUseClient
''            mi_recordset.CursorType = adOpenStatic
''            mi_recordset.LockType = adLockReadOnly
''            mi_recordset.Source = query
''            mi_recordset.Open Options:=adCmdText
''
''            Set Label31.DataSource = mi_recordset
''            Label31.DataField = "Consec"
''
''            mi_recordset.Close
''            Set mi_recordset = Nothing
''
''            If Label31 = "" Then
''
''                On Error Resume Next
''                query = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
''                mi_conexion.Execute query, , adCmdText
''
''                Grid2.RemoveItem n
''
''                Set mi_recordset = New ADODB.Recordset
''                query = "SELECT Consec FROM TPedXMod WHERE NoPedido = '" & Text1 & "' ORDER BY COnsec"
''                mi_recordset.ActiveConnection = mi_conexion
''                mi_recordset.CursorLocation = adUseClient
''                mi_recordset.CursorType = adOpenStatic
''                mi_recordset.LockType = adLockReadOnly
''                mi_recordset.Source = query
''                mi_recordset.Open Options:=adCmdText
''
''                Set Label37.DataSource = mi_recordset
''                Label37.DataField = "Consec"
''
''                m = 1
''
''                While Not mi_recordset.EOF
''
''                    'Actualiza de nuevo los datos de la Tabla TPedXMod
''                    Set mi_comando = New ADODB.Command
''                    'On Error Resume Next
''                    query = "Update TPedXMod SET Consec= " & m & " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label37 & ""
''                    mi_comando.ActiveConnection = mi_conexion
''                    mi_comando.CommandText = query
''                    mi_comando.CommandType = adCmdText
''                    mi_comando.Execute Registro
''
''                    m = m + 1
''                    mi_recordset.MoveNext
''                Wend
''
''                mi_recordset.Close
''                Set mi_recordset = Nothing
''
''                'Actualizamos el grid2
''                ' Mostrar los números en las filas
''                For m = 1 To Grid2.Rows - 1
''                    If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
''                        Grid2.TextMatrix(m, 0) = m
''                    End If
''                Next
''            Else
''                On Error Resume Next
''                query = "DELETE FROM TPedXMod WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
''                mi_conexion.Execute query, Registro, adCmdText
''
''                On Error Resume Next
''                query = "DELETE FROM TPersonalXCan WHERE NoPedido = '" & Text1 & "' AND Consec= " & n & ""
''                mi_conexion.Execute query, Registro, adCmdText
''
''                Grid2.RemoveItem n
''
''                Set mi_recordset = New ADODB.Recordset
''
''                query = "SELECT Consec FROM TPedXMod WHERE NoPedido = '" & Text1 & "' ORDER BY COnsec"
''                mi_recordset.ActiveConnection = mi_conexion
''                mi_recordset.CursorLocation = adUseClient
''                mi_recordset.CursorType = adOpenStatic
''                mi_recordset.LockType = adLockReadOnly
''                mi_recordset.Source = query
''                mi_recordset.Open Options:=adCmdText
''
''                Set Label37.DataSource = mi_recordset
''                Label37.DataField = "Consec"
''
''                m = 1
''
''                While Not mi_recordset.EOF
''
''                    'Actualiza de nuevo los datos de la Tabla TPedXMod
''                    Set mi_comando = New ADODB.Command
''                    'On Error Resume Next
''                    query = "Update TPedXMod SET Consec= " & m & " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label37 & ""
''                    mi_comando.ActiveConnection = mi_conexion
''                    mi_comando.CommandText = query
''                    mi_comando.CommandType = adCmdText
''                    mi_comando.Execute Registro
''
''                    'Actualiza de nuevo los datos de la Tabla TPersonalXCan
''                    Set mi_comando = New ADODB.Command
''                    'On Error Resume Next
''                    query = "Update TPersonalXCan SET Consec= " & m & " WHERE NoPedido = '" & Text1.Text & "' AND Consec=" & Label37 & ""
''                    mi_comando.ActiveConnection = mi_conexion
''                    mi_comando.CommandText = query
''                    mi_comando.CommandType = adCmdText
''                    mi_comando.Execute Registro
''
''                    m = m + 1
''                    mi_recordset.MoveNext
''                Wend
''
''                mi_recordset.Close
''                Set mi_recordset = Nothing
''
''                'Actualizamos el grid2
''                ' Mostrar los números en las filas
''                For m = 1 To Grid2.Rows - 1
''                    If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
''                        Grid2.TextMatrix(m, 0) = m
''                    End If
''                Next
''            End If
''        End If
''        Grid2.Row = Grid2.Rows - 1
''        Grid2.Col = 1
''        'Grid2.Col = Grid2.Col
''        'Grid2.Row = Grid2.Row
''        Grid2.RowSel = Grid2.Row
''        Grid2.ColSel = Grid2.Col
''    Next
''
''    Set mi_recordset = New ADODB.Recordset
''
''    query = "SELECT NoPedido FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
''    mi_recordset.ActiveConnection = mi_conexion
''    mi_recordset.CursorLocation = adUseClient
''    mi_recordset.CursorType = adOpenStatic
''    mi_recordset.LockType = adLockReadOnly
''    mi_recordset.Source = query
''    mi_recordset.Open Options:=adCmdText
''
''    Set Label41.DataSource = mi_recordset
''    Label41.DataField = "NoPedido"
''
''    mi_recordset.Close
''    Set mi_recordset = Nothing
''
''    If Label41 <> "" Then
''
''        On Error Resume Next
''        query = "DELETE FROM TPedidosFac WHERE NoPedido = '" & Text1 & "'"
''        mi_conexion.Execute query, , adCmdText
''
''    End If
''
''    If Registro > 0 Then
''        MsgBox "Se ha eliminado la(s) fila(s) seleccionada(s)", vbInformation, "Uniformes Altima"
''    End If
'
'End Sub
'
'Private Sub OcultarControles()
'    ' Ocultar los controles de edición                              (17/May/01)
'    ' (aunque son pocos, se pueden ampliar y así es más fácil saber dónde
'    ' poner el código para ocultarlos)
'    Text1.Visible = False
'    Text3.Visible = False
'    Text4.Visible = False
'    MEHora.Visible = False
'    MEHoraT.Visible = False
'End Sub
'
'Private Sub MEHora_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
'        MEHora_Validate (False)
'        If nohay = 0 Then
'            EditKeyCode Grid2, MEHora, KeyCode, Shift
'        End If
'    Else
'        EditKeyCode Grid2, MEHora, KeyCode, Shift
'    End If
'End Sub
'
'Private Sub MEHora_Validate(KeepFocus As Boolean)
'    Dim hora As String, minutos As String, temp As String
'    Dim hora1 As Integer, minutos1 As Integer
'    nohay = 0
'    If MEHora <> "__:__" Then
'
'        'Se valida la hora
'        hora = Mid(MEHora, 1, 2)
'
'        If hora = "__" Then
'
'            MsgBox "Escribe una hora", vbCritical, "Uniformes Altima"
'            KeepFocus = True
'            nohay = 1
'            Exit Sub
'
'        Else
'
'            If Mid(hora, 2, 2) = "_" Then
'                hora = "0" & Mid(hora, 1, 1)
'                hora1 = hora
'
'                If hora1 < 0 Or hora1 >= 24 Then
'
'                    MsgBox "la hora no debe ser mayor a 24", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'
'                Else
'
'                    hora = hora & Mid(MEHora, 3, Len(MEHora))
'                    MEHora = hora
'
'                End If
'
'
'            Else
'                hora = Replace(hora, "_", "0")
'                hora1 = hora
'
'                If hora1 < 0 Or hora1 >= 24 Then
'
'                    MsgBox "la hora no debe ser mayor a 24", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'
'                Else
'
'                    hora = hora & Mid(MEHora, 3, Len(MEHora))
'                    MEHora = hora
'
'                End If
'
'
'
'            End If
'
'        End If
'
'        'Se validan los minutos
'        minutos = Mid(MEHora, 4, 2)
'
'        If minutos = "__" Then
'
'            minutos = Replace(minutos, "_", "0")
'            hora = Mid(MEHora, 1, 3) & minutos
'            MEHora = hora
'
'        Else
'
'            If Mid(minutos, 2, 2) = "_" Then
'
'                minutos = "0" & Mid(minutos, 1, 1)
'
'                minutos1 = minutos
'
'                If minutos1 < 0 Or minutos1 > 59 Then
'                    MsgBox "los minutos no deben ser mayor a 59", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'                Else
'                    hora = Mid(MEHora, 1, 3) & minutos
'                    MEHora = hora
'                End If
'
'            Else
'
'                minutos = Replace(minutos, "_", "0")
'
'                minutos1 = minutos
'
'                If minutos1 < 0 Or minutos1 > 59 Then
'                    MsgBox "los minutos no deben ser mayor a 59", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'                Else
'                    hora = Mid(MEHora, 1, 3) & minutos
'                    MEHora = hora
'                End If
'
'            End If
'        End If
'
'        If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) <> "" Then
'
'           RealizaOperaciones
'
'        End If
'
'    Else
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) = ""
'      '  Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) = ""
'    End If
'
'End Sub
'
'Private Sub MEHoraT_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
'        MEHoraT_Validate (False)
'        If nohay = 0 Then
'            EditKeyCode Grid2, MEHoraT, KeyCode, Shift
'        End If
'    Else
'        EditKeyCode Grid2, MEHoraT, KeyCode, Shift
'    End If
'End Sub
'
'Private Sub MEHoraT_Validate(KeepFocus As Boolean)
'    Dim hora As String, minutos As String, temp As String
'    Dim hora1 As Integer, minutos1 As Integer
'    nohay = 0
'    If MEHoraT <> "__:__" Then
'
'        'Se valida la hora
'        hora = Mid(MEHoraT, 1, 2)
'
'        If hora = "__" Then
'
'            MsgBox "Escribe una hora", vbCritical, "Uniformes Altima"
'            KeepFocus = True
'            nohay = 1
'            Exit Sub
'
'        Else
'
'            If Mid(hora, 2, 2) = "_" Then
'                hora = "0" & Mid(hora, 1, 1)
'                hora1 = hora
'
'                If hora1 < 0 Or hora1 >= 24 Then
'
'                    MsgBox "la hora no debe ser mayor a 24", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'
'                Else
'
'                    hora = hora & Mid(MEHoraT, 3, Len(MEHoraT))
'                    MEHoraT = hora
'
'                End If
'
'
'            Else
'                hora = Replace(hora, "_", "0")
'                hora1 = hora
'
'                If hora1 < 0 Or hora1 >= 24 Then
'
'                    MsgBox "la hora no debe ser mayor a 24", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'
'                Else
'
'                    hora = hora & Mid(MEHoraT, 3, Len(MEHoraT))
'                    MEHoraT = hora
'
'                End If
'
'
'
'            End If
'
'        End If
'
'        'Se validan los minutos
'        minutos = Mid(MEHoraT, 4, 2)
'
'        If minutos = "__" Then
'
'            minutos = Replace(minutos, "_", "0")
'            hora = Mid(MEHoraT, 1, 3) & minutos
'            MEHoraT = hora
'
'        Else
'
'            If Mid(minutos, 2, 2) = "_" Then
'
'                minutos = "0" & Mid(minutos, 1, 1)
'
'                minutos1 = minutos
'
'                If minutos1 < 0 Or minutos1 > 59 Then
'                    MsgBox "los minutos no deben ser mayor a 59", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'                Else
'                    hora = Mid(MEHoraT, 1, 3) & minutos
'                    MEHoraT = hora
'                End If
'
'            Else
'
'                minutos = Replace(minutos, "_", "0")
'
'                minutos1 = minutos
'
'                If minutos1 < 0 Or minutos1 > 59 Then
'                    MsgBox "los minutos no deben ser mayor a 59", vbCritical, "Uniformes Altima"
'                    KeepFocus = True
'                    nohay = 1
'                    Exit Sub
'                Else
'                    hora = Mid(MEHoraT, 1, 3) & minutos
'                    MEHoraT = hora
'                End If
'
'            End If
'        End If
'
'        If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 4) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) <> "" Then
'
'            RealizaOperaciones
'
'        End If
'
'    Else
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'    End If
'
'End Sub
'
'
'
'Private Sub Text1_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
'        Text1_Validate (False)
'        If nohay = 0 Then
'            EditKeyCode Grid2, Text1, KeyCode, Shift
'        End If
'    Else
'        EditKeyCode Grid2, Text1, KeyCode, Shift
'    End If
'End Sub
'
'Private Sub Text1_KeyPress(KeyAscii As Integer)
'
'    If KeyAscii = Asc(vbCr) Then
'        KeyAscii = 0
'    Else
'        If KeyAscii = 8 Or KeyAscii = 45 Or KeyAscii = 47 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
'
'        'ElseIf KeyAscii = 99 Or KeyAscii = 67 Then
'
'
'        Else
'            KeyAscii = 0
'        End If
'    End If
'
'End Sub
'
'Private Sub Text1_Validate(KeepFocus As Boolean)
'Dim FechaInicio As String
'Dim FechaFinal As String
'Dim FechaActual As String
'
'nohay = 0
'
'    If Text1.Text <> "" Or IsDate(Text1) Then
'
'         Text1 = Format(Text1, "DD/MM/YYYY")
'
''        FechaInicio = Format(dt1, "mmddyyyy")
''        FechaFinal = Format(dt2, "mmddyyyy")
''        FechaActual = Format(Text1, "mmddyyyy")
'
'        'If FechaInicio >= FechaActual And FechaFinal <= FechaActual Then
'        '    correcto
'        'End If
'
'        If Text1 >= dt1 Or Text1 <= dt2 Then
'        'If FechaInicio >= FechaFinal And FechaActual <= FechaFinal Then
'
'            stringfecha1 = Format(Text1, "MM/DD/YYYY")
'            'Consulta para Saber Si  hay registros _
'            con la HoraInicioLab especificada
'            Set mi_recordset = New ADODB.Recordset
'
'            Query = "SELECT HorasHabilesC" & _
'            " FROM TDiasCorte" & _
'            " WHERE NumCortador=" & Text2 & "" & _
'            " AND FechaC=#" & stringfecha1 & "#"
'
'            mi_recordset.ActiveConnection = mi_conexion
'            mi_recordset.CursorLocation = adUseClient
'            mi_recordset.CursorType = adOpenForwardOnly
'            mi_recordset.LockType = adLockReadOnly
'            mi_recordset.Source = Query
'            mi_recordset.Open Options:=adCmdText
'
'            'Si existen registros
'            If Not mi_recordset.EOF Then
'                If mi_recordset("HorasHabilesC").Value <> 0 Then
'                    Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = Format(mi_recordset("HorasHabilesC").Value, "###.00")
'                End If
'            Else
'
'                Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = ""
'                MsgBox "No hay Horas Hábiles para esta fecha, verifique en la pantalla de Hrs X Cortador", vbCritical, "Uniformes Altima"
'                nohay = 1
'                KeepFocus = True
'                Exit Sub
'            End If
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'            'Consulta para Saber Si  hay registros _
'            con la HoraInicioLab especificada
'            Set mi_recordset = New ADODB.Recordset
'
'            Query = "SELECT HoraInicioLab" & _
'            " FROM TCortadores" & _
'            " WHERE NumCortador=" & Text2 & ""
'
'            mi_recordset.ActiveConnection = mi_conexion
'            mi_recordset.CursorLocation = adUseClient
'            mi_recordset.CursorType = adOpenForwardOnly
'            mi_recordset.LockType = adLockReadOnly
'            mi_recordset.Source = Query
'            mi_recordset.Open Options:=adCmdText
'
'            'Si existen registros
'            If Not mi_recordset.EOF Then
'
'                Grid2.TextMatrix(Grid2.Row, Grid2.Col + 4) = FormatDateTime(mi_recordset("HoraInicioLab").Value, vbShortTime)
'
'            Else
'
'                Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = ""
'
'            End If
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'
'            If Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 4) <> "" Then
'
'                RealizaOperaciones
'
'            End If
'
'        Else
'
'             MsgBox "Fecha fuera del rango seleccionado", vbCritical, "Uniformes Altima"
'             nohay = 1
'             KeepFocus = True
'
'        End If
'
'    Else
'        nohay = 0
'        Text1.Text = ""
'
'    End If
'End Sub
'
'Public Sub SumaHorasTotales()
'
'    Dim ValorPositivo As String
'    Dim f As Integer
'    Dim ResultadoHoras As Double, SumahrsReal As Double
'
'    SumahrsReal = 0
'
'    'Procedimiento para que la fila del & _
'    grid2 este llenada correctamente y se sumen las horas totales
'    For f = 3 To Grid2.Rows - 1
'
'        If Grid2.TextMatrix(f, 0) <> cNuevaFila Then
'            If IsNumeric(Grid2.TextMatrix(f, Grid2.Col + 1)) Then
'
'                If Grid2.TextMatrix(f, Grid2.Col + 1) = "0" Or Grid2.TextMatrix(f, Grid2.Col + 1) = "" Then
'
'                    Grid2.TextMatrix(f, Grid2.Col + 1) = ""
'                    SumahrsReal = SumahrsReal + 0
'
'                Else
'
'                    ValorPositivo = Grid2.TextMatrix(f, Grid2.Col + 1)
'                    'Convierte el valor en positivo
'                'ValorPositivo = Abs(ValorPositivo)
'
'                    '--------------Minutos Reales--------------------------------
'                    cantidadentera = Mid(ValorPositivo, 1, InStr(1, ValorPositivo, ".") - 1)
'
'                    If cantidadentera = "" Then
'                        cantidadentera = 0
'                    End If
'
'                    cantidaddecimal = Right(ValorPositivo, 2)
'
'                    cantidadentera = cantidadentera * 60
'
'                    If cantidaddecimal <> 0 Then
'                        cantidaddecimal = Format$(cantidaddecimal, "##")
'                    End If
'
'                    CEntero = cantidadentera
'                    CDecimal = cantidaddecimal
'
'                    minutosplan = CEntero + CDecimal
'
'                    SumahrsReal = SumahrsReal + minutosplan
'
'                End If
'
'            Else
'
'                Grid2.TextMatrix(f, Grid2.Col + 1) = ""
'                SumahrsReal = SumahrsReal + 0
'
'            End If
'        End If
'    Next
'
'    'Convierte los minutos en horas y min
'    '--------------Horas/Minutos Terminados--------------------------------
'
'    HrsDiferencia = SumahrsReal / 60
'
'    HrsDiferencia = Abs(HrsDiferencia)
'
'    CEntero = Fix(HrsDiferencia)
'    CDecimal = Abs(SumahrsReal) - (CEntero * 60)
'
'    cantidaddecimal = CDecimal
'
'    If Len(cantidaddecimal) > 1 Then
'        cantidaddecimal = CDecimal
'    Else
'        cantidaddecimal = "0" & cantidaddecimal
'    End If
'
'    If SumahrsReal < 0 Then
'        Grid2.TextMatrix(2, Grid2.Col + 1) = "-" & CEntero & "." & cantidaddecimal
'
'        If Grid2.TextMatrix(2, Grid2.Col + 1) <> "0" Then
'            Grid2.TextMatrix(2, Grid2.Col + 1) = Format(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), "####.00")
'        End If
'
'    Else
'        Grid2.TextMatrix(2, Grid2.Col + 1) = CEntero & "." & cantidaddecimal
'
'        If Grid2.TextMatrix(2, Grid2.Col + 1) <> "0" Then
'            Grid2.TextMatrix(2, Grid2.Col + 1) = Format(Grid2.TextMatrix(2, Grid2.Col + 1), "####.00")
'        End If
'
'    End If
'
'
'End Sub
'
'Public Sub CalculaHPlan()
'    If Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = "" Then
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 4) = ""
'    Else
'
'        '--------------Minutos Planeados--------------------------------
'        cantidadentera = Mid(Text1, 1, InStr(1, Text1, ".") - 1)
'        If cantidadentera = "" Then
'            cantidadentera = 0
'        End If
'
'        cantidaddecimal = Right(Text1, 2)
'
'        cantidadentera = cantidadentera * 60
'
'        If cantidaddecimal <> 0 Then
'            cantidaddecimal = Format$(cantidaddecimal, "##")
'        End If
'
'        CEntero = cantidadentera
'        CDecimal = cantidaddecimal
'
'        minutosplan = CEntero + CDecimal
'
'        Calcula = DateAdd("n", minutosplan, Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1)) 'esto suma 10 minutos a las 20:00
'        Calcula = FormatDateTime(Calcula, vbShortTime)
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) = Calcula
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 4) = ""
'
'    End If
'
'End Sub
'
'Public Sub CalculaHFinal()
'
'    If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) = "" Then
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = MEHora
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) = ""
'    Else
'
'        '--------------Minutos Planeados--------------------------------
'        cantidadentera = Mid(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), 1, InStr(1, Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), ".") - 1)
'        If cantidadentera = "" Then
'            cantidadentera = 0
'        End If
'
'        cantidaddecimal = Right(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), 2)
'
'        cantidadentera = cantidadentera * 60
'
'        If cantidaddecimal <> 0 Then
'            cantidaddecimal = Format$(cantidaddecimal, "##")
'        End If
'
'        CEntero = cantidadentera
'        CDecimal = cantidaddecimal
'
'        minutosplan = CEntero + CDecimal
'
'        Calcula = DateAdd("n", minutosplan, MEHora) 'esto suma 10 minutos a las 20:00
'        Calcula = FormatDateTime(Calcula, vbShortTime)
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = Calcula
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) = ""
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) = ""
'    End If
'
'End Sub
'
'Public Sub CalculaHTermino()
'    Dim sHoras As Integer, sHoras2 As Integer, horas As Integer
'    Dim tiempo1 As String, tiempo2 As String
'    Dim x4 As String
'
'    sHoras = Mid(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), 1, 2)
'    sHoras2 = Mid(MEHoraT, 1, 2)
'
'    If sHoras >= 0 And sHoras <= 11 Then
'        tiempo1 = "AM"
'    ElseIf sHoras >= 12 And sHoras <= 23 Then
'        tiempo1 = "PM"
'    End If
'
'    If sHoras2 >= 0 And sHoras2 <= 11 Then
'        tiempo2 = "AM"
'    ElseIf sHoras2 >= 12 And sHoras2 <= 23 Then
'        tiempo2 = "PM"
'    End If
'
'    Dim fec As Date
'
'    If tiempo1 = "AM" Then
'
'        horas = DateDiff("h", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
'        'fec = CDate((Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) & "# & " " & tiempo1) - (#" & MEHoraT & "# & " " & tiempo2))
'
'        If horas < 0 Then
'            x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
'        ElseIf CInt(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3)) <= horas Then
'
'            x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
'
'        Else
'            If CInt(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3)) > 23 Then
'
'                x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
'
'            Else
'                If tiempo2 = "AM" Then
'                    x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
'                Else
'                    x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
'                End If
'            End If
'
'        End If
'
'
'    ElseIf tiempo1 = "PM" Then
'
'        If tiempo2 = "AM" Then
'
'            x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
'
'        ElseIf tiempo2 = "PM" Then
'
'            If CInt(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3)) > 10 Then
'                x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
'            Else
'                x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
'            End If
'
'
'        End If
'
'    End If
'
'    'x4 = DateDiff("n", shora, MEHoraT)
'
'
'
'
'
'    'sHoras = DateDiff("h", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
'    'sMinutos = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
''
''    shora = Format(TimeValue(MEHoraT) - TimeValue(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2)), "hh:mm")
''    MsgBox sHoras & " Horas, " & sMinutos & " Minutos"
''
'    'shora = Mid(FormatDateTime(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), vbLongTime), 1, 5)
'    'sMinutos = Mid(FormatDateTime(MEHoraT, vbLongTime), 1, 5)
'
'
'   ' x4 = DateDiff("n", shora, MEHoraT)
'    'x4 = shora - sMinutos
'
'    'MsgBox Format(shora - sMinutos, "Short Time")
'
'
'    'x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
'
'
'    '//aqui empieza
''    sHoras = Mid(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), 1, 2)
''    sHoras2 = Mid(MEHoraT, 1, 2)
''
''
''
''
''    If sHoras < 12 Then
''
''
''
''        If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) > 12 And sHoras2 <= 12 Then
''
''            x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
''
''        ElseIf Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) > 12 And sHoras2 > 12 Then
''
''            x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
''
''        ElseIf Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3) >= 12 And Mid(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), 1, 2) <= 23 Then
''
''            If sHoras2 <= 12 Then
''
''                x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
''
''            Else
''                x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
''            End If
''
''
''        Else
''            x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
''        End If
''
''
''
''    ElseIf sHoras >= 12 And sHoras <= 23 Then
''
''        If sHoras2 <= 12 Then
''
''            x4 = DateDiff("n", dt1 & " " & Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), dt1 + 1 & " " & MEHoraT)
''
''        Else
''            x4 = DateDiff("n", Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), MEHoraT)
''        End If
''
''    End If
''
'
'    '/////aqui termina
'
'
'    '--------------Horas/Minutos Terminados--------------------------------
'
'    HrsDiferencia = x4 / 60
'
'    HrsDiferencia = Abs(HrsDiferencia)
'
'    CEntero = Fix(HrsDiferencia)
'    CDecimal = Abs(x4) - (CEntero * 60)
'
'    cantidaddecimal = CDecimal
'
'    If Len(cantidaddecimal) > 1 Then
'        cantidaddecimal = CDecimal
'    Else
'        cantidaddecimal = "0" & cantidaddecimal
'    End If
'
'    If x4 < 0 Then
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = "-" & CEntero & "." & cantidaddecimal
'
'        If Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) <> 0 Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = Format(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), "####.00")
'        End If
'
'    Else
'        Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = CEntero & "." & cantidaddecimal
'
'        If Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) <> 0 Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) = Format(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), "####.00")
'        End If
'
'    End If
'
'    SumaHorasTotales
'
'End Sub
'
'Private Sub cmdAgregar_Click()
'
'    stringfecha1 = Format$(dt1, "mm/dd/yyyy")
'    stringfecha2 = Format$(dt2, "mm/dd/yyyy")
'
'    If Left(cmdAgregar.Caption, 8) = "&Agregar" Then
'
'        If Text2 = "" Then
'            MsgBox "Seleccione un cortador del combo.", vbCritical, "Uniformes Altima"
'            Exit Sub
'        End If
'
'
'        'Consulta para Saber Si no hay registros _
'        con la fecha especificada
'        Set mi_recordset = New ADODB.Recordset
'
'        Query = "SELECT FechaC" & _
'        " FROM TDiasCorte" & _
'        " WHERE NumCortador=" & Text2 & "" & _
'        " AND FechaC between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
'
'        mi_recordset.ActiveConnection = mi_conexion
'        mi_recordset.CursorLocation = adUseClient
'        mi_recordset.CursorType = adOpenForwardOnly
'        mi_recordset.LockType = adLockReadOnly
'        mi_recordset.Source = Query
'        mi_recordset.Open Options:=adCmdText
'
'        'Si existen registros
'        If Not mi_recordset.EOF Then
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'
'            'Consulta para Saber Si no hay registros _
'            con la fecha especificada
'            Set mi_recordset = New ADODB.Recordset
'
'            Query = "SELECT FechaCalculo" & _
'            " FROM TCalculoHorasCorte" & _
'            " WHERE NumCortador=" & Text2 & "" & _
'            " AND FechaCalculo between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
'
'            mi_recordset.ActiveConnection = mi_conexion
'            mi_recordset.CursorLocation = adUseClient
'            mi_recordset.CursorType = adOpenForwardOnly
'            mi_recordset.LockType = adLockReadOnly
'            mi_recordset.Source = Query
'            mi_recordset.Open Options:=adCmdText
'
'            'Si no existen registros
'            If mi_recordset.EOF Then
'
'                'Grid2.Visible = True
'                CabeceraGrid
'
'                Grid2.Row = 2
'                Grid2.Col = 1
'
'                With Grid2
'                    .Rows = .Rows + 1
'                    .TextMatrix(Grid2.Row, 0) = 1
'                    .TextMatrix(.Rows - 1, 0) = cNuevaFila
'                End With
'
'
'                'Cambiar el nombre al Botón
'                cmdAgregar.Caption = "Cancelar"
'                cmdAgregar.Picture = Picture3.Picture
'                cmdAgregar.ToolTipText = "Cancelar"
'                'Cambia propiedad de controles
'                dt1.Enabled = False
'                cmdGuardar.Enabled = True
'                Grid2.Enabled = True
'                Grid2.Visible = True
'                Grid2.SetFocus
'
'            Else ''Empieza a buscar los registros y los llena en el grid
'
'                'Consulta para Saber Si no hay registros _
'                con la fecha especificada
'                Set mi_recordset = New ADODB.Recordset
'
'                Query = "SELECT FechaCalculo" & _
'                " FROM TCalculoHorasCorte" & _
'                " WHERE NumCortador=" & Text2 & "" & _
'                " AND FechaCalculo between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
'
'                mi_recordset.ActiveConnection = mi_conexion
'                mi_recordset.CursorLocation = adUseClient
'                mi_recordset.CursorType = adOpenForwardOnly
'                mi_recordset.LockType = adLockReadOnly
'                mi_recordset.Source = Query
'                mi_recordset.Open Options:=adCmdText
'
'                'Si no existen registros
'                If Not mi_recordset.EOF Then
'
'                    'Grid2.Visible = True
'                    CabeceraGrid
'
'                    Grid2.Row = 2
'                    Grid2.Col = 1
'
'                    With Grid2
'                        '.Rows = .Rows + 1
'                        '.TextMatrix(Grid2.Row, 0) = 1
'                        '.TextMatrix(.Rows - 1, 0) = cNuevaFila
'                    End With
'
'                    CargaGrid2
'
'                    'Cambiar el nombre al Botón
'                    cmdAgregar.Caption = "Cancelar"
'                    cmdAgregar.Picture = Picture3.Picture
'                    cmdAgregar.ToolTipText = "Cancelar"
'                    'Cambia propiedad de controles
'                    dt1.Enabled = False
'                    cmdGuardar.Enabled = True
'                    Grid2.Enabled = True
'                    Grid2.Visible = True
'                    Grid2.SetFocus
'
'                End If
'            End If
'        Else
'            'La fecha que desea agregar ya existe
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'            MsgBox "No haz dado de alta las horas hábiles de ese cortador . " & vbCrLf & vbCrLf & _
'            "¡ Por favor captura en la pantalla de Captura de Horas x Cortador con la fecha especificada.!", vbCritical, "Uniformes Altima"
'            ComboCortador.SetFocus
'        End If
'
'    'Si se desea Cancelar se cambian las propiedades de los controles
'    ElseIf MsgBox("¿Esta seguro que desea Cancelar?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'        'Se cambia de nombre este botón y la imagen
'        cmdAgregar.Caption = "&Agregar"
'        cmdAgregar.Picture = Picture1.Picture
'        cmdAgregar.ToolTipText = "Agregar un Registro"
'        dt1.Value = Date
'        OcultarControles
'        cmdGuardar.Enabled = False
'        Grid2.Clear
'        Grid2.Enabled = False
'        Grid2.Visible = False
'        Grid2.CellBackColor = &H93BE89
'        Color = 0
'        seleccion = 0
'        dt1.Enabled = True
'        dt1.SetFocus
'
'    End If
'
'End Sub
'
'Public Sub CargaGrid2()
''Procedimiento para llenar el grid2 o tabla
'    Dim i As Integer, a As Integer
'
'    'Consulta para traer los datos de acuerdo al No de Pedido
'    Set mi_recordset = New ADODB.Recordset
'
'    Query = "SELECT FechaCalculo, Consecutivo, NumCortador" & _
'            ", HrsHabiles, HrsCorte, HrsInicioCorte, HrsInicioLab, HrsTermPlan" & _
'            " FROM TCalculoHorasCorte" & _
'            " WHERE NumCortador=" & Text2 & "" & _
'            " AND FechaCalculo between #" & stringfecha1 & "# AND #" & stringfecha2 & "#" & _
'            " ORDER BY FechaCalCulo, Consecutivo"
'
'    mi_recordset.ActiveConnection = mi_conexion
'    mi_recordset.CursorLocation = adUseClient
'    mi_recordset.CursorType = adOpenForwardOnly
'    mi_recordset.LockType = adLockReadOnly
'    mi_recordset.Source = Query
'    mi_recordset.Open Options:=adCmdText
'
''    Set Label15.DataSource = mi_recordset
''    Label15.DataField = "Consecutivo"
''    Set Label16.DataSource = mi_recordset
''    Label16.DataField = "NumCortador"
''    Set Label17.DataSource = mi_recordset
''    Label17.DataField = "HoraInicio"
''    Set Label42.DataSource = mi_recordset
''    Label42.DataField = "HoraTermino"
''    Set Label19.DataSource = mi_recordset
''    Label19.DataField = "TiempoCorte"
''    Set Label20.DataSource = mi_recordset
''    Label20.DataField = "SumaTiempoCorte"
''
'    Grid2.Rows = Grid2.Rows + mi_recordset.RecordCount
'
'    i = 2
'
'        While Not mi_recordset.EOF
'
'            'Se llenan los datos en el grid
'            Grid2.TextMatrix(i, 0) = mi_recordset("Consecutivo").Value
'            Grid2.TextMatrix(i, 1) = mi_recordset("FechaCalculo").Value
'            Grid2.TextMatrix(i, 2) = mi_recordset("HrsHabiles").Value
'            Grid2.TextMatrix(i, 3) = mi_recordset("HrsCorte").Value
'            Grid2.TextMatrix(i, 4) = mi_recordset("HrsInicioCorte").Value
'            Grid2.TextMatrix(i, 5) = mi_recordset("HrsInicioLab").Value
'            Grid2.TextMatrix(i, 6) = mi_recordset("HrsTermPlan").Value
'
'
'            'Se les da el formato por si vienen vacios u otra condicion
'
'            If Grid2.TextMatrix(i, 2) <> 0 Then
'
'                Grid2.TextMatrix(i, 2) = Format(Grid2.TextMatrix(i, 2), "####.00")
'
'            ElseIf Grid2.TextMatrix(i, 2) = 0 Then
'
'                Grid2.TextMatrix(i, 2) = ""
'
'            End If
'
'            If Grid2.TextMatrix(i, 3) <> 0 Then
'
'                Grid2.TextMatrix(i, 3) = Format(Grid2.TextMatrix(i, 3), "####.00")
'
'            ElseIf Grid2.TextMatrix(i, 3) = 0 Then
'
'                Grid2.TextMatrix(i, 3) = ""
'
'            End If
'
'            If Grid2.TextMatrix(i, 4) = "00:00" Then
'                Grid2.TextMatrix(i, 4) = ""
'            Else
'                Grid2.TextMatrix(i, 4) = FormatDateTime(Grid2.TextMatrix(i, 4), vbShortTime)
'            End If
'
'            If Grid2.TextMatrix(i, 5) = "00:00" Then
'                Grid2.TextMatrix(i, 5) = ""
'            Else
'                Grid2.TextMatrix(i, 5) = FormatDateTime(Grid2.TextMatrix(i, 5), vbShortTime)
'            End If
'
'            If Grid2.TextMatrix(i, 6) = "00:00" Then
'                Grid2.TextMatrix(i, 6) = ""
'            Else
'                Grid2.TextMatrix(i, 6) = FormatDateTime(Grid2.TextMatrix(i, 6), vbShortTime)
'            End If
'
'            If i Mod 2 <> 0 Then
'            Dim r As Integer, c As Integer
'
'                'Impar
'                r = i
'                c = 0
'                Grid2.Row = r: Grid2.Col = c: Grid2.ColSel = Grid2.Cols - 1
'                Grid2.FillStyle = flexFillRepeat: Grid2.CellBackColor = &HE0E0E0: Grid2.FillStyle = flexFillSingle
'            Else
'                'Par
'            End If
'
'            mi_recordset.MoveNext
'            i = i + 1
'        Wend
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'    'Grid2.Row = 1
'    'Grid2.Col = 1
'
'    ' Si nueva celda
'   Grid2.TextMatrix(Grid2.Rows - 1, 0) = cNuevaFila
'
'End Sub
'
'Private Sub cmdGuardar_Click()
'    Dim i As Integer, a As Integer, SiHay As Integer
'
'    If Grid2.TextMatrix(3, 0) = cNuevaFila Then
'        MsgBox "Debes llenar al menos una fila de la tabla", vbCritical, "Uniformes Altima"
'        Exit Sub
'    End If
'
'    If MEHora.Visible = True Then
'        If MEHora = "__:__" Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'        Else
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = MEHora
'        End If
'
'    ElseIf MEHoraT.Visible = True Then
'        If MEHoraT = "__:__" Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'        Else
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = MEHoraT
'        End If
'
'    ElseIf Text1.Visible = True Then
'        If Text1.Text = "" Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'        Else
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text1.Text
'        End If
'
'    ElseIf Text3.Visible = True Then
'        If Text3.Text = "" Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'        Else
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text3.Text
'        End If
'
'    ElseIf Text4.Visible = True Then
'        If Text4.Text = "" Then
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = ""
'        Else
'            Grid2.TextMatrix(Grid2.Row, Grid2.Col) = Text4.Text
'        End If
'
'    End If
'
'    'Entrar al evento
'    OcultarControles
'
'    'Procedimiento para saber si las filas del grid2 & _
'    han sido llenado correctamente
'
'    For i = 2 To Grid2.Rows - 1
'        If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
'            If Grid2.TextMatrix(i, 1) = "" Or Grid2.TextMatrix(i, 2) = "" Or Grid2.TextMatrix(i, 3) = "" Or Grid2.TextMatrix(i, 4) = "" Or Grid2.TextMatrix(i, 5) = "" Or Grid2.TextMatrix(i, 6) = "" Then
'                If MsgBox("La Fila " & Grid2.TextMatrix(i, 1) & " no ha sido llenada adecuadamente , desea llenar los campos faltantes", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'                    Exit Sub
'                Else
'                    Grid2.RemoveItem i
'                    'Actualizamos el grid2
'                    ' Mostrar los números en las filas
'                    Dim m As Integer
'                    For m = 1 To Grid2.Rows - 1
'                        If Grid2.TextMatrix(m, 0) <> cNuevaFila Then
'                            Grid2.TextMatrix(m, 0) = m
'                        End If
'                    Next
'                    Grid2.Row = Grid2.Rows - 1
'                    Grid2.Col = 1
'                    Grid2.Col = Grid2.Col
'                    Grid2.Row = Grid2.Row
'                    Grid2.RowSel = Grid2.Row
'                    Grid2.ColSel = Grid2.Col
'                    MsgBox "Se ha eliminado la fila deseada, vuelve a guardar los datos", vbInformation
'                    Exit Sub
'                End If
'            End If
'        End If
'    Next i
'
'
'    stringfecha1 = Format$(dt1, "mm/dd/yyyy")
'    stringfecha2 = Format$(dt2, "mm/dd/yyyy")
'
'    'Depende si se va a agregar o a modificar
'    If cmdAgregar.Enabled = True Then
'
'        'Consulta para Saber Si no hay registros _
'        con la fecha especificada
'        Set mi_recordset = New ADODB.Recordset
'
'        Query = "SELECT FechaCalculo" & _
'        " FROM TCalculoHorasCorte" & _
'        " WHERE NumCortador=" & Text2 & "" & _
'        " AND FechaCalculo between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
'
'        mi_recordset.ActiveConnection = mi_conexion
'        mi_recordset.CursorLocation = adUseClient
'        mi_recordset.CursorType = adOpenForwardOnly
'        mi_recordset.LockType = adLockReadOnly
'        mi_recordset.Source = Query
'        mi_recordset.Open Options:=adCmdText
'
'        'Si existen registros
'        If mi_recordset.EOF Then
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'
'            'Comando para insertar un registro
'            Set mi_comando = New ADODB.Command
'            'On Error Resume Next
'
'            'Aparece la Pantalla de Proceso
'            FProceso.Visible = True
'            LbProceso.Caption = " Espere un momento mientra se realiza el proceso."
'            LbCaso.Caption = "Guardando..."
'            'Entra al procedimiento
'            Set_Barra
'
'            RegTot = Grid2.Rows - 1
'
'            'Ciclo para insertar registros
'            For i = 2 To Grid2.Rows - 1
'
'                'Barra de Estado del porcentaje que se & _
'                va recorriendo de acuerdo al guardado
'                If i < Grid2.Rows Then
'                    DibujaBarra (i / RegTot)
'                End If
'
'                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
'
'
'                    If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" And Grid2.TextMatrix(i, 5) <> "" And Grid2.TextMatrix(i, 6) <> "" Then
'
'                        stringfecha1 = Format$(Grid2.TextMatrix(i, 1), "mm/dd/yyyy")
'
'                        Query = "INSERT INTO TCalculoHorasCorte(FechaCalculo" & _
'                        ", Consecutivo, NumCortador, HrsHabiles" & _
'                        ", HrsCorte, HrsInicioCorte, HrsInicioLab, HrsTermPlan)" & _
'                        " VALUES (#" & stringfecha1 & "#" & _
'                        "," & Grid2.TextMatrix(i, 0) & "" & _
'                        "," & Text2 & "" & _
'                        "," & Grid2.TextMatrix(i, 2) & "" & _
'                        "," & Grid2.TextMatrix(i, 3) & "" & _
'                        ",#" & Grid2.TextMatrix(i, 4) & "#" & _
'                        ",#" & Grid2.TextMatrix(i, 5) & "#" & _
'                        ",#" & Grid2.TextMatrix(i, 6) & "#)"
'
'                        With mi_comando
'                        .ActiveConnection = mi_conexion
'                        .CommandText = Query
'                        .CommandType = adCmdText
'                        End With
'                        mi_comando.Execute registro
'
'
'                    End If
'
'                End If
'            Next i
'
'            'La pantalla del proceso se oculta
'            FProceso.Visible = False
'
'            If registro > 0 Then
'                MsgBox "El registro se ha insertado", vbInformation + vbOKOnly
'                'Se cambia de nombre este botón y la imagen
'                cmdAgregar.Caption = "&Agregar"
'                cmdAgregar.Picture = Picture1.Picture
'                cmdAgregar.ToolTipText = "Agregar un Registro"
'
'            End If
'        End If
'
''    ElseIf cmdBuscar.Enabled = True Then
''
''        'Consulta para Saber Si no hay registros _
''        con la fecha especificada
''        Set mi_recordset = New ADODB.Recordset
''
''        Query = "SELECT FechaC" & _
''        " FROM TDiasCorte" & _
''        " WHERE NumCortador=" & Text2 & "" & _
''        " AND FechaC between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
''
''        mi_recordset.ActiveConnection = mi_conexion
''        mi_recordset.CursorLocation = adUseClient
''        mi_recordset.CursorType = adOpenForwardOnly
''        mi_recordset.LockType = adLockReadOnly
''        mi_recordset.Source = Query
''        mi_recordset.Open Options:=adCmdText
''
''
''        'Si existen registros
''        If Not mi_recordset.EOF Then
''
''            mi_recordset.Close
''            Set mi_recordset = Nothing
''
''            'Borramos los datos relacionados con la fecha especifica _
''            en la bd, para que despues posteriormente volvamos a insertar _
''            las nuevas modificaciones
''            Query = "DELETE FROM TCalculoHorasCorte" & _
''                    " WHERE FechaC between #" & stringfecha1 & "# AND #" & stringfecha2 & "#"
''            'Ejecuta la sentencia
''            mi_conexion.Execute Query, registro, adCmdText
''
''            'Comando para insertar un registro
''            Set mi_comando = New ADODB.Command
''            'On Error Resume Next
''
''            'Aparece la Pantalla de Proceso
''            FProceso.Visible = True
''            LbProceso.Caption = " Espere un momento mientra se realiza el proceso."
''            LbCaso.Caption = "Modificando..."
''            'Entra al procedimiento
''            Set_Barra
''
''            RegTot = Grid2.Rows - 1
''
''            'Ciclo para insertar registros
''            For i = 2 To Grid2.Rows - 1
''
''                'Barra de Estado del porcentaje que se & _
''                va recorriendo de acuerdo al guardado
''                If i < Grid2.Rows Then
''                    DibujaBarra (i / RegTot)
''                End If
''
''                If Grid2.TextMatrix(i, 0) <> cNuevaFila Then
''
''
''                    If Grid2.TextMatrix(i, 1) <> "" And Grid2.TextMatrix(i, 2) <> "" And Grid2.TextMatrix(i, 3) <> "" And Grid2.TextMatrix(i, 4) <> "" And Grid2.TextMatrix(i, 5) <> "" And Grid2.TextMatrix(i, 6) <> "" Then
''
''                        stringfecha1 = Format$(Grid2.TextMatrix(i, 0), "mm/dd/yyyy")
''
''                        Query = "INSERT INTO TCalculoHorasCorte(FechaCalculo" & _
'                        ", Consecutivo, NumCortador, HrsHabiles" & _
'                        ", HrsCorte, HrsInicioCorte, HrsInicioLab, HrsTermPlan)" & _
'                        " VALUES (#" & stringfecha1 & "#" & _
'                        "," & Grid2.TextMatrix(i, 0) & "" & _
'                        "," & Text2 & "" & _
'                        "," & Grid2.TextMatrix(i, 2) & "" & _
'                        "," & Grid2.TextMatrix(i, 3) & "" & _
'                        ",#" & Grid2.TextMatrix(i, 4) & "#" & _
'                        ",#" & Grid2.TextMatrix(i, 5) & "#" & _
'                        ",#" & Grid2.TextMatrix(i, 6) & "#)"
''
''                        With mi_comando
''                        .ActiveConnection = mi_conexion
''                        .CommandText = Query
''                        .CommandType = adCmdText
''                        End With
''                        mi_comando.Execute registro
''
''
''                    End If
''
''                End If
''            Next i
''
''
''            'La pantalla del proceso se oculta
''            FProceso.Visible = False
''
''            If registro > 0 Then
''                MsgBox "El registro se ha modificado", vbInformation + vbOKOnly
''                'Se cambia de nombre este botón y la imagen
''                cmdBuscar.Caption = "&Buscar"
''                cmdBuscar.Picture = Picture2.Picture
''                cmdBuscar.ToolTipText = "Buscar un Registro"
''            End If
''        End If
'
'    End If
'
'    'Cambiar las propiedades de los controles
'    'Se cambia de nombre este botón y la imagen
'    dt1.Value = Date
'    dt2.Value = Date
'    dt1.Enabled = True
'    dt2.Enabled = True
'    OcultarControles
'    LlenaComboCortador
'    cmdGuardar.Enabled = False
'    Grid2.Clear
'    Grid2.Enabled = False
'    Grid2.Visible = False
'    Grid2.CellBackColor = &H93BE89
'    Color = 0
'    seleccion = 0
'    ComboCortador.Locked = False
'    ComboCortador.SetFocus
'
'
'End Sub
'
'Private Sub ExportarExcel_Click()
'    Dim xlsApp As Object
'    Dim xlsWkBook As Object
'    Dim xlsWkHoja As Object
'    Dim iFila As Integer, IColumna As Integer
'
'    'Creamos el objeto de instancia de Excel y sus propiedades
'    Set xlsApp = CreateObject("Excel.Application")
'    Set xlsWkBook = xlsApp.Workbooks.Add
'    Set xlsWkHoja = xlsWkBook.Worksheets(1)
'
''    'Desplgamos y abrimos el doc. de excel y los controles
''    xlsApp.Visible = True
''    xlsApp.UserControl = True
'
'    'Poner los margenes al doc. de excel
'    With xlsApp.ActiveSheet.PageSetup
'        .LeftMargin = .Application.CentimetersToPoints(0.5)
'        .RightMargin = .Application.CentimetersToPoints(0.5)
'        .TopMargin = .Application.CentimetersToPoints(0.5)
'        .BottomMargin = .Application.CentimetersToPoints(0.5)
'    End With
'
'    'Aparece la pantalla de proceso
'    FProceso.Visible = True
'    Set_Barra
'    LbProceso.Caption = " Espere mientras se muestra el informe en excel."
'    LbCaso.Caption = "Realizando..."
'    'RegTot = Grid2.Rows - 1
'
'    'Vamos leyendo el gris y lo vamos insertando en la hoja de excel
'    For iFila = 1 To Grid2.Rows - 2
'
'        'Barra de Estado del porcentaje que se & _
'        va recorriendo de acuerdo al guardado
'        If iFila < Grid2.Rows Then
'            DibujaBarra (iFila / Grid2.Rows)
'        End If
'
'        For IColumna = 0 To Grid2.Cols - 1
'            xlsWkHoja.Cells(iFila + 1, IColumna + 1) = Grid2.TextMatrix(iFila, IColumna) 'Agregamos el dato del grid a la celda de excel
'            xlsWkHoja.Cells(iFila + 1, IColumna + 1).HorizontalAlignment = 3 'Centrar la celda horizontalmente
'            xlsWkHoja.Cells(iFila + 1, IColumna + 1).VerticalAlignment = 2 'Centrar la celda verticalmente
'            xlsWkHoja.Cells(iFila + 1, IColumna + 1).Borders.LineStyle = 1 'Estilo del borde y linea
'
'        Next IColumna
'    Next iFila
'
''    xlsWkHoja.Rows(Celda).Insert Shift:=xlDown
'
'    'Automatiza el ancho y largo de las celdas
'    xlsApp.Selection.CurrentRegion.Columns.AutoFit
'    xlsApp.Selection.CurrentRegion.Rows.AutoFit
'
'    'Esta intruccion nos sirve para agregar columnas o filas _
'    en nuestra hoja de excel
'    'xlsWkHoja.Columns(1).Insert Shift:=xlDown
'    xlsWkHoja.Rows(1).Insert Shift:=xlDown
'    xlsWkHoja.Rows(1).Insert Shift:=xlDown
'    xlsWkHoja.Rows(1).Insert Shift:=xlDown
'    xlsWkHoja.Rows(1).Insert Shift:=xlDown
'
'    'Borramos las columnas que no deseamos _
'    que aparezcan en nuestra hoja
'    'xlsWkHoja.Columns(1).Delete Shift:=xlDown
'
'    'Hacemos nuestro encabezado
'    IColumna = (Grid2.Cols)
'    iFila = Abs(IColumna / 2)
'    xlsWkHoja.Cells(1, iFila) = "Horas Realizadas X Cortador"
'    xlsWkHoja.Cells(1, iFila).HorizontalAlignment = 3
'    xlsWkHoja.Cells(1, iFila).VerticalAlignment = 2
'    xlsWkHoja.Cells(1, iFila).Font.Size = 16
'    xlsWkHoja.Cells(1, iFila).Font.Name = "Times New Roman"
'    xlsWkHoja.Cells(1, iFila).Font.Shadow = True
'
'    xlsWkHoja.Cells(3, 2) = "Fecha:"
'    xlsWkHoja.Cells(3, 3) = dt1.Value
'    xlsWkHoja.Cells(3, 2).HorizontalAlignment = 3
'    xlsWkHoja.Cells(3, 2).VerticalAlignment = 2
'    xlsWkHoja.Cells(3, 3).HorizontalAlignment = 3
'    xlsWkHoja.Cells(3, 3).VerticalAlignment = 2
'    xlsWkHoja.Cells(3, 2).Font.Size = 13
'    xlsWkHoja.Cells(3, 2).Font.Name = "Times New Roman"
'    xlsWkHoja.Cells(3, 3).Font.Size = 13
'    xlsWkHoja.Cells(3, 3).Font.Name = "Times New Roman"
'
'    xlsWkHoja.Columns(1).Delete Shift:=xlDown
'
'    'Desplgamos y abrimos el doc. de excel y los controles
'    xlsApp.Visible = True
'    xlsApp.UserControl = True
'
'    ' limpiamos las referencias de Excel
'    Set xlsWkBook = Nothing
'    Set xlsWkHoja = Nothing
'    Set xlsApp = Nothing
'
'    'Se oculta la pantalla de status
'    FProceso.Visible = False
'
'    MsgBox "El proceso ha sido efectuado satisfactoriamente" & vbCrLf & vbCrLf & _
'    "        Verifique su reporte en excel", vbInformation + vbOKOnly, "Uniformes Altima"
'
'End Sub
'
'Private Sub cmdEliminar_Click()
'    If cmdAgregar.Enabled = True Then
'        MsgBox "No es posible realizar el proceso ", vbExclamation, "Aviso"
'    Else
'        'Consulta para saber si la fecha ya existe en la bd
'        Set mi_recordset = New ADODB.Recordset
'
'        Query = "SELECT FechaCalculo" & _
'        " FROM TCalculoHorasCorte" & _
'        " WHERE FechaCalculo =#" & stringfecha1 & "#"
'
'        mi_recordset.ActiveConnection = mi_conexion
'        mi_recordset.CursorLocation = adUseClient
'        mi_recordset.CursorType = adOpenForwardOnly
'        mi_recordset.LockType = adLockReadOnly
'        mi_recordset.Source = Query
'        mi_recordset.Open Options:=adCmdText
'
'        'Si existen registros
'        If Not mi_recordset.EOF Then
'
'            mi_recordset.Close
'            Set mi_recordset = Nothing
'
'            If MsgBox("¿Esta seguro que desea eliminar los registros?", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'
'
'                OcultarControles
'
'                'Borramos los datos relacionados con la fecha especifica _
'                en la bd, para que despues posteriormente volvamos a insertar _
'                las nuevas modificaciones
'                Query = "DELETE FROM TCalculoHorasCorte" & _
'                        " WHERE FechaCalculo =#" & stringfecha1 & "#"
'                'Ejecuta la sentencia
'                mi_conexion.Execute Query, registro, adCmdText
'
'                MsgBox "Los registros fueron eliminados de la base de datos.", vbInformation + vbOKOnly
'                'Se cambia de nombre este botón y la imagen
'                cmdBuscar.Caption = "&Buscar"
'                cmdBuscar.Picture = Picture2.Picture
'                cmdBuscar.ToolTipText = "Buscar un Registro"
'                'Cambiar las propiedades de los controles
'                dt1.Value = Date
'                OcultarControles
'                cmdBuscar.Enabled = True
'                cmdAgregar.Enabled = True
'                cmdGuardar.Enabled = False
'                cmdEliminar.Enabled = False
'                ExportarExcel.Enabled = False
'                'cmdCerrar.Enabled = True
'                Grid2.Clear
'                Grid2.Enabled = False
'                Grid2.Visible = False
'                Grid2.CellBackColor = &H93BE89
'                Color = 0
'                seleccion = 0
'                dt1.Enabled = True
'                dt1.SetFocus
'            End If
'        Else
'
'        End If
'    End If
'End Sub
'
'Private Sub cmdCerrar_Click()
'If MsgBox("¿Esta seguro que desea Salir de la ventana?" & vbCrLf & vbCrLf & _
'    "Los cambios realizados no se efectuaran si Acepta", vbExclamation + vbYesNo, "Aviso") = vbYes Then
'        'Cierra la conexion de la bd y la ventana
'        mi_conexion.Close
'        Set mi_conexion = Nothing
'        Unload Me
'    End If
'
'End Sub
'
'Private Sub DibujaBarra(ByVal Porcentaje As Double)
'    'Procedimiento para ir dibujando el procedimiento & _
'    de Porcentaje
'    Dim strPorcentaje As String
'    If Porcentaje < 0 Or Porcentaje > 100 Then
'        Exit Sub
'    End If
'    strPorcentaje = Format(Porcentaje, "#0 %")
'    lblBarra.Width = Porcentaje * lblfondo.Width
'    DoEvents
'    lblPercentUp.Caption = strPorcentaje
'    DoEvents
'    lblPercentDown.Caption = strPorcentaje
'    DoEvents
'End Sub
'
'Private Sub Set_Barra()
''Procedimiento que va llenando las barras
'    With lblPercentDown
'            .Top = 0
'            .Left = (lblfondo.Width / 2) - (lblPercentDown.Width / 2)
'            .ForeColor = lblBarra.BackColor
'            .Height = lblfondo.Height
'    End With
'
'    With lblPercentUp
'            .Top = lblPercentDown.Top
'            .Left = lblPercentDown.Left
'            .Height = lblPercentDown.Height
'            .Width = lblPercentDown.Width
'            .ForeColor = lblfondo.BackColor
'    End With
'
'    With lblBarra
'        .Top = lblfondo.Top
'        .Left = lblfondo.Left
'        .Width = 0
'        .Height = lblfondo.Height
'        .ZOrder 0
'    End With
'
'    DibujaBarra 0
'End Sub
'
'Sub LlenaComboCortador()
'
'
'    'Consulta para traer los datos de acuerdo a los & _
'    procesos que haya en la BD
'
'    Set mi_recordset = New ADODB.Recordset
'
'    With mi_recordset   'Abrir un Recordset
'        .ActiveConnection = mi_conexion
'        .CursorLocation = adUseClient
'        .CursorType = adOpenStatic
'        .LockType = adLockReadOnly
'        .Source = "SELECT DISTINCT(C.NombreCortador) AS Cortador" & _
'        " FROM TCortadores AS C, TDiasCorte AS D" & _
'        " WHERE C.NumCortador=D.NumCortador" & _
'        " ORDER BY C.NombreCortador;"
'        .Open Options:=adCmdText
'    End With
'
'    ComboCortador.Clear
'    While Not mi_recordset.EOF
'        ComboCortador.AddItem mi_recordset("Cortador").Value
'        mi_recordset.MoveNext
'    Wend
'
'    mi_recordset.Close  'Cerrar el Recordset
'    Set mi_recordset = Nothing
'
'End Sub
'
'Private Sub ComboCortador_Validate(Cancel As Boolean)
'    'Consulta para traer los datos de acuerdo a los & _
'    procesos que haya en la BD
'
'    Set mi_recordset = New ADODB.Recordset
'
'    With mi_recordset   'Abrir un Recordset
'        .ActiveConnection = mi_conexion
'        .CursorLocation = adUseClient
'        .CursorType = adOpenStatic
'        .LockType = adLockReadOnly
'        .Source = "SELECT NumCortador" & _
'        " FROM TCortadores" & _
'        " WHERE NombreCortador='" & ComboCortador.Text & "';"
'        .Open Options:=adCmdText
'    End With
'
'    If Not mi_recordset.EOF Then
'        Text2.Text = mi_recordset("NumCortador").Value
'    End If
'
'    mi_recordset.Close
'    Set mi_recordset = Nothing
'
'End Sub
'
'Private Sub Text3_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
'        Text3_Validate (False)
'        If nohay = 0 Then
'            EditKeyCode Grid2, Text3, KeyCode, Shift
'        End If
'    Else
'        EditKeyCode Grid2, Text3, KeyCode, Shift
'    End If
'End Sub
'
'Private Sub Text3_KeyPress(KeyAscii As Integer)
'    If KeyAscii = Asc(vbCr) Then
'        KeyAscii = 0
'    Else
'        'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
'        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
'        Else
'            KeyAscii = 0
'        End If
'    End If
'End Sub
'
'Private Sub Text3_Validate(KeepFocus As Boolean)
'    nohay = 0
'
'    If Text3.Text <> "" Then
'        Dim puntos As Double
'        Dim cuantos As Double
'        Dim sCuantos As Double
'        Dim Inicio As Integer
'
'        sCuantos = 0
'        Inicio = 1
'
'        puntos = InStr(Inicio, Text3.Text, ".")
'        Do While puntos > 0
'        sCuantos = sCuantos + 1
'            Inicio = puntos + 1
'            puntos = InStr(Inicio, Text3.Text, ".")
'        Loop
'        cuantos = sCuantos
'
'        If cuantos = 1 Or cuantos = 0 Then
'            nohay = 0
'            Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
'
'            If IsNumeric(Text3) Then
'                If Text3 <> 0 Then
'                    Text3 = Format(Text3, "####.00")
'
'                    If cuantos = 1 Then
'                        cantidadentera = Mid(Text3, 1, InStr(1, Text3, ".") - 1)
'                        If cantidadentera = "" Then
'                            cantidadentera = 0
'                        End If
'
'                        cantidaddecimal = Right(Text3, 2)
'
'                        If cantidaddecimal < 60 Then
'                            Text3.Text = cantidadentera & "." & cantidaddecimal
'
'                            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3) <> "" Then
'
'                               RealizaOperaciones
'
'                            End If
'
'                        Else
'                            'Si la cantidad decimal es mayor a 59 entonces _
'                            el usuario debe introducir un numero menor
'
'                            nohay = 1
'                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & _
'                            "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"
'                            If Text3.Visible = True Then
'                                KeepFocus = True
'                            End If
'
'                        End If
'                    End If
'                Else
'                    nohay = 0
'                    Text3.Text = ""
'                End If
'            Else
'                nohay = 0
'                Text3.Text = ""
'            End If
'        Else
'            nohay = 1
'            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"
'            If Text3.Visible = True Then
'                KeepFocus = True
'            End If
'        End If
'    Else
'        Text3 = ""
'    End If
'End Sub
'
'Private Sub Text4_KeyDown(KeyCode As Integer, Shift As Integer)
'    If KeyCode = 27 Or KeyCode = 13 Or KeyCode = 37 Or KeyCode = 38 Or KeyCode = 39 Or KeyCode = 40 Then
'        Text4_Validate (False)
'        If nohay = 0 Then
'            EditKeyCode Grid2, Text4, KeyCode, Shift
'        End If
'    Else
'        EditKeyCode Grid2, Text4, KeyCode, Shift
'    End If
'End Sub
'
'Private Sub Text4_KeyPress(KeyAscii As Integer)
'    If KeyAscii = Asc(vbCr) Then
'        KeyAscii = 0
'    Else
'        'If KeyAscii = 8 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then
'        If KeyAscii = 8 Or KeyAscii = 46 Or KeyAscii = 48 Or KeyAscii = 49 Or KeyAscii = 50 Or KeyAscii = 51 Or KeyAscii = 52 Or KeyAscii = 53 Or KeyAscii = 54 Or KeyAscii = 55 Or KeyAscii = 56 Or KeyAscii = 57 Then 'KeyAscii <> 39 Then
'        Else
'            KeyAscii = 0
'        End If
'    End If
'End Sub
'
'Private Sub Text4_Validate(KeepFocus As Boolean)
'    nohay = 0
'
'    If Text3.Text <> "" Then
'        Dim puntos As Double
'        Dim cuantos As Double
'        Dim sCuantos As Double
'        Dim Inicio As Integer
'
'        sCuantos = 0
'        Inicio = 1
'
'        puntos = InStr(Inicio, Text4.Text, ".")
'        Do While puntos > 0
'        sCuantos = sCuantos + 1
'            Inicio = puntos + 1
'            puntos = InStr(Inicio, Text4.Text, ".")
'        Loop
'        cuantos = sCuantos
'
'        If cuantos = 1 Or cuantos = 0 Then
'            nohay = 0
'            Dim cantidadreal As String, cantidadentera As String, cantidaddecimal As String
'
'            If IsNumeric(Text4) Then
'                If Text4 <> 0 Then
'                    Text4 = Format(Text4, "####.00")
'
'                    If cuantos = 1 Then
'                        cantidadentera = Mid(Text4, 1, InStr(1, Text4, ".") - 1)
'                        If cantidadentera = "" Then
'                            cantidadentera = 0
'                        End If
'
'                        cantidaddecimal = Right(Text4, 2)
'
'                        If cantidaddecimal < 60 Then
'                            Text4.Text = cantidadentera & "." & cantidaddecimal
'
'                            If Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1) <> "" And Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2) <> "" Then
'
'                               RealizaOperaciones
'
'                            End If
'
'                        Else
'                            'Si la cantidad decimal es mayor a 59 entonces _
'                            el usuario debe introducir un numero menor
'
'                            nohay = 1
'                            MsgBox "Tu cantidad en minutos no debe sobrepasar los 59" & vbCrLf & _
'                            "¡Por favor checa que la cantidad sea correcta!", vbCritical, "Uniformes Altima"
'                            If Text4.Visible = True Then
'                                KeepFocus = True
'                            End If
'
'                        End If
'                    End If
'                Else
'                    nohay = 0
'                    Text4.Text = ""
'                End If
'            Else
'                nohay = 0
'                Text4.Text = ""
'            End If
'        Else
'            nohay = 1
'            MsgBox "No debes introducir mas de dos puntos", vbCritical, "Uniformes Altima"
'            If Text4.Visible = True Then
'                KeepFocus = True
'            End If
'        End If
'    Else
'        Text4 = ""
'    End If
'End Sub
'
'Public Sub RealizaOperaciones()
'    Dim HrsConsumidas As String, HrsDisponibles As String, HrsAsignar As String
'    Dim HrsFinal As String, Habil As Double
'
'    If Grid2.Col = 1 Then
'
'        HrsConsumidas = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3), Grid2.TextMatrix(Grid2.Row, Grid2.Col + 4))
'
'        HrsDisponibles = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), HrsConsumidas)
'
'        HrsAsignar = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2), HrsDisponibles)
'
'        If HrsAsignar > 0 Then
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 4), Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1))
'
'        Else
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3), Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2))
'
'        End If
'
'        Grid2.TextMatrix(Grid2.Row, Grid2.Cols - 1) = FormatDateTime(HrsFinal, vbShortTime)
'
'    ElseIf Grid2.Col = 2 Then
'
'        HrsConsumidas = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2), Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3))
'
'        HrsDisponibles = RestarHrsMin(Text3, HrsConsumidas)
'
'        HrsAsignar = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), HrsDisponibles)
'
'        If HrsAsignar > 0 Then
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 3), Text3)
'
'        Else
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2), Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1))
'
'        End If
'
'        Grid2.TextMatrix(Grid2.Row, Grid2.Cols - 1) = FormatDateTime(HrsFinal, vbShortTime)
'
'    ElseIf Grid2.Col = 3 Then
'
'        HrsConsumidas = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2))
'
'        HrsDisponibles = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), HrsConsumidas)
'
'        HrsAsignar = RestarHrsMin(Text4, HrsDisponibles)
'
'        If HrsAsignar > 0 Then
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 2), Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1))
'
'        Else
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), Text4)
'
'        End If
'
'        Grid2.TextMatrix(Grid2.Row, Grid2.Cols - 1) = FormatDateTime(HrsFinal, vbShortTime)
'
'    ElseIf Grid2.Col = 4 Then
'
'        HrsConsumidas = RestarHrsMin(MEHora, Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1))
'
'        HrsDisponibles = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), HrsConsumidas)
'
'        HrsAsignar = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), HrsDisponibles)
'
'        If HrsAsignar > 0 Then
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col + 1), Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2))
'
'        Else
'
'            HrsFinal = HoraFinal(MEHora, Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1))
'
'        End If
'
'        Grid2.TextMatrix(Grid2.Row, Grid2.Cols - 1) = FormatDateTime(HrsFinal, vbShortTime)
'
'    ElseIf Grid2.Col = 5 Then
'
'        HrsConsumidas = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), MEHoraT)
'
'        HrsDisponibles = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3), HrsConsumidas)
'
'        HrsAsignar = RestarHrsMin(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2), HrsDisponibles)
'
'        If HrsAsignar > 0 Then
'
'            HrsFinal = HoraFinal(MEHoraT, Grid2.TextMatrix(Grid2.Row, Grid2.Col - 3))
'
'        Else
'
'            HrsFinal = HoraFinal(Grid2.TextMatrix(Grid2.Row, Grid2.Col - 1), Grid2.TextMatrix(Grid2.Row, Grid2.Col - 2))
'
'        End If
'
'        Grid2.TextMatrix(Grid2.Row, Grid2.Cols - 1) = FormatDateTime(HrsFinal, vbShortTime)
'
''        Habil = Grid2.TextMatrix(Grid2.Row, Grid2.Cols - 1)
''
''        If Habil = 0 Then
''            Grid2.TextMatrix(Grid2.Row, Grid2.Cols) = 0
''        Else
''
''        End If
'
'    End If
'
'
'
'
'
'
'
''    MsgBox HrsConsumidas
''    MsgBox HrsDisponibles
''    MsgBox HrsAsignar
'End Sub
'
'Private Function HoraFinal(HoraLaboral As String, horahabil As String) As String
'    Dim MinHabil As Double
'    Dim horas As Double, minutos As Double
'    Dim Sumahoras As Double, Sumaminutos As Double
'
''--------------Minutos habiles----------------------------------------
'    cantidadentera = Mid(horahabil, 1, InStr(1, horahabil, ".") - 1)
'    If cantidadentera = "" Then
'        cantidadentera = 0
'    End If
'
'    cantidaddecimal = Right(horahabil, 2)
'
'    cantidadentera = cantidadentera * 60
'
'    If cantidaddecimal <> 0 Then
'        cantidaddecimal = Format$(cantidaddecimal, "##")
'    End If
'
'    CEntero = cantidadentera
'    CDecimal = cantidaddecimal
'
'    MinHabil = CEntero + CDecimal
''-----------------------------------------------------------------------
'
'    HoraFinal = DateAdd("n", MinHabil, HoraLaboral) 'esto suma MinHabil minutos a HoraLaboral
'
'
''
''
'''--------------Horas/Minutos Laborales----------------------------------------
''    horas = Mid(HoraLaboral, 1, InStr(1, HoraLaboral, ":") - 1)
''    minutos = Right(HoraLaboral, 2)
''
''    Sumaminutos = MinHabil + minutos
''
''
''    If Sumaminutos < 60 Then
''
''        HoraFinal = horas & ":" & Sumaminutos
''
''    Else
''
''        While (60 < Sumaminutos)
''
''            Sumaminutos = Sumaminutos - 60
''            horas = horas + 1
''
''            If horas = 24 Then
''                horas = 0
''            End If
''
''        Wend
''
''        HoraFinal = horas & ":" & Sumaminutos
''
''    End If
'
'End Function
'
'
'Private Function ConvierteHMin(ByVal minutos As Double) As String
'    Dim HrsConsumidas As String
'
'    HrsDiferencia = minutos / 60
'
'    HrsDiferencia = Abs(HrsDiferencia)
'
'    CEntero = Fix(HrsDiferencia)
'    CDecimal = Abs(minutos) - (CEntero * 60)
'
'    If minutos < 0 Then
'        If Len(CDecimal) = 1 Then
'            HrsConsumidas = "-" & CEntero & ".0" & CDecimal
'        Else
'            HrsConsumidas = "-" & CEntero & "." & CDecimal
'        End If
'
'    Else
'        If Len(CDecimal) = 1 Then
'            HrsConsumidas = CEntero & ".0" & CDecimal
'        Else
'            HrsConsumidas = CEntero & "." & CDecimal
'        End If
'    End If
'
'   ConvierteHMin = HrsConsumidas
'
'End Function
'
'Private Function RestarHrs(HoraIni As Date, HoraFin As Date) As String
'    Dim Min As Double
'    Dim HrsRegreso As String
'
'    Min = DateDiff("n", HoraFin, HoraIni)
'
'    HrsDiferencia = Min / 60
'
'    HrsDiferencia = Abs(HrsDiferencia)
'
'    CEntero = Fix(HrsDiferencia)
'    CDecimal = Abs(Min) - (CEntero * 60)
'
'    If Min < 0 Then
'        If Len(CDecimal) = 1 Then
'            HrsRegreso = "-" & CEntero & ".0" & CDecimal
'        Else
'            HrsRegreso = "-" & CEntero & "." & CDecimal
'        End If
'
'    Else
'        If Len(CDecimal) = 1 Then
'            HrsRegreso = CEntero & ".0" & CDecimal
'        Else
'            HrsRegreso = CEntero & "." & CDecimal
'        End If
'    End If
'
'   RestarHrs = HrsRegreso
'
'
'End Function
'
'Private Function RestarHrsMin(HoraIni As String, HoraFin As String) As String
'    Dim HoraInicial As String, HoraLaboral As String
'    Dim MinInicial As Double, MinLaboral As Double, RestaMin As Double
'
'    HoraInicial = Replace(HoraIni, ":", ".")
'    HoraLaboral = Replace(HoraFin, ":", ".")
'
''--------------Minutos Iniciales----------------------------------------
'    cantidadentera = Mid(HoraInicial, 1, InStr(1, HoraInicial, ".") - 1)
'    If cantidadentera = "" Then
'        cantidadentera = 0
'    End If
'
'    cantidaddecimal = Right(HoraInicial, 2)
'
'    cantidadentera = cantidadentera * 60
'
'    If cantidaddecimal <> 0 Then
'        cantidaddecimal = Format$(cantidaddecimal, "##")
'    End If
'
'    CEntero = cantidadentera
'    CDecimal = cantidaddecimal
'
'    MinInicial = CEntero + CDecimal
''-----------------------------------------------------------------------
'
''--------------Minutos Laboral------------------------------------------
'    cantidadentera = Mid(HoraLaboral, 1, InStr(1, HoraLaboral, ".") - 1)
'    If cantidadentera = "" Then
'        cantidadentera = 0
'    End If
'
'    cantidaddecimal = Right(HoraLaboral, 2)
'
'    cantidadentera = cantidadentera * 60
'
'    If cantidaddecimal <> 0 Then
'        cantidaddecimal = Format$(cantidaddecimal, "##")
'    End If
'
'    CEntero = cantidadentera
'    CDecimal = cantidaddecimal
'
'    MinLaboral = CEntero + CDecimal
'
''--------------------------------------------------------------------------
'
'    'Se restan los minutos
'    RestaMin = MinInicial - MinLaboral
'
''-------------------Convierte los minutos en Horas y Min-------------------
''-----------------------Horas/Minutos Calculados---------------------------
'
'    HrsDiferencia = RestaMin / 60
'
'    HrsDiferencia = Abs(HrsDiferencia)
'
'    CEntero = Fix(HrsDiferencia)
'    CDecimal = Abs(RestaMin) - (CEntero * 60)
'
'    cantidaddecimal = CDecimal
'
'    If Len(cantidaddecimal) > 1 Then
'        cantidaddecimal = CDecimal
'    Else
'        cantidaddecimal = "0" & cantidaddecimal
'    End If
'
'    If RestaMin < 0 Then
'
'        RestarHrsMin = "-" & CEntero & "." & cantidaddecimal
'
'    Else
'
'        RestarHrsMin = CEntero & "." & cantidaddecimal
'
'    End If
'
'End Function
'
'Private Function GetRestaHoras1(HoraIni As Date, HoraFin As Date) As Single
'    GetRestaHoras1 = DateDiff("n", HoraIni, HoraFin)
'    GetRestaHoras1 = DateDiff("n", HoraIni, HoraFin) / 60
'End Function
'
'
'Private Function GetRestaHoras2(HoraIni As Date, HoraFin As Date) As Date
'    'GetRestaHoras2 = Format(DateAdd("n", (DateDiff("n", HoraIni, HoraFin) / 60) * 60, Date), "hh:nn")
'    GetRestaHoras2 = DateDiff("n", HoraIni, HoraFin) / 60
'    'GetRestaHoras2 = Format((DateDiff("n", HoraIni, HoraFin) / 60) * 60, "hh:nn")
'End Function
'
'Private Sub TestRestaHoras_Click()
'    MsgBox "Valor=" & GetRestaHoras1("08:00", "14:50"), vbInformation, "Como Número "
'    MsgBox "Valor=" & GetRestaHoras2("14:00", "10:50"), vbInformation, "Como Fecha/Hora"
'    MsgBox "Valor=" & GetRestaHoras2(CDate(Date & " 14:00"), CDate(Date & " 10:50")), vbInformation, "Como Fecha/Hora"
'
'    MsgBox 8 - 2
'    MsgBox DateDiff("n", "00:00", "00:50")
'
'    Dim t1 As Date, t2 As Date, tFinal As Date
'    t1 = #1/22/2004 2:50:02 PM#
'    t2 = #1/22/2004 8:00:02 AM#
'
'    'tFinal = t1 + t2 'Esto Si es válido
'    MsgBox tFinal
'    MsgBox Format(t1 - t2, "short time")
'
'
'End Sub
'
