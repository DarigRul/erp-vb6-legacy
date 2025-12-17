VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Begin VB.Form BusquedaGral 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Busqueda Avanzada"
   ClientHeight    =   7575
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6480
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7575
   ScaleWidth      =   6480
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FrGrilla 
      Appearance      =   0  'Flat
      BackColor       =   &H80000000&
      ForeColor       =   &H80000008&
      Height          =   6615
      Left            =   0
      TabIndex        =   1
      Top             =   840
      Width           =   6375
      Begin MSDataGridLib.DataGrid GrQuery 
         Height          =   6255
         Left            =   120
         TabIndex        =   2
         Top             =   240
         Width           =   6135
         _ExtentX        =   10821
         _ExtentY        =   11033
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   0   'False
         BackColor       =   12632256
         ColumnHeaders   =   -1  'True
         ForeColor       =   4194304
         HeadLines       =   1
         RowHeight       =   15
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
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
         ColumnCount     =   2
         BeginProperty Column00 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   ""
            Caption         =   ""
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            AllowRowSizing  =   0   'False
            AllowSizing     =   0   'False
            Locked          =   -1  'True
            BeginProperty Column00 
            EndProperty
            BeginProperty Column01 
            EndProperty
         EndProperty
      End
   End
   Begin VB.TextBox Text1 
      BackColor       =   &H80000004&
      Height          =   285
      Left            =   120
      TabIndex        =   0
      Top             =   360
      Width           =   6255
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   0
      OleObjectBlob   =   "frmBusquedaGral.frx":0000
      Top             =   0
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Registros que comienzan con:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2055
   End
End
Attribute VB_Name = "BusquedaGral"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************'
'********************* PROGRAMA BUSQUEDA DE CLIENTES ****************************'
'********************************************************************************'
'Descripción: Programa para poder buscar lregistros en forma general.
'
'Observaciones: La busqueda es de acuerdo a la busqueda de la pantalla activa
'
'Autor: J. Pablo Castillo Sánchez
'********************************************************************************'
'********************************************************************************'
Option Explicit

Dim CRITERIO    As String

Dim regresaid   As String

Dim columnaSel  As Integer

Dim mi_conexion As ADODB.Connection

Dim rst         As ADODB.Recordset

Dim Consulta    As String

Private Sub Form_Load()
    Aplicar_skin Me
    'Abrir Conexion a la Base de datos
    Set mi_conexion = New ADODB.Connection
    'ist10909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=\\Unialtima\BASE\ALTIMA.mdb;Persist Security Info=False"
    'ist220909 mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & Path_BD & ";Persist Security Info=False"
    'ist121009 mi_conexion.ConnectionString = Cad_Conexion_DB
    'ist121009 mi_conexion.Open
    
    Call usersesion.conecta(mi_conexion, False)
    
    Set rst = New ADODB.Recordset
    
    rst.CursorLocation = adUseClient
    rst.Open Consulta, mi_conexion, adOpenDynamic, adLockOptimistic
    Set GrQuery.DataSource = rst
    
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    rst.Close
    Set rst = Nothing
    mi_conexion.Close
    Set mi_conexion = Nothing
    'regresaid = 0
End Sub

Private Sub GrQuery_Click()
    'GrQuery_Validate1 True
    columnaSel = GrQuery.SelStartCol
End Sub

Private Sub GrQuery_DblClick()
    GrQuery.col = 0
    
    If GrQuery.ROW = -1 Then
        regresaid = ""
    Else
    
        regresaid = GrQuery
    
    End If
    
    'vsconecction = regresaid
    Unload Me
End Sub

Private Sub Text1_Change()

    Dim CRITERIO As String

    Dim mensaje  As String

    Select Case columnaSel
        
        Case Else
           
            If columnaSel = -1 Then
                columnaSel = 0
            End If
             
            CRITERIO = GrQuery.Columns(columnaSel).DataField
            mensaje = Consulta & " WHERE "
             
            Set rst = New ADODB.Recordset
            rst.CursorLocation = adUseClient
            rst.Open mensaje & CRITERIO & " LIKE '%" & Text1 & "%' ORDER BY " & CRITERIO, mi_conexion, adOpenDynamic, adLockOptimistic
            'rst.Open "select * from TTelas" & _
             " WHERE " & CRITERIO & " LIKE '%" & Text1 & "%' ORDER BY " & CRITERIO, mi_conexion, adOpenDynamic, adLockOptimistic
            Set GrQuery.DataSource = rst
                                    
    End Select

End Sub

Public Sub Cargar(ByRef vsconecction As String, ByVal Query As String)
    'Muestra la ventana y no se cierra hasta que el usuario _
     no realice ninguna operacion
    Consulta = Query
    Me.Show 1
    
    'El usuario realiza una operacion, si el usuario selecciono un cliente _
     entonces regresa el id, si cancelo o cerro la ventana se cancela la busqueda
    vsconecction = regresaid
    
End Sub

