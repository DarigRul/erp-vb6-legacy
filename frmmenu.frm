VERSION 5.00
Begin VB.Form MDIForm1 
   AutoRedraw      =   -1  'True
   Caption         =   "Uniformes Altima S.A. de C.V"
   ClientHeight    =   3930
   ClientLeft      =   165
   ClientTop       =   855
   ClientWidth     =   7110
   Icon            =   "frmmenu.frx":0000
   LinkTopic       =   "MDIForm1"
   Picture         =   "frmmenu.frx":030A
   ScaleHeight     =   3930
   ScaleMode       =   0  'User
   ScaleWidth      =   4941.554
   StartUpPosition =   3  'Windows Default
   WindowState     =   2  'Maximized
   Begin VB.Timer Timer1 
      Interval        =   400
      Left            =   3720
      Top             =   2280
   End
   Begin VB.Menu mnuArchivo 
      Caption         =   "&Archivo"
      Begin VB.Menu submnuSalir 
         Caption         =   "&Salir"
         Shortcut        =   ^{F9}
      End
   End
   Begin VB.Menu mnuCatalogos 
      Caption         =   "Catalogos"
      Begin VB.Menu submnuClientes 
         Caption         =   "Clientes"
         Shortcut        =   ^C
      End
      Begin VB.Menu submnuForros 
         Caption         =   "Forros"
         Shortcut        =   ^F
      End
      Begin VB.Menu submnuMateriales 
         Caption         =   "Materiales"
         Shortcut        =   ^M
      End
      Begin VB.Menu submnuPrendas 
         Caption         =   "Prendas"
         Shortcut        =   ^P
      End
      Begin VB.Menu submnuTelas 
         Caption         =   "Telas"
         Shortcut        =   ^T
      End
      Begin VB.Menu submnuAgentes 
         Caption         =   "Agentes"
         Shortcut        =   ^A
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim mi_comando As Command
Dim mi_conexion As Connection
Dim mi_recordset As Recordset
Dim CAT As String

Private Sub Form_Load()
CAT = MDIForm1.Caption + Space(200)
Set mi_conexion = New ADODB.Connection

mi_conexion.ConnectionString = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=C:\ALTIMA EN UNIFORMES\ALTIMA EN UNIFORMES.mdb;Persist Security Info=False"
mi_conexion.Open

'Set mi_recordset = New ADODB.Recordset
End Sub

Private Sub submnuAgentes_Click()
CATALOGO_DE_AGENTES.Show
End Sub

Private Sub submnuClientes_Click()
CATALOGO_DE_CLIENTES.Show
End Sub

Private Sub submnuForros_Click()
CATALOGO_DE_FORROS.Show
End Sub

Private Sub submnuMateriales_Click()
CATALOGO_DE_MATERIALES.Show
End Sub

Private Sub submnuPrendas_Click()
CATALOGO_DE_PRENDAS.Show
End Sub

Private Sub submnuSalir_Click()
End
End Sub

Private Sub submnuTelas_Click()
CATALOGO_DE_TELAS.Show
End Sub

Private Sub Timer1_Timer()
CAT = right(CAT, 1) + Mid(CAT, 1, Len(CAT) - 1)
MDIForm1.Caption = CAT
End Sub
