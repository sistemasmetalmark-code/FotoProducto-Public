VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FrmControlCosto 
   Caption         =   "Reconciliar Costos - Logistica"
   ClientHeight    =   9045
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   18810
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9045
   ScaleWidth      =   18810
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame2 
      Caption         =   "Cuadre de Costos - Mercaderias : "
      Height          =   1095
      Left            =   120
      TabIndex        =   7
      Top             =   7800
      Width           =   15735
   End
   Begin VB.Frame FrmControlCosto 
      Caption         =   "Cuadre de Costos - Mercaderias : "
      Height          =   6975
      Left            =   120
      TabIndex        =   1
      Top             =   840
      Width           =   18615
      Begin VB.CheckBox Check1 
         Caption         =   "X Proveedor"
         Height          =   195
         Left            =   9120
         TabIndex        =   12
         Top             =   240
         Width           =   1215
      End
      Begin VB.CommandButton Command2 
         Caption         =   "\/"
         Height          =   375
         Left            =   17880
         TabIndex        =   11
         Top             =   2760
         Width           =   615
      End
      Begin MSFlexGridLib.MSFlexGrid GridEAsoc 
         Height          =   2415
         Left            =   8640
         TabIndex        =   10
         Top             =   4440
         Width           =   9855
         _ExtentX        =   17383
         _ExtentY        =   4260
         _Version        =   393216
      End
      Begin MSFlexGridLib.MSFlexGrid GridDoc 
         Height          =   6615
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   8415
         _ExtentX        =   14843
         _ExtentY        =   11668
         _Version        =   393216
      End
      Begin MSFlexGridLib.MSFlexGrid GridEP 
         Height          =   3975
         Left            =   8640
         TabIndex        =   9
         Top             =   480
         Width           =   9255
         _ExtentX        =   16325
         _ExtentY        =   7011
         _Version        =   393216
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Seleccion : "
      Height          =   735
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   15735
      Begin VB.CommandButton CmdMostrarPer 
         Caption         =   "Mostrar"
         Height          =   375
         Left            =   8760
         TabIndex        =   6
         Top             =   240
         Width           =   1935
      End
      Begin VB.ComboBox Combo1 
         Height          =   315
         Left            =   1080
         TabIndex        =   3
         Text            =   "Combo1"
         Top             =   240
         Width           =   1935
      End
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BorderStyle     =   1  'Fixed Single
         Caption         =   "Abierto"
         Height          =   255
         Left            =   3840
         TabIndex        =   5
         Top             =   240
         Width           =   1335
      End
      Begin VB.Label LblEti 
         Caption         =   "Estado :"
         Height          =   255
         Index           =   1
         Left            =   3240
         TabIndex        =   4
         Top             =   240
         Width           =   735
      End
      Begin VB.Label LblEti 
         Caption         =   "Periodo :"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   2
         Top             =   240
         Width           =   735
      End
   End
End
Attribute VB_Name = "FrmControlCosto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdMostrarPer_Click()
Cade_GridEP
Cade_GridDoc
End Sub

Private Sub Form_Load()
CenterMe Me


End Sub

Private Sub Cade_GridEP()
GridEP.Cols = 10
GridEP.Rows = 1
GridEP.TextMatrix(0, 0) = "Fec.Contab"
GridEP.TextMatrix(0, 1) = "Fec.Docum"
GridEP.TextMatrix(0, 2) = "Proveedor"
GridEP.TextMatrix(0, 3) = "Nro.Docum."
GridEP.TextMatrix(0, 4) = "Ref."
GridEP.TextMatrix(0, 5) = "Mon."
GridEP.TextMatrix(0, 6) = "ValorCompra"
GridEP.TextMatrix(0, 7) = ""
GridEP.TextMatrix(0, 8) = ""
GridEP.TextMatrix(0, 9) = ""
GridEP.RowHeight(0) = 300

GridEP.ColWidth(0) = 900
GridEP.ColWidth(1) = 900
GridEP.ColWidth(2) = 2800
GridEP.ColWidth(3) = 1000
GridEP.ColWidth(4) = 1000
GridEP.ColWidth(5) = 500
GridEP.ColWidth(6) = 1200
GridEP.ColWidth(7) = 0
GridEP.ColWidth(8) = 0
GridEP.ColWidth(9) = 0

End Sub
Private Sub Cade_GridDoc()
GridDoc.Cols = 10
GridDoc.Rows = 1
GridDoc.TextMatrix(0, 0) = "Fec.Contab"
GridDoc.TextMatrix(0, 1) = "Proveedor"
GridDoc.TextMatrix(0, 2) = "Nro.Docum."
GridDoc.TextMatrix(0, 3) = "Ref."
GridDoc.TextMatrix(0, 4) = "Mon."
GridDoc.TextMatrix(0, 5) = "ValorCompra"
GridDoc.TextMatrix(0, 6) = ""
GridDoc.TextMatrix(0, 7) = ""
GridDoc.TextMatrix(0, 8) = ""
GridDoc.TextMatrix(0, 9) = ""
GridDoc.RowHeight(0) = 300

GridDoc.ColWidth(0) = 900
GridDoc.ColWidth(1) = 2800
GridDoc.ColWidth(2) = 1000
GridDoc.ColWidth(3) = 1000
GridDoc.ColWidth(4) = 500
GridDoc.ColWidth(5) = 1200
GridDoc.ColWidth(6) = 0
GridDoc.ColWidth(7) = 0
GridDoc.ColWidth(8) = 0
GridDoc.ColWidth(9) = 0


End Sub
