VERSION 5.00
Begin VB.Form Form1 
   Caption         =   "Form1"
   ClientHeight    =   5460
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10605
   LinkTopic       =   "Form1"
   ScaleHeight     =   5460
   ScaleWidth      =   10605
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text1 
      Height          =   615
      Left            =   720
      TabIndex        =   1
      Text            =   "Text1"
      Top             =   240
      Width           =   1575
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Command1"
      Height          =   495
      Left            =   3000
      TabIndex        =   0
      Top             =   480
      Width           =   3255
   End
   Begin VB.OLE OLE1 
      Class           =   "Excel.Sheet.12"
      Height          =   3975
      Left            =   1200
      OleObjectBlob   =   "GraficaEje.frx":0000
      SizeMode        =   3  'Zoom
      SourceDoc       =   "D:\Sistemas\SAP con OSBusiness Visual 6 y NET\SAP-FotoProducto-3A\GRAF.xlsx"
      TabIndex        =   2
      Top             =   1320
      Width           =   8415
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim xl As Object
Dim wsfile1
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "D:\Sistemas\SAP con OSBusiness Visual 6 y NET\SAP-FotoProducto-3A\GRAF.xlsx"
xl.Cells(1, 1) = "Colocar " & Text1.Text
xl.Cells(3, 2) = Val(Text1.Text)
xl.Cells(3, 6) = Val(Text1.Text)
xl.DisplayAlerts = False
xl.Workbooks(1).Save
xl.Workbooks(1).Close

Set xl = Nothing

OLE1.Update

End Sub

