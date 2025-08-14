VERSION 5.00
Begin VB.Form FrmGraficaDisp 
   BackColor       =   &H00404000&
   Caption         =   "Proyección Grafica  - Clases"
   ClientHeight    =   9315
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   14055
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9315
   ScaleWidth      =   14055
   StartUpPosition =   3  'Windows Default
   Begin VB.ComboBox CmbSede 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   960
      Sorted          =   -1  'True
      Style           =   2  'Dropdown List
      TabIndex        =   8
      Top             =   240
      Width           =   4815
   End
   Begin VB.TextBox tMax 
      Height          =   285
      Left            =   9480
      TabIndex        =   7
      Text            =   "8"
      Top             =   480
      Width           =   375
   End
   Begin VB.TextBox Tmin 
      Height          =   285
      Left            =   9480
      TabIndex        =   6
      Text            =   "2"
      Top             =   120
      Width           =   375
   End
   Begin VB.CheckBox Check1 
      BackColor       =   &H00404000&
      Caption         =   "Quitar 11"
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   10440
      TabIndex        =   3
      Top             =   240
      Width           =   2055
   End
   Begin VB.CommandButton cmdCerrar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   13200
      Picture         =   "FrmGraficaDisp.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   1
      Top             =   0
      Width           =   465
   End
   Begin VB.CommandButton CmdMG 
      Caption         =   "Mostrar Proyección"
      Height          =   375
      Left            =   6360
      TabIndex        =   0
      Top             =   240
      Width           =   1815
   End
   Begin VB.Label Label3 
      BackStyle       =   0  'Transparent
      Caption         =   "Max Sem :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8400
      TabIndex        =   5
      Top             =   480
      Width           =   1095
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Min Sem :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Left            =   8400
      TabIndex        =   4
      Top             =   120
      Width           =   1095
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clase :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FrmGraficaDisp"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCerrar_Click()
Unload Me
End Sub


Private Sub CmdMG_Click()
On Error GoTo sale
Dim ValorxSem As Currency
Dim wcosuni  As Currency
Dim xl As Object
Dim wsfile1
Dim efil As Integer
If Val(Right(CmbSede.Text, 8)) = 0 Then
  MsgBox "Selecionar alguna Sede.", 48, "Sede"
  Exit Sub
End If
OLE1.Visible = False
DoEvents
Screen.MousePointer = 13
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
'xl.Workbooks.Open "C:\Grupoabra\DispStock.xlsx.xlsx"
xl.Workbooks.Open "\\terminalsap\SAP - 3A\FotoProducto\DispStock.xlsx"
For efil = 4 To 28
xl.Cells(efil, 1) = 0
xl.Cells(efil, 2) = 0
xl.Cells(efil, 3) = 0
xl.Cells(efil, 4) = 0
xl.Cells(efil, 5) = 0
xl.Cells(efil, 6) = 0
xl.Cells(efil, 7) = 0
xl.Cells(efil, 8) = 0
xl.Cells(efil, 9) = 0
xl.Cells(efil, 10) = 0
xl.Cells(efil, 11) = 0
xl.Cells(efil, 12) = 0
xl.Cells(efil, 13) = 0
Next efil

pub_cadena = "select * from Abra_Proyeccion_Semana where clase = " & Val(Right(CmbClase.Text, 8)) & " "

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
efil = 2
Do Until X.EOF
 efil = efil + 1
 If X.AbsolutePosition > 28 Then Exit Do
 xl.Cells(efil, 1) = X(0)
 xl.Cells(efil, 2) = X(1)
 xl.Cells(efil, 3) = X(2)
 xl.Cells(efil, 4) = X(3)
 xl.Cells(efil, 5) = X(4)
 xl.Cells(efil, 6) = X(5)
 xl.Cells(efil, 7) = X(6)
 xl.Cells(efil, 8) = X(7)
 X.MoveNext
Loop


xl.DisplayAlerts = False
'xl.Application.Visible = True
xl.Workbooks(1).Save
xl.Workbooks(1).Close

Set xl = Nothing
Screen.MousePointer = 0
OLE1.Update
OLE1.Visible = True
DoEvents

sale:

End Sub

Private Sub Form_Load()
CenterMe Me
CmbSede.Clear
pub_cadena = "select  * from abra_sedes"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
Do Until X.EOF
   CmbSede.AddItem Trim(X!Name) & String(80, " ") & X!Code
X.MoveNext
Loop

End Sub
