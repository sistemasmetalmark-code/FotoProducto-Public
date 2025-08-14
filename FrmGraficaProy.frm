VERSION 5.00
Begin VB.Form FrmGraficaProy 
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
   Begin VB.TextBox tMax 
      Height          =   285
      Left            =   9480
      TabIndex        =   8
      Text            =   "8"
      Top             =   480
      Width           =   375
   End
   Begin VB.TextBox Tmin 
      Height          =   285
      Left            =   9480
      TabIndex        =   7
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
      TabIndex        =   4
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
      Picture         =   "FrmGraficaProy.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   2
      Top             =   0
      Width           =   465
   End
   Begin VB.CommandButton CmdMG 
      Caption         =   "Mostrar Proyección"
      Height          =   375
      Left            =   6360
      TabIndex        =   1
      Top             =   240
      Width           =   1815
   End
   Begin VB.ComboBox CmbClase 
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
      TabIndex        =   0
      Top             =   240
      Width           =   4815
   End
   Begin VB.OLE OLE1 
      Class           =   "Excel.Sheet.12"
      Height          =   8295
      Left            =   120
      OleObjectBlob   =   "FrmGraficaProy.frx":014A
      SizeMode        =   3  'Zoom
      SourceDoc       =   "C:\Grupoabra\PROY-CLASES.xlsx"
      TabIndex        =   9
      Top             =   960
      Visible         =   0   'False
      Width           =   13815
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
      TabIndex        =   6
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
      TabIndex        =   5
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
      TabIndex        =   3
      Top             =   240
      Width           =   855
   End
End
Attribute VB_Name = "FrmGraficaProy"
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
If Val(Right(CmbClase.Text, 8)) = 0 Then
  MsgBox "Selecionar alguna Clase.", 48, "Clase"
  Exit Sub
End If
OLE1.Visible = False
DoEvents
Screen.MousePointer = 13
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "C:\Grupoabra\PROY-CLASES.xlsx"
For efil = 3 To 14
xl.Cells(efil, 2) = 0
xl.Cells(efil, 3) = 0
xl.Cells(efil, 4) = 0
xl.Cells(efil, 5) = 0
xl.Cells(efil, 6) = 0
xl.Cells(efil, 7) = 0
xl.Cells(efil, 8) = 0
xl.Cells(efil, 9) = 0
xl.Cells(efil, 10) = 0
Next efil

pub_cadena = "select * from Abra_Proyeccion_Semana where clase = " & Val(Right(CmbClase.Text, 8)) & " "
'pub_cadena = "select * from Abra_Proyeccion_Semana where clase = 20 "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
efil = 2
If Not X.EOF Then
 If Val(X!StockAct) <> 0 Then
    wcosuni = Format(X!ValorAct / Val(X!StockAct), "0.0000")
 Else
   wcosuni = 0
 End If
 ValorxSem = Format((Val(X!vtasact) * Val(wcosuni)) * Val(tMax.Text), "0.00")
 xl.Cells(4, 17) = Format(X!PesoAct, "0.0000")    'StockAct
 xl.Cells(6, 17) = Format(X!ValorAct, "0.00")
 xl.Cells(8, 17) = Format(ValorxSem, "0.00")
 If Val(X!ValorAct) - Val(ValorxSem) < 0 Then
   xl.Cells(10, 16) = "Valor Faltante S/. ="
   xl.Cells(10, 17) = Format(Val(X!ValorAct) - Val(ValorxSem), "0.00")
 Else
 xl.Cells(10, 16) = "Valor Sobrante  S/. ="
   xl.Cells(10, 17) = Format(Val(X!ValorAct) - Val(ValorxSem), "0.00")
 End If
   xl.Cells(2, 2) = Format(X(2).Name, "ddd dd-mm-yy")
   xl.Cells(2, 3) = Format(X(3).Name, "ddd dd-mm-yy")
   xl.Cells(2, 4) = Format(X(4).Name, "ddd dd-mm-yy")
   xl.Cells(2, 5) = Format(X(5).Name, "ddd dd-mm-yy")
   xl.Cells(2, 6) = Format(X(6).Name, "ddd dd-mm-yy")
   xl.Cells(2, 7) = Format(X(7).Name, "ddd dd-mm-yy")
   xl.Cells(2, 8) = Format(X(8).Name, "ddd dd-mm-yy")
   xl.Cells(2, 9) = Format(X(9).Name, "ddd dd-mm-yy")
   xl.Cells(2, 10) = Format(X(10).Name, "ddd dd-mm-yy")
   

End If
Do Until X.EOF
 efil = efil + 1
 If X.AbsolutePosition > 12 Then Exit Do
 xl.Cells(efil, 15) = Format(Val(Tmin.Text), "0")
 xl.Cells(efil, 14) = Format(Val(tMax.Text), "0")
  
 xl.Cells(efil, 1) = Format(X(1), "ddd dd-mm-yy")
 xl.Cells(efil, 2) = Format(X(2), "0.00")
 xl.Cells(efil, 3) = Format(X(3), "0.00")
 xl.Cells(efil, 4) = Format(X(4), "0.00")
 xl.Cells(efil, 5) = Format(X(5), "0.00")
 xl.Cells(efil, 6) = Format(X(6), "0.00")
 xl.Cells(efil, 7) = Format(X(7), "0.00")
 xl.Cells(efil, 8) = Format(X(8), "0.00")
 xl.Cells(efil, 9) = Format(X(9), "0.00")
 If Check1.Value = 1 Then
 xl.Cells(efil, 10) = 0 'Format(X(10), "0.00")
 Else
 xl.Cells(efil, 10) = Format(X(10), "0.00")
 End If
 X.MoveNext
'xl.Cells(3, 2) = Val(Text1.Text)
'xl.Cells(3, 6) = Val(Text1.Text)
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
CmbClase.Clear
pub_cadena = "select  * from [@SYP_CLASE] as c where c.Code in ( select distinct clase from Abra_Proyeccion_Semana) "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
Do Until X.EOF
   CmbClase.AddItem Trim(X!Name) & String(80, " ") & X!Code
X.MoveNext
Loop

End Sub
