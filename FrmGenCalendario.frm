VERSION 5.00
Begin VB.Form FrmGenCalendario 
   Caption         =   "Form1"
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8745
   LinkTopic       =   "Form1"
   ScaleHeight     =   3195
   ScaleWidth      =   8745
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "Marcar Feriados no Laborables"
      Height          =   255
      Left            =   600
      TabIndex        =   9
      Top             =   1440
      Width           =   4935
   End
   Begin VB.TextBox Tferiado 
      Height          =   285
      Left            =   120
      TabIndex        =   7
      Text            =   "'01/01/2013','28/03/2013','29/03/2013','01/05/2013','29/06/2013','29/07/2013'"
      Top             =   1080
      Width           =   7215
   End
   Begin VB.CommandButton CmdAvaFechas 
      Caption         =   "2- Proceso de Actualizacion de Dias avance"
      Height          =   495
      Left            =   1440
      TabIndex        =   6
      Top             =   2520
      Width           =   3855
   End
   Begin VB.TextBox tper 
      Height          =   285
      Left            =   1560
      TabIndex        =   4
      Top             =   2160
      Width           =   1455
   End
   Begin VB.CommandButton CmdProceso 
      Caption         =   "1- Proceso de Generacion de Calendario"
      Height          =   495
      Left            =   4200
      TabIndex        =   3
      Top             =   120
      Width           =   4095
   End
   Begin VB.TextBox tFecha2 
      Height          =   285
      Left            =   2760
      TabIndex        =   2
      Top             =   120
      Width           =   1335
   End
   Begin VB.TextBox tFecha1 
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin VB.Label Label1 
      Caption         =   "Lista Feriados"
      Height          =   495
      Index           =   2
      Left            =   120
      TabIndex        =   8
      Top             =   840
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Periodo (yyyy-mm) :"
      Height          =   495
      Index           =   1
      Left            =   360
      TabIndex        =   5
      Top             =   2040
      Width           =   975
   End
   Begin VB.Label Label1 
      Caption         =   "Rango Fec"
      Height          =   255
      Index           =   0
      Left            =   240
      TabIndex        =   1
      Top             =   120
      Width           =   975
   End
End
Attribute VB_Name = "FrmGenCalendario"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdAvaFechas_Click()
Dim ps_per As rdoResultset

pub_cadena = "select * from abra_calendario where cal_periodo = '" & Trim(tper.Text) & "' and cal_laborable = 'S' order by cal_fecha"
Set ps_per = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
wdiasTot = 0
WdiasAVA = 0
Do Until ps_per.EOF
WdiasAVA = WdiasAVA + 1
wdiasTot = wdiasTot + 1
ps_per.Edit
ps_per!cal_diasava = WdiasAVA
ps_per.Update
ps_per.MoveNext
Loop
pub_cadena = "update abra_calendario set cal_diastot = " & wdiasTot & " where cal_periodo = '" & Trim(tper.Text) & "'"
CN.Execute pub_cadena
MsgBox "Termnado dias totales : " & wdiasTot

End Sub

Private Sub CmdProceso_Click()
Dim wfecha1 As Date
Dim wfecha2 As Date
Dim wDiafecha As Date
Dim ps_cal As rdoResultset
wfecha1 = tFecha1.Text
wfecha2 = tFecha2.Text
wDiafecha = wfecha1
pub_cadena = "select * from abra_calendario where cal_periodo = '00-0000'"
Set ps_cal = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

Do Until wDiafecha >= wfecha2
   ps_cal.AddNew
   ps_cal!cal_periodo = Format(wDiafecha, "yyyy") & "-" & Format(wDiafecha, "mm")
   ps_cal!cal_fecha = Format(wDiafecha, "dd/mm/yyyy")
   If DatePart("w", CDate(wDiafecha)) = 1 Then
   ps_cal!cal_laborable = "N"
   Else
   ps_cal!cal_laborable = "S"
   End If
   ps_cal!cal_diastot = 0
   ps_cal!cal_diasava = 0
   ps_cal.Update
   wDiafecha = DateAdd("d", 1, CDate(wDiafecha))
Loop
MsgBox "temrina"
End Sub

Private Sub Command1_Click()
pub_cadena = "update abra_calendario set cal_laborable = 'N' where cal_fecha in (" & Tferiado.Text & ")"
CN.Execute pub_cadena
End Sub
