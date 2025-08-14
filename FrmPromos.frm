VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Begin VB.Form FrmPromos 
   Caption         =   "Promocion Pierna o Pechuga Norkys"
   ClientHeight    =   5715
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   12510
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5715
   ScaleWidth      =   12510
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrrar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   11280
      TabIndex        =   23
      Top             =   5160
      Width           =   1095
   End
   Begin VB.Frame Frame3 
      Caption         =   "Reportar Constancia : "
      Height          =   975
      Left            =   6360
      TabIndex        =   19
      Top             =   600
      Width           =   4695
      Begin VB.TextBox trepo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   1440
         TabIndex        =   21
         Text            =   "0000000"
         Top             =   360
         Width           =   1335
      End
      Begin VB.CommandButton CmdReportar 
         Caption         =   "Reportar"
         Height          =   615
         Left            =   2880
         TabIndex        =   20
         Top             =   240
         Width           =   1575
      End
      Begin VB.Label Label4 
         Caption         =   "Ingrese uno de los Tickets :"
         Height          =   375
         Left            =   120
         TabIndex        =   22
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.ListBox Listat 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2760
      Left            =   0
      TabIndex        =   14
      Top             =   1560
      Width           =   1815
   End
   Begin Crystal.CrystalReport Reportes 
      Left            =   360
      Top             =   5280
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Cancelar"
      Height          =   615
      Left            =   11280
      TabIndex        =   13
      Top             =   3360
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grid 
      Height          =   2775
      Left            =   1920
      TabIndex        =   6
      Top             =   1560
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   4895
      _Version        =   393216
   End
   Begin VB.CommandButton CmdCrear 
      Caption         =   "Crear"
      Height          =   615
      Left            =   11280
      TabIndex        =   5
      Top             =   2520
      Width           =   1095
   End
   Begin VB.Frame Frame2 
      Caption         =   "Nro de Ticket Norkys"
      Height          =   975
      Left            =   0
      TabIndex        =   10
      Top             =   600
      Width           =   1815
      Begin VB.TextBox tNUMERO 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Left            =   120
         TabIndex        =   0
         Text            =   "0000000"
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame Frame1 
      Caption         =   "Folio de Documento SAP"
      Height          =   975
      Left            =   1920
      TabIndex        =   9
      Top             =   600
      Width           =   4335
      Begin VB.TextBox txtNumero 
         Height          =   405
         Left            =   1320
         MaxLength       =   8
         TabIndex        =   3
         Text            =   "000000"
         Top             =   360
         Width           =   975
      End
      Begin VB.TextBox txtSerie 
         Height          =   405
         Left            =   720
         MaxLength       =   4
         TabIndex        =   2
         Text            =   "00"
         Top             =   360
         Width           =   495
      End
      Begin VB.TextBox txtTipo 
         Height          =   405
         Left            =   120
         MaxLength       =   2
         TabIndex        =   1
         Text            =   "00"
         Top             =   360
         Width           =   495
      End
      Begin VB.CommandButton CmdAsignar 
         Caption         =   "Asignar->"
         Height          =   435
         Left            =   2640
         TabIndex        =   4
         Top             =   360
         Width           =   1575
      End
   End
   Begin VB.Label ltsuma 
      Alignment       =   1  'Right Justify
      Caption         =   "0.00"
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
      Left            =   345
      TabIndex        =   16
      Top             =   4560
      Width           =   1350
   End
   Begin VB.Label lct 
      Alignment       =   2  'Center
      Caption         =   "0"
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
      Left            =   1320
      TabIndex        =   18
      Top             =   4920
      Width           =   375
   End
   Begin VB.Label Label2 
      Caption         =   "Count Ticket ="
      Height          =   255
      Index           =   1
      Left            =   120
      TabIndex        =   17
      Top             =   4920
      Width           =   1215
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      Caption         =   "Total S/."
      Height          =   195
      Index           =   0
      Left            =   120
      TabIndex        =   15
      Top             =   4320
      Width           =   1110
   End
   Begin VB.Label lblsede 
      Caption         =   "TRUJILLO"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   12
      Top             =   120
      Width           =   4935
   End
   Begin VB.Label Label3 
      Caption         =   "Cod. Tienda :"
      Height          =   255
      Left            =   240
      TabIndex        =   11
      Top             =   120
      Width           =   1095
   End
   Begin VB.Line Line1 
      BorderWidth     =   3
      X1              =   1920
      X2              =   11160
      Y1              =   5040
      Y2              =   5040
   End
   Begin VB.Label lsuma 
      Alignment       =   1  'Right Justify
      Caption         =   "0.00"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   9480
      TabIndex        =   8
      Top             =   4440
      Width           =   1215
   End
   Begin VB.Label Label1 
      Caption         =   "Total Afecto Promo:"
      Height          =   255
      Left            =   7800
      TabIndex        =   7
      Top             =   4440
      Width           =   1455
   End
End
Attribute VB_Name = "FrmPromos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim LOCAL_MONTO As Currency
Private Sub CmdAsignar_Click()
Dim X2 As rdoResultset
Dim cadef  As String

'pub_cadena = "select  * from dbo.Voucher_Documento where NroVoucher = " & Val(tNUMERO)
'Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'If Not X.EOF Then
'  MsgBox "Nro de Ticket: " & tNUMERO.Text & ", Ya tiene comprobantes asignados", 48
'  Azul tNUMERO, tNUMERO
'  grid.Rows = 1
'  Exit Sub
'End If

cadef = "%" & Trim(txtTipo.Text) & "-%" & Format(txtSerie.Text, "000") & "-%" & Format(txtNumero.Text, "0000000") & ""

pub_cadena = "select  * from B1H_CSPS.Voucher_Documento where REF LIKE '" & cadef & "'  "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
  MsgBox "Nro de Comprobante Existe , ya tiene Ticket Asignado: : " & X!NroVoucher
  Azul txtTipo, txtTipo
  Exit Sub
End If

'select  * from OCRD WHERE QryGroup4 = 'Y'

If Listat.ListCount <= 0 Then
    MsgBox "Debe Ingresar por lo menos un Nro de Ticket en la lista.", 48
    Exit Sub
End If
'pub_cadena = "SELECT  * FROM  Voucher_Promocion WHERE NroVoucher = " & Val(tNUMERO.Text) & ""
'Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'If X.EOF Then
'        MsgBox "Nro de TickeK NO encontrado"
'        Exit Sub
'End If


cadef = "%" & Trim(txtTipo.Text) & "-%" & Format(txtSerie.Text, "000") & "-%" & Format(txtNumero.Text, "0000000") & ""

pub_cadena = "SELECT t0.DocDate , t0.DocEntry, t0.CardCode, t0.CardName, t0.NumAtCard , SUM(ROUND(t1.LineTotal * 1.18,2)) as monto " & _
  " FROM OINV t0   INNER JOIN INV1 t1 ON t1.DocEntry = t0.DocEntry " & _
 " INNER JOIN OITM t2 ON t2.ItemCode = t1.ItemCode AND t2.QryGroup4 = 'Y' " & _
"WHERE t0.NumAtCard LIKE '" & cadef & "' " & _
"AND t0.U_SYP_STATUS = 'V' AND t0.DocType = 'I' and left(t0.U_SYP_SEDE,2) = '" & Loc_codcia_asoc & "' " & _
"AND t0.DocDate > '14/07/2016' GROUP BY t0.DocDate , t0.DocEntry, t0.CardCode, t0.CardName, t0.NumAtCard "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  MsgBox "Nro de Comprobante NO EXISTE." & Chr(13) & "o no Contiene Productos en la promocion o esta fuera del periodo de promoción o de otra tienda", 48, Pub_Titulo
  Azul txtTipo, txtTipo
  Exit Sub
End If
If Format(LK_FECHA_DIA - X!DOCDATE, "0") > 30 Then
  MsgBox "Comprobante de Pago tiene mas de 30 dias ", 48
  Azul txtTipo, txtTipo
End If

pub_cadena = " select  cardcode   from OCRD WHERE QryGroup4 = 'Y'  and cardcode  = '" & Trim(X!cardcode) & "' "
Set X2 = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X2.EOF Then
Else
    MsgBox "SOCIO DE NEGOCIO ES CLIENTE VARIOS, NO Procede."
    Exit Sub
End If


For f = 1 To grid.Rows - 1
 If Trim(grid.TextMatrix(f, 11)) <> Trim(X!cardcode) Then
    MsgBox "NO Procede, el Comprobante tiene distinto Socio de Negocio, Verificar"
    Exit Sub
 End If
Next f
For f = 1 To grid.Rows - 1
 If Trim(grid.TextMatrix(f, 1)) = Trim(X!numatcard) Then
    MsgBox "NO Procede, Nro. de Comprobante,Ya se encuentra en la lista "
    Azul txtTipo, txtTipo
    Exit Sub
 End If
Next f

'grid.TextMatrix(0, 0) = "Fecha"
'grid.TextMatrix(0, 1) = "DOC"
'grid.TextMatrix(0, 2) = "Cliente"
'grid.TextMatrix(0, 3) = "Monto"

'grid.TextMatrix(0, 10) = "docentry"
'grid.TextMatrix(0, 11) = "codiclie"
'grid.TextMatrix(0, 12) = "NroTickt"

grid.Rows = grid.Rows + 1
grid.RowHeight(grid.Rows - 1) = 320
grid.TextMatrix(grid.Rows - 1, 0) = Format(X!DOCDATE, "dd/mm/yyyy")
grid.TextMatrix(grid.Rows - 1, 1) = Trim(X!numatcard)
grid.TextMatrix(grid.Rows - 1, 2) = Trim(X!cardcode) & " - " & Trim(X!CardName)
grid.TextMatrix(grid.Rows - 1, 3) = Format(X!monto, "#,##0.00")

grid.TextMatrix(grid.Rows - 1, 9) = X!DOCDATE
grid.TextMatrix(grid.Rows - 1, 10) = X!docentry
grid.TextMatrix(grid.Rows - 1, 11) = X!cardcode
grid.TextMatrix(grid.Rows - 1, 12) = X!numatcard

calcula

txtSerie.Text = ""
txtNumero.Text = ""
Azul txtTipo, txtTipo

 '12-001-0001328
'CmbLista.AddItem "ok"
            
End Sub

Private Sub CmdCrear_Click()

If grid.Rows = 1 Then
  MsgBox "Ingrese información", 48
  Azul tNUMERO, tNUMERO
  Exit Sub
End If



If Val(Format(lsuma.Caption, "0.00")) >= Val(Format(ltsuma.Caption, "0.00")) Then
Else
    MsgBox "MONTO NO ALCANZADO" & Chr(13) & "El Monto de los Comprobantes debe ser mayor quee S/. : " & Format(ltsuma.Caption, "##,##0.00"), 48
    Exit Sub
End If

wti = Int(Val(Format(lsuma.Caption, "0.00")) / LOCAL_MONTO)
If Val(wti) <> Val(Listat.ListCount) Then
  MsgBox "CANTIDAD DE TICKET NO CUADRA CON MONTOS DE COMPROBANTES" & Chr(13) & "Debe haber la cantidad de Ticket : " & wti, 48
  Exit Sub
End If


wRes = MsgBox("Confirmar el Registro.?", vbQuestion + vbYesNo + vbDefaultButton2, "Registro de Ticket de Promocion")
If wRes = vbYes Then
Else
  Exit Sub
End If




Dim f As Integer

Dim CADETIK As String
CADETIK = ""
For f = 0 To Listat.ListCount - 1
   CADETIK = CADETIK + Trim(Left(Listat.List(f), 10)) + "-"
Next f
CADETIK = Left(CADETIK, Len(CADETIK) - 1)

pub_cadena = "select  * from B1H_CSPS.Voucher_Documento where NroVoucher = 0 "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    
For f = 1 To grid.Rows - 1
    X.AddNew
    X!Fecha = LK_FECHA_DIA
    X!NroVoucher = Val(Left(Listat.List(0), 10))
    X!docentry = Val(grid.TextMatrix(f, 10))
    X!CodigoCliente = Trim(grid.TextMatrix(f, 11))
    X!NOMCLI = Trim(grid.TextMatrix(f, 2))
    X!REF = (grid.TextMatrix(f, 12))
    X!fecdoc = (grid.TextMatrix(f, 9))
    X!Total = Val(Format(grid.TextMatrix(f, 3), "0.00"))
    X!TIKRELA = Trim(CADETIK)
    X!CANTITK = Val(lct.Caption)
    X.Update
Next f


MsgBox "Comprobante Registrado.", 48
txtTipo.Text = ""
txtSerie.Text = ""
txtNumero.Text = ""
grid.Rows = 1
calcula
Azul tNUMERO, tNUMERO
trepo.Text = Trim(Left(Listat.List(0), 10))
CmdReportar_Click

End Sub

Private Sub CmdReportar_Click()
If Val(trepo.Text) = 0 Then Exit Sub
Reportes.Connect = PUB_ODBC
Reportes.Destination = crptToWindow  '= crptToPrinter
Reportes.WindowLeft = 2
Reportes.WindowTop = 70
Reportes.WindowWidth = 635
Reportes.WindowHeight = 390
'Reportes.Formulas(1) = ""
'Reportes.Formulas(1) = "SON_EFECTIVO=  'SON: "
Reportes.WindowTitle = "CONTSNCIA DE TICKIT PROMOCION NORKYS"
Reportes.ReportFileName = "\\192.168.1.6\SAP - Aplica\FotoProducto\promo.RPT"
pub_cadena = "{Voucher_Documento.TIKRELA} LIKE '*" & Val(trepo.Text) & "*' "
Reportes.SelectionFormula = pub_cadena
Reportes.WindowTitle = Reportes.WindowTitle & " Archivo: " & Trim(Reportes.ReportFileName)
On Error GoTo accion
Reportes.Action = 1
On Error GoTo 0

Exit Sub
accion:
 MsgBox Err.Description, 48, Pub_Titulo
 MsgBox "Reintente Nuevamente ..", 48, Pub_Titulo

End Sub

Private Sub Command1_Click()
tNUMERO.Text = ""
txtTipo.Text = ""
txtSerie.Text = ""
txtNumero.Text = ""
grid.Rows = 1
calcula
Azul tNUMERO, tNUMERO

End Sub

Private Sub Command2_Click()
Unload Me
End Sub

Private Sub Form_Load()
'Aplicar_skin Me

CenterMe Me
Cabe
Azul tNUMERO, tNUMERO

LOCAL_MONTO = 3000
'CmdReportar.Enabled = False
lblsede.Caption = Loc_codcia_asoc

pub_cadena = "select  * from ABRA_SEDES where Code = '" & Loc_codcia_asoc & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  MsgBox "Sede Incorrecta , Cerrar Aplicacion !!!! informar", 48
  End
End If
lblsede.Caption = Loc_codcia_asoc & " [ " & Trim(X!Name) & " ]"


End Sub

Private Sub Cabe()
grid.Cols = 13

grid.ColWidth(0) = 1200
grid.ColWidth(1) = 1800
grid.ColWidth(2) = 4500
grid.ColWidth(3) = 1000
grid.ColWidth(4) = 0
grid.ColWidth(5) = 0
grid.ColWidth(6) = 0
grid.ColWidth(7) = 0
grid.ColWidth(8) = 0
grid.ColWidth(9) = 0
grid.ColWidth(10) = 0
grid.ColWidth(11) = 0
grid.ColWidth(12) = 0

grid.TextMatrix(0, 0) = "Fecha"
grid.TextMatrix(0, 1) = "DOC"
grid.TextMatrix(0, 2) = "Cliente"
grid.TextMatrix(0, 3) = "Monto"

grid.TextMatrix(0, 10) = "docentry"
grid.TextMatrix(0, 11) = "codiclie"
grid.TextMatrix(0, 12) = "NroTickt"


grid.Rows = 1

End Sub

Private Sub grid_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 46 Then

If grid.Rows <= 1 Then
   calcula
ElseIf grid.Rows = 2 Then
  grid.Rows = 1
   calcula
Else
   grid.RemoveItem (grid.Row)
   grid.Refresh
   calcula
   Exit Sub
 End If
End If

End Sub

Private Sub calcula()
Dim f As Integer
Dim wsum  As Currency

For f = 1 To grid.Rows - 1
   wsum = wsum + Val(Format(grid.TextMatrix(f, 3), "0.00"))
Next f

lsuma.Caption = Format(wsum, "#,##0.00")

End Sub
Private Sub calculaLista()
Dim f As Integer
Dim wsum  As Currency
Dim wct As Currency
wsum = 0
wct = 0
For f = 0 To Listat.ListCount - 1
   wsum = wsum + LOCAL_MONTO
   wct = wct + 1
Next f
lct.Caption = Format(wct, "0")
ltsuma.Caption = Format(wsum, "#,##0.00")

End Sub

Private Sub Listat_KeyUp(KeyCode As Integer, Shift As Integer)

If KeyCode = 46 And Listat.ListIndex <> -1 Then
  Listat.RemoveItem Listat.ListIndex
  calculaLista
End If

End Sub

Private Sub tNUMERO_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
pub_cadena = "select  * from B1H_CSPS.Voucher_Promocion where NroVoucher = " & Val(tNUMERO)
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
    MsgBox "Nro de Ticky No Existe", 48
'    CmdReportar.Enabled = False
    Azul tNUMERO, tNUMERO
    Exit Sub
End If
If Trim(Loc_codcia_asoc) <> Trim(X!sede) Then
  MsgBox "Nro de Ticket, NO ES DE OTRA  Tienda. Verificar", 48
'  CmdReportar.Enabled = True
  Exit Sub
End If

If Trim(X!estado) = "A" Then
       MsgBox "Tickek Asignado, Verificar , No procede"
       Exit Sub
End If

pub_cadena = "select  * from B1H_CSPS.Voucher_Documento where TIKRELA LIKE '%" & Val(tNUMERO) & "%'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
  MsgBox "Nro de Ticket: " & tNUMERO.Text & ", Ya tiene comprobantes asignados", 48
  Azul tNUMERO, tNUMERO
  grid.Rows = 1
  Exit Sub
End If

For f = 0 To Listat.ListCount - 1
   If Trim(Left(Listat.List(f), 10)) = Trim(tNUMERO.Text) Then
       MsgBox "Nro de Ticket,Existe en la lista.. Verificar", 48
       Azul tNUMERO, tNUMERO
   Exit Sub
   End If
Next f
Listat.AddItem tNUMERO.Text & String(80, " ") & Loc_codcia_asoc
calculaLista
tNUMERO.Text = ""
tNUMERO.SetFocus
End Sub

Private Sub tNUMERO_LostFocus()
'CmdReportar.Enabled = False
pub_cadena = "select  * from B1H_CSPS.Voucher_Documento where NroVoucher = " & Val(tNUMERO)
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
  MsgBox "Nro de Ticket, Ya tiene comprobantes asignados", 48
 ' CmdReportar.Enabled = True
  grid.Rows = 1
End If


End Sub

Private Sub txtNumero_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then CmdAsignar.SetFocus
End Sub

Private Sub txtSerie_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Azul txtNumero, txtNumero
End Sub

Private Sub txtTipo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Azul txtSerie, txtSerie
End Sub
