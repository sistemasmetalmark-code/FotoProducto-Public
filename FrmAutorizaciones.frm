VERSION 5.00
Object = "{3B7C8863-D78F-101B-B9B5-04021C009402}#1.2#0"; "RICHTX32.OCX"
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form FrmAutorizaciones 
   Caption         =   "Generar Autorización"
   ClientHeight    =   7710
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   5775
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7710
   ScaleWidth      =   5775
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
      Height          =   240
      Left            =   75
      OleObjectBlob   =   "FrmAutorizaciones.frx":0000
      TabIndex        =   22
      Top             =   900
      Width           =   1815
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
      Height          =   210
      Left            =   90
      OleObjectBlob   =   "FrmAutorizaciones.frx":0088
      TabIndex        =   21
      Top             =   525
      Width           =   675
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
      Height          =   225
      Left            =   75
      OleObjectBlob   =   "FrmAutorizaciones.frx":00F2
      TabIndex        =   20
      Top             =   135
      Width           =   750
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   5595
      OleObjectBlob   =   "FrmAutorizaciones.frx":0160
      Top             =   7155
   End
   Begin VB.ListBox lstvista 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2940
      Left            =   4680
      TabIndex        =   9
      Top             =   1560
      Visible         =   0   'False
      Width           =   5535
   End
   Begin VB.CommandButton Cmb 
      Caption         =   "Visualizar Estados de Autorización."
      Height          =   420
      Left            =   2685
      TabIndex        =   8
      Top             =   975
      Width           =   2910
   End
   Begin VB.ComboBox cmbSede 
      Appearance      =   0  'Flat
      Height          =   315
      Left            =   885
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   495
      Width           =   2415
   End
   Begin VB.ComboBox cmbEmpresa 
      Height          =   315
      ItemData        =   "FrmAutorizaciones.frx":0394
      Left            =   885
      List            =   "FrmAutorizaciones.frx":03A1
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   90
      Width           =   4095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Datos de Clientes:"
      Height          =   6015
      Left            =   90
      TabIndex        =   7
      Top             =   1530
      Width           =   5490
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   255
         Left            =   600
         OleObjectBlob   =   "FrmAutorizaciones.frx":03E3
         TabIndex        =   25
         Top             =   5640
         Width           =   1545
      End
      Begin VB.CommandButton cmdCerrar 
         Caption         =   "Cerrar"
         Height          =   600
         Left            =   4440
         TabIndex        =   24
         Top             =   5280
         Width           =   870
      End
      Begin ACTIVESKINLibCtl.SkinLabel lblNroAuto 
         Height          =   255
         Left            =   2160
         OleObjectBlob   =   "FrmAutorizaciones.frx":046B
         TabIndex        =   23
         Top             =   5640
         Width           =   1230
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   240
         Left            =   255
         OleObjectBlob   =   "FrmAutorizaciones.frx":04D5
         TabIndex        =   19
         Top             =   2940
         Width           =   885
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   270
         Left            =   255
         OleObjectBlob   =   "FrmAutorizaciones.frx":0549
         TabIndex        =   18
         Top             =   2550
         Width           =   750
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   285
         OleObjectBlob   =   "FrmAutorizaciones.frx":05B7
         TabIndex        =   17
         Top             =   2160
         Width           =   1530
      End
      Begin ACTIVESKINLibCtl.SkinLabel lblDA_condicion 
         Height          =   225
         Left            =   1875
         OleObjectBlob   =   "FrmAutorizaciones.frx":0633
         TabIndex        =   16
         Top             =   1530
         Width           =   2490
      End
      Begin ACTIVESKINLibCtl.SkinLabel lblDA_limite 
         Height          =   180
         Left            =   1845
         OleObjectBlob   =   "FrmAutorizaciones.frx":0697
         TabIndex        =   15
         Top             =   1245
         Width           =   1185
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   240
         Left            =   705
         OleObjectBlob   =   "FrmAutorizaciones.frx":06FD
         TabIndex        =   14
         Top             =   1545
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   225
         Left            =   720
         OleObjectBlob   =   "FrmAutorizaciones.frx":0771
         TabIndex        =   13
         Top             =   1230
         Width           =   840
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Left            =   405
         OleObjectBlob   =   "FrmAutorizaciones.frx":07DF
         TabIndex        =   12
         Top             =   930
         Width           =   1200
      End
      Begin ACTIVESKINLibCtl.SkinLabel LblNombre 
         Height          =   360
         Left            =   390
         OleObjectBlob   =   "FrmAutorizaciones.frx":0857
         TabIndex        =   11
         Top             =   585
         Width           =   4455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   285
         Left            =   345
         OleObjectBlob   =   "FrmAutorizaciones.frx":08BB
         TabIndex        =   10
         Top             =   255
         Width           =   1275
      End
      Begin VB.CommandButton CmdGrabar 
         Caption         =   "Enviar Autorizacion"
         Height          =   375
         Left            =   840
         TabIndex        =   6
         Top             =   5160
         Width           =   3015
      End
      Begin VB.ComboBox cmbCondicion 
         Height          =   315
         Left            =   1200
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   5
         Top             =   2880
         Width           =   2535
      End
      Begin VB.TextBox txtLimite 
         Height          =   285
         Left            =   1200
         TabIndex        =   4
         Text            =   "0.00"
         Top             =   2520
         Width           =   1575
      End
      Begin VB.TextBox txtCodigo 
         Height          =   285
         Left            =   1680
         TabIndex        =   3
         Top             =   240
         Width           =   2295
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   240
         Left            =   240
         OleObjectBlob   =   "FrmAutorizaciones.frx":0937
         TabIndex        =   26
         Top             =   1800
         Width           =   1575
      End
      Begin ACTIVESKINLibCtl.SkinLabel lblDA_saldo 
         Height          =   225
         Left            =   1680
         OleObjectBlob   =   "FrmAutorizaciones.frx":09B7
         TabIndex        =   27
         Top             =   1800
         Width           =   1290
      End
      Begin RichTextLib.RichTextBox txtglosa 
         Height          =   1815
         Left            =   120
         TabIndex        =   28
         Top             =   3240
         Width           =   5175
         _ExtentX        =   9128
         _ExtentY        =   3201
         _Version        =   393217
         ScrollBars      =   2
         TextRTF         =   $"FrmAutorizaciones.frx":0A1D
      End
   End
   Begin VB.ComboBox cmbTipo 
      Height          =   315
      ItemData        =   "FrmAutorizaciones.frx":0A9F
      Left            =   75
      List            =   "FrmAutorizaciones.frx":0AA9
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   1140
      Width           =   2415
   End
End
Attribute VB_Name = "FrmAutorizaciones"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Combo3_Change()

End Sub

Private Sub Combo3_Click()

End Sub

Private Sub Cmb_Click()
Dim mivalor  As String
Dim sk_addauto As rdoResultset
Dim WFECHA  As Date
pub_cadena = "SELECT TOP 1 RateDate FROM ORTT ORDER BY RateDate DESC"
Set sk_addauto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If sk_addauto.EOF Then
    WFECHA = Now
Else
    WFECHA = Format(sk_addauto!RateDate, "dd/mm/yyyy")
End If
mivalor = InputBox("Fecha :", "Mostrar Autorizaiones por Fecha", Format(WFECHA, "dd/mm/yyyy"))
If mivalor = "" Then Exit Sub

If Not IsDate(mivalor) Then
   MsgBox "Fecha incorrecta", 48, Pub_titulo
   Exit Sub
End If
WFECHA = mivalor
pub_cadena = "select * from ABRA_LogAutorizacion where LOG_FECHA = '" & Format(WFECHA, "dd/mm/yyyy") & "'"
Set sk_addauto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
lstvista.Clear
Do Until sk_addauto.EOF
   'MsgBox "Nro:" & sk_addauto!LOG_NRO_AUTO & " Estado: " & sk_addauto!LOG_ESTADO
   lstvista.AddItem sk_addauto!LOG_ESTADO & " - NRO.: " & Format(sk_addauto!LOG_NRO_AUTO, "0000") & "  - Cod. Socio: " & sk_addauto!LOG_IDSOCIONEGOCIO & " - Det: " & sk_addauto!LOG_detalle
sk_addauto.MoveNext
Loop
lstvista.Visible = True
lstvista.SetFocus
End Sub

Private Sub cmbEmpresa_Click()
cmbSede.Clear
If Left(cmbEmpresa.Text, 3) = "E01" Then
    cmbSede.AddItem "1   Trujillo"
    cmbSede.AddItem "2   Piura"
    cmbSede.AddItem "3   Chiclayo"
    cmbSede.AddItem "4   Cajamarca"
    cmbSede.AddItem "5   Chimbote"
    cmbSede.AddItem "6   Arequipa"
    cmbSede.AddItem "7   Huancayo"
    cmbSede.AddItem "8   Lima"
    cmbSede.AddItem "99  Oficina Larco"
    cmbSede.AddItem "90  Parque Trujillo"
End If
If Left(cmbEmpresa.Text, 3) = "E02" Then
    cmbSede.AddItem "1   Trujillo"
    cmbSede.AddItem "2   Piura"
End If
If Left(cmbEmpresa.Text, 3) = "E03" Then
    cmbSede.AddItem "1   Trujillo"
End If

End Sub

Private Sub Command1_Click()

End Sub

Private Sub cmdCerrar_Click()
Unload Me
End
End Sub

Private Sub cmdgrabar_Click()
Dim WS_GLOSA As String
Dim WFECHA As Date
Dim sk_addauto As rdoResultset
Dim sk_USER As rdoResultset
'********************** Consistenas ******************************

If Trim(cmbEmpresa.Text) = "" Then
 MsgBox "Definir Empresa.", 48, Pub_titulo
 Exit Sub
End If
If Trim(cmbSede.Text) = "" Then
   MsgBox "Definir Sede.", 48, Pub_titulo
   Exit Sub
End If
If Trim(cmbTipo.Text) = "" Then
   MsgBox "Definir tipo de Autorizacion.", 48, Pub_titulo
   Exit Sub
End If
If Trim(txtCodigo.Text) = "" Then
   MsgBox "Ingresar Codigo de Cliente.", 48, Pub_titulo
   Exit Sub
End If
If Val(txtLimite.Text) = 0 Then
    pub_mensaje = "Usted a Ingresado Valor 0.00, Se quitara el Limite de Credito al Cliente  ¿Desea Continuar... ?"
    Pub_Respuesta = MsgBox(pub_mensaje, vbYesNo + vbDefaultButton2, "")
    If Pub_Respuesta = vbNo Then
       Exit Sub
    End If
End If


If Trim(cmbCondicion.Text) = "" Then
    MsgBox "Definir Condición.", 48, Pub_titulo
   Exit Sub
End If
WS_GLOSA = ""
'xTextoLinea = "Empresa: " & Trim(Left(cmbEmpresa.Text, 30))
'WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "" & Trim(Left(cmbSede.Text, 20))
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = Trim(Left(cmbTipo.Text, 30))
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "Cliente: " & Trim(txtCodigo.Text) & " - " & Trim(LblNombre.Caption)
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "Datos:"
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "L.Credito: " & Trim(lblDA_limite.Caption)
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "Cond: " & Trim(lblDA_condicion.Caption)
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "Saldo Cta: " & Trim(lblDA_saldo.Caption)
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "Actualizar por "
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "L.Credito: " & Trim(txtLimite.Text)
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
xTextoLinea = "Cond: " & Trim(Left(cmbCondicion.Text, 15))
WS_GLOSA = WS_GLOSA + xTextoLinea & Chr(13)
txtglosa.Text = WS_GLOSA

pub_mensaje = "Enviar Autorizacion,  ¿Desea Continuar... ?"
Pub_Respuesta = MsgBox(pub_mensaje, vbYesNo + vbDefaultButton2, "")
If Pub_Respuesta = vbNo Then
   Exit Sub
End If

'****************************************************

pub_cadena = "SELECT TOP 1 RateDate FROM ORTT ORDER BY RateDate DESC"
Set sk_addauto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If sk_addauto.EOF Then
    WFECHA = Now
Else
    WFECHA = Format(sk_addauto!RateDate, "dd/mm/yyyy")
End If

pub_cadena = "select * from ABRA_LogAutorizacion"
Set sk_addauto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
sk_addauto.AddNew
sk_addauto!LOG_CODCIA = Left(cmbEmpresa.Text, 3)
'sk_addauto!LOG_NRO_AUTO = 0
sk_addauto!LOG_FECHA = WFECHA
sk_addauto!LOG_TIPO = Val(Left(cmbTipo.Text, 1))
sk_addauto!LOG_detalle = WS_GLOSA
sk_addauto!LOG_ESTADO = "A"
sk_addauto!LOG_CONFIRMA1 = 0
sk_addauto!LOG_USER1 = ""
sk_addauto!LOG_CONFIRMA2 = 0
sk_addauto!LOG_USER2 = ""
sk_addauto!LOG_CONFIRMA3 = 0
sk_addauto!LOG_USER3 = ""
sk_addauto!LOG_CONFIRMA4 = 0
sk_addauto!LOG_USER4 = ""
pub_cadena = "SELECT * FROM ABRA_USEROSB WHERE GrupoAut = " & Val(Right(cmbTipo.Text, 5))
Set sk_USER = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
WCONT = 0
Do Until sk_USER.EOF
  WCONT = WCONT + 1
  If Trim(sk_addauto!LOG_USER1) = "" Then
         sk_addauto!LOG_USER1 = Trim(sk_USER!UserOSB)
         GoTo pasau
  End If
  If Trim(sk_addauto!LOG_USER2) = "" Then
         sk_addauto!LOG_USER2 = Trim(sk_USER!UserOSB)
         GoTo pasau
  End If
  If Trim(sk_addauto!LOG_USER3) = "" Then
         sk_addauto!LOG_USER3 = Trim(sk_USER!UserOSB)
         GoTo pasau
  End If
  If Trim(sk_addauto!LOG_USER4) = "" Then
         sk_addauto!LOG_USER4 = Trim(sk_USER!UserOSB)
         GoTo pasau
  End If
pasau:
sk_USER.MoveNext
Loop
sk_addauto!LOG_NRO_CONF = WCONT
sk_addauto!LOG_NEW_LIMCRE = Val(txtLimite.Text)
sk_addauto!LOG_NEW_CONDI = Val(Right(cmbCondicion.Text, 8))
sk_addauto!LOG_NEW_FVCTO = WFECHA
sk_addauto!LOG_IDSOCIONEGOCIO = Trim(txtCodigo.Text)
sk_addauto!LOG_NRO_DOC_OFICIAL = ""
sk_addauto!LOG_USERREG = LK_CODUSU

sk_addauto.Update

pub_cadena = "select top 1 LOG_NRO_AUTO from ABRA_LogAutorizacion  order by LOG_NRO_AUTO desc"
Set sk_addauto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
lblNroAuto.Caption = Format(sk_addauto!LOG_NRO_AUTO, "000000")

cmbCondicion.ListIndex = -1
txtLimite.Text = 0
cmbTipo.ListIndex = -1
txtCodigo.Text = ""
lblDA_limite.Caption = ""
lblDA_condicion.Caption = ""
LblNombre.Caption = ""
txtglosa.Text = ""

End Sub

Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
CONEXION_GEN
Dim sk_condi As rdoResultset
pub_cadena = "select GroupNum,PymntGroup from OCTG"
Set sk_condi = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
cmbCondicion.Clear
Do Until sk_condi.EOF
  cmbCondicion.AddItem sk_condi!PymntGroup & String(50, " ") & sk_condi!GroupNum
sk_condi.MoveNext
Loop
cmbEmpresa.ListIndex = 0

End Sub

Private Sub LblNombre_Click()

End Sub

Private Sub lstvista_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then lstvista.Visible = False

End Sub

Private Sub lstvista_LostFocus()
lstvista.Visible = False

End Sub

Private Sub txtCodigo_LostFocus()
Dim sk_cliente As rdoResultset
pub_cadena = "SELECT CardCode,CardName,OCTG.GroupNum,PymntGroup,CreditLine, balance as saldocta FROM OCRD INNER JOIN  OCTG ON OCRD.GroupNum = OCTG.GroupNum WHERE CardType='C' and CardCode = '" & Trim(txtCodigo.Text) & "'"
Set sk_cliente = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
If sk_cliente.EOF Then
    MsgBox "Codgo de Cliente No Existe, Vefificar"
    txtCodigo.Text = ""
    lblDA_limite.Caption = ""
    lblDA_condicion.Caption = ""
    LblNombre.Caption = ""
    Exit Sub
End If
lblDA_limite.Caption = Format(sk_cliente!CreditLine, "##,##0.00")
lblDA_condicion.Caption = Trim(sk_cliente!PymntGroup)
txtLimite.Text = Format(sk_cliente!CreditLine, "0.00")
lblDA_saldo.Caption = Format(sk_cliente!saldocta, "0.00")
LblNombre.Caption = Trim(sk_cliente!CardName)
End Sub
