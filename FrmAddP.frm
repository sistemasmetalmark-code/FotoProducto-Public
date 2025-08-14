VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form FrmAddP 
   Caption         =   "Actualizacion de Cuotas Mensuales"
   ClientHeight    =   2760
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   8310
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2760
   ScaleWidth      =   8310
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtV8 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   6840
      TabIndex        =   20
      Text            =   "0"
      Top             =   1560
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   0
      Left            =   120
      OleObjectBlob   =   "FrmAddP.frx":0000
      TabIndex        =   11
      Top             =   120
      Width           =   855
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrar"
      Height          =   495
      Left            =   5640
      TabIndex        =   10
      Top             =   2160
      Width           =   1320
   End
   Begin VB.CommandButton CmdActualizar 
      Caption         =   "Adicionar / Actualizar"
      Height          =   495
      Left            =   840
      TabIndex        =   9
      Top             =   2160
      Width           =   3615
   End
   Begin VB.TextBox txtV7 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7200
      TabIndex        =   8
      Text            =   "0"
      Top             =   3120
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.TextBox txtV6 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3600
      TabIndex        =   7
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtV5 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   4680
      TabIndex        =   6
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtV4 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5760
      TabIndex        =   5
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtV3 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   4
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtV2 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1320
      TabIndex        =   3
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.TextBox txtV1 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   2520
      TabIndex        =   2
      Text            =   "0"
      Top             =   1560
      Width           =   975
   End
   Begin VB.ComboBox CmbPeriodo 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   120
      Width           =   1695
   End
   Begin VB.ComboBox CmbTienda 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   960
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   600
      Width           =   2535
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   7320
      OleObjectBlob   =   "FrmAddP.frx":006E
      Top             =   240
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   1
      Left            =   120
      OleObjectBlob   =   "FrmAddP.frx":02A2
      TabIndex        =   12
      Top             =   600
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   2
      Left            =   2520
      OleObjectBlob   =   "FrmAddP.frx":030A
      TabIndex        =   13
      Top             =   1200
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   3
      Left            =   1320
      OleObjectBlob   =   "FrmAddP.frx":0380
      TabIndex        =   14
      Top             =   1200
      Width           =   1095
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   4
      Left            =   240
      OleObjectBlob   =   "FrmAddP.frx":03F6
      TabIndex        =   15
      Top             =   1200
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   5
      Left            =   5880
      OleObjectBlob   =   "FrmAddP.frx":0466
      TabIndex        =   16
      Top             =   1200
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   6
      Left            =   4680
      OleObjectBlob   =   "FrmAddP.frx":04DC
      TabIndex        =   17
      Top             =   1200
      Width           =   1095
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   7
      Left            =   3600
      OleObjectBlob   =   "FrmAddP.frx":0554
      TabIndex        =   18
      Top             =   1200
      Width           =   1095
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   8
      Left            =   5880
      OleObjectBlob   =   "FrmAddP.frx":05CC
      TabIndex        =   19
      Top             =   2160
      Visible         =   0   'False
      Width           =   855
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   9
      Left            =   6960
      OleObjectBlob   =   "FrmAddP.frx":0640
      TabIndex        =   21
      Top             =   1200
      Width           =   960
   End
End
Attribute VB_Name = "FrmAddP"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()

End Sub

Private Sub CmbPeriodo_Click()
Dim sk_condi As rdoResultset
pub_cadena = "select  * from SAP_OWN_ADDONS.ABRA_VTA_TN_PER_ANTERIOR where Periodo = '" & Trim(CmbPeriodo.Text) & "' and Sede = '" & Trim(CmbTienda.Text) & "'"
Set sk_condi = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not sk_condi.EOF Then
    txtV1.Text = Format(sk_condi(3), "0.00")  '!327_Perfiles1 = 0
    txtV2.Text = Format(sk_condi(4), "0.00") '!328_Planchas1
    txtV3.Text = Format(sk_condi(5), "0.00") ' 329_Tubos1
    txtV4.Text = Format(sk_condi(7), "0.00")  '331_ballet_Acce1
    txtV5.Text = Format(sk_condi(10), "0.00") '340_Soldadura1
    txtV6.Text = Format(sk_condi(6), "0.00")  '330_Fierro1
    txtV7.Text = Format(sk_condi(12), "0.00") 'ImpSoles
Else
    txtV1.Text = 0
    txtV2.Text = 0
    txtV3.Text = 0
    txtV4.Text = 0
    txtV5.Text = 0
    txtV6.Text = 0
    txtV7.Text = 0
End If

End Sub

Private Sub CmbPeriodo_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  CmbTienda.SetFocus
End If
End Sub

Private Sub CmbTienda_Click()
Dim sk_condi As rdoResultset
pub_cadena = "select  * from ABRA_VTA_TN_PER_ANTERIOR where Periodo = '" & Trim(CmbPeriodo.Text) & "' and Sede = '" & Trim(CmbTienda.Text) & "'"
Set sk_condi = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not sk_condi.EOF Then
    txtV1.Text = Format(sk_condi(3), "0.00")  '!327_Perfiles1 = 0
    txtV2.Text = Format(sk_condi(4), "0.00") '!328_Planchas1
    txtV3.Text = Format(sk_condi(5), "0.00") ' 329_Tubos1
    txtV4.Text = Format(sk_condi(7), "0.00")  '331_ballet_Acce1
    txtV5.Text = Format(sk_condi(10), "0.00") 'cobertura
    txtV6.Text = Format(sk_condi(6), "0.00")  '330_Fierro1
    txtV7.Text = Format(sk_condi(12), "0.00") 'ImpSoles
    txtV8.Text = Format(sk_condi(11), "0.00") 'Otros1

Else
    txtV1.Text = 0
    txtV2.Text = 0
    txtV3.Text = 0
    txtV4.Text = 0
    txtV5.Text = 0
    txtV6.Text = 0
    txtV7.Text = 0
    txtV8.Text = 0
End If
End Sub

Private Sub CmbTienda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  Azul txtV1, txtV1
End If
End Sub

Private Sub CmdActualizar_Click()
If Trim(CmbPeriodo.Text) = "" Then
  MsgBox "Indicar Periodo!", 48
  Exit Sub
End If
If Trim(CmbTienda.Text) = "" Then
  MsgBox "Indicar Sede!", 48
  Exit Sub
End If

pub_cadena = "select  * from ABRA_VTA_TN_PER_ANTERIOR where Periodo = '" & Trim(CmbPeriodo.Text) & "' and Sede = '" & Trim(CmbTienda.Text) & "'"
Set sk_condi = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If sk_condi.EOF Then
sk_condi.AddNew
sk_condi(0) = CmbPeriodo.Text ' periodo
sk_condi(1) = CmbTienda.Text    ' sede
sk_condi(2) = "01/01/" & Left(CmbPeriodo.Text, 4) ' fecha
Else
sk_condi.Edit
End If
sk_condi(3) = Val(txtV1.Text)  '!327_Perfiles1 = 0 -- perfiles
sk_condi(4) = Val(txtV2.Text) '!328_Planchas1  -- planchas
sk_condi(5) = Val(txtV3.Text) ' 329_Tubos1   --- tubos
sk_condi(7) = Val(txtV4.Text) '331_ballet_Acce1  -- balletas
sk_condi(10) = Val(txtV5.Text) '340_Soldadura1  --- cobertura
sk_condi(6) = Val(txtV6.Text) '330_Fierro1   --- fierro corr
sk_condi(12) = Val(txtV7.Text) 'ImpSoles
sk_condi(8) = 0 '332_Alambre_Clavo1   --- Adoquin
sk_condi(9) = 0 '334_Cemento1   ----- concreto
sk_condi(11) = Val(txtV8.Text)  'Otros1  -- otros
sk_condi.Update
CmbTienda.SetFocus
End Sub

Private Sub Command2_Click()
'End
Unload Me
End Sub

Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
''CONEXION_GEN
Dim sk_condi As rdoResultset

pub_cadena = "select * from SAP_OWN_ADDONS.ABRA_VTA_TN_PER_ANTERIOR"
Set sk_condi = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbTienda.AddItem "01-Trujillo"
CmbTienda.AddItem "02-Piura"
CmbTienda.AddItem "03-Chiclayo"
CmbTienda.AddItem "04-Cajamarca"
CmbTienda.AddItem "05-Arq Express"
CmbTienda.AddItem "06-Arequipa"
CmbTienda.AddItem "07-Huancayo"
CmbTienda.AddItem "09-La Victoria - Lima"
CmbTienda.AddItem "10-Lima Villa el Salvador"
CmbTienda.AddItem "11-La Esperanza"
CmbTienda.AddItem "16-Tacora"
CmbTienda.AddItem "17-Independencia"
CmbTienda.AddItem "18-Sullana"
CmbTienda.AddItem "20-Arequipa 3"

CmbPeriodo.AddItem "2018-01"
CmbPeriodo.AddItem "2018-02"
CmbPeriodo.AddItem "2018-03"
CmbPeriodo.AddItem "2018-04"
CmbPeriodo.AddItem "2018-05"
CmbPeriodo.AddItem "2018-06"
CmbPeriodo.AddItem "2018-07"
CmbPeriodo.AddItem "2018-08"
CmbPeriodo.AddItem "2018-09"
CmbPeriodo.AddItem "2018-10"
CmbPeriodo.AddItem "2018-11"
CmbPeriodo.AddItem "2018-12"

CmbPeriodo.AddItem "2019-01"
CmbPeriodo.AddItem "2019-02"
CmbPeriodo.AddItem "2019-03"
CmbPeriodo.AddItem "2019-04"
CmbPeriodo.AddItem "2019-05"
CmbPeriodo.AddItem "2019-06"
CmbPeriodo.AddItem "2019-07"
CmbPeriodo.AddItem "2019-08"
CmbPeriodo.AddItem "2019-09"
CmbPeriodo.AddItem "2019-10"
CmbPeriodo.AddItem "2019-11"
CmbPeriodo.AddItem "2019-12"

CmbPeriodo.ListIndex = 0
CmbTienda.ListIndex = -1


End Sub

Private Sub Form_Unload(Cancel As Integer)
'End
End Sub

Private Sub txtV1_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
Azul txtV4, txtV4
End If

End Sub

Private Sub txtV2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Azul txtV1, txtV1
End If
End Sub

Private Sub txtV3_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Azul txtV2, txtV2
End If

End Sub

Private Sub txtV4_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Azul txtV5, txtV5
End If

End Sub

Private Sub txtV5_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Azul txtV6, txtV6
End If

End Sub

Private Sub txtV6_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Azul txtV8, txtV8
End If

End Sub

Private Sub txtV7_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 CmdActualizar.SetFocus
End If

End Sub

Private Sub txtV8_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 Azul txtV7, txtV7
End If

End Sub
