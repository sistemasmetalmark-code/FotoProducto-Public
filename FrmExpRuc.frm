VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form FrmExpRuc 
   Caption         =   "Exportar Proveedores con Pagos"
   ClientHeight    =   8040
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   6210
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8040
   ScaleWidth      =   6210
   StartUpPosition =   3  'Windows Default
   Begin ACTIVESKINLibCtl.SkinLabel lblProv 
      Height          =   375
      Left            =   120
      OleObjectBlob   =   "FrmExpRuc.frx":0000
      TabIndex        =   7
      Top             =   840
      Width           =   5295
   End
   Begin VB.TextBox TxtMonto 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   1560
      Width           =   1575
   End
   Begin VB.TextBox txtRuc 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   120
      MaxLength       =   11
      TabIndex        =   0
      Top             =   360
      Width           =   2055
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
      Height          =   255
      Left            =   120
      OleObjectBlob   =   "FrmExpRuc.frx":0064
      TabIndex        =   6
      Top             =   1200
      Width           =   1335
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Left            =   120
      OleObjectBlob   =   "FrmExpRuc.frx":00D2
      TabIndex        =   5
      Top             =   120
      Width           =   1455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Cerrar"
      Height          =   495
      Left            =   4440
      TabIndex        =   4
      Top             =   7440
      Width           =   1095
   End
   Begin VB.CommandButton CmdTxt 
      Caption         =   "Generar Archivo Txt"
      Height          =   495
      Left            =   120
      TabIndex        =   3
      Top             =   7440
      Width           =   1935
   End
   Begin MSFlexGridLib.MSFlexGrid GridRuc 
      Height          =   5295
      Left            =   120
      TabIndex        =   2
      Top             =   2040
      Width           =   6015
      _ExtentX        =   10610
      _ExtentY        =   9340
      _Version        =   393216
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   5040
      OleObjectBlob   =   "FrmExpRuc.frx":0138
      Top             =   1200
   End
End
Attribute VB_Name = "FrmExpRuc"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CmdTxt_Click()
Dim RUTA As String
Dim I As Integer
On Error GoTo SALE
RUTA = "C:\pagossunat\pagos.txt"
Open RUTA For Output As #1
For I = 1 To GridRuc.Rows - 1
   wWRITE = Trim(GridRuc.TextMatrix(I, 1)) & "|" & Trim(GridRuc.TextMatrix(I, 2))
   Print #1, wWRITE
Next

Close #1
MsgBox "Archvo Generado! Ruta: " & RUTA
Exit Sub
SALE:
MsgBox Err.Description
Resume Next
End Sub

Private Sub Command2_Click()
End
Unload Me
End Sub

Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
GridRuc.Cols = 3
GridRuc.Rows = 1
GridRuc.ColWidth(0) = 2500
GridRuc.ColWidth(1) = 1500
GridRuc.ColWidth(2) = 1000
GridRuc.TextMatrix(0, 0) = "PROVEEDOR"
GridRuc.TextMatrix(0, 1) = "RUC"
GridRuc.TextMatrix(0, 2) = "MONTO"


End Sub

Private Sub GridRuc_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 46 Then
  If GridRuc.Rows > 2 Then
    GridRuc.RemoveItem (GridRuc.Row)
    GridRuc.Refresh
   Else
   GridRuc.Rows = 1
   End If

End If
End Sub

Private Sub TxtMonto_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
 If Val(TxtMonto.Text) <= 3500 Then
   MsgBox "Monto de Pagos es Menor de lo indicado por Sunat", 48
    Azul TxtMonto, TxtMonto
   Exit Sub
 End If
 GridRuc.Rows = GridRuc.Rows + 1
 GridRuc.TextMatrix(GridRuc.Rows - 1, 0) = Trim(lblProv.Caption)
 GridRuc.TextMatrix(GridRuc.Rows - 1, 1) = txtRuc.Text
 GridRuc.TextMatrix(GridRuc.Rows - 1, 2) = Format(Val(TxtMonto.Text), "0.00")
 
 txtRuc.Text = ""
 lblProv.Caption = ""
 TxtMonto.Text = "0.00"
 Azul txtRuc, txtRuc
  
 
End If
End Sub

Private Sub txtRuc_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub

Dim sk_cliente As rdoResultset
pub_cadena = "SELECT LicTradNum,CardName,OCTG.GroupNum,PymntGroup,CreditLine, balance as saldocta FROM OCRD INNER JOIN  OCTG ON OCRD.GroupNum = OCTG.GroupNum WHERE CardType='S' and LicTradNum = '" & Trim(txtRuc.Text) & "'"
Set sk_cliente = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
If sk_cliente.EOF Then
    MsgBox "Codgo de Proveedor No Existe, Vefificar"
    Azul txtRuc, txtRuc
    lblProv.Caption = ""
    Exit Sub
End If
lblProv.Caption = Trim(sk_cliente!CardName)
Azul TxtMonto, TxtMonto

End Sub
