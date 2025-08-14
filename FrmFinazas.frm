VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmFinazas 
   Caption         =   "Foto Finanzas"
   ClientHeight    =   8925
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12720
   LinkTopic       =   "Form1"
   ScaleHeight     =   8925
   ScaleWidth      =   12720
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame1 
      Caption         =   "Resumen de Analisis"
      Height          =   1455
      Left            =   0
      TabIndex        =   11
      Top             =   7440
      Width           =   12735
   End
   Begin MSFlexGridLib.MSFlexGrid gridcta 
      Height          =   3015
      Left            =   0
      TabIndex        =   5
      Top             =   840
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   5318
      _Version        =   393216
      FixedCols       =   0
      AllowUserResizing=   1
   End
   Begin VB.Frame frafechas 
      Caption         =   "Fechas :"
      ForeColor       =   &H00808000&
      Height          =   615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   4815
      Begin MSMask.MaskEdBox txtCampo2 
         Height          =   285
         Left            =   3240
         TabIndex        =   1
         Top             =   240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   503
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox txtCampo1 
         Height          =   285
         Left            =   1200
         TabIndex        =   2
         Top             =   240
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   503
         _Version        =   393216
         BackColor       =   14737632
         ForeColor       =   128
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         PromptChar      =   "_"
      End
      Begin VB.Label lblcampo2 
         Caption         =   "Fec. Fin :"
         ForeColor       =   &H00808000&
         Height          =   195
         Left            =   2520
         TabIndex        =   4
         Top             =   240
         Width           =   945
      End
      Begin VB.Label lblcampo1 
         Caption         =   "Fec. Inicio:"
         ForeColor       =   &H00808000&
         Height          =   195
         Left            =   120
         TabIndex        =   3
         Top             =   240
         Width           =   945
      End
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   3255
      Left            =   0
      TabIndex        =   6
      Top             =   4080
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   5741
      _Version        =   393216
      FixedCols       =   0
      AllowUserResizing=   1
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid2 
      Height          =   3255
      Left            =   5640
      TabIndex        =   7
      Top             =   4080
      Width           =   6975
      _ExtentX        =   12303
      _ExtentY        =   5741
      _Version        =   393216
      FixedCols       =   0
      AllowUserResizing=   1
   End
   Begin VB.Label Label1 
      Caption         =   "Flujo de Montos por Vcto."
      ForeColor       =   &H00000080&
      Height          =   255
      Index           =   2
      Left            =   0
      TabIndex        =   10
      Top             =   600
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Detalle de Documentos"
      ForeColor       =   &H00000080&
      Height          =   255
      Index           =   1
      Left            =   5760
      TabIndex        =   9
      Top             =   3840
      Width           =   2175
   End
   Begin VB.Label Label1 
      Caption         =   "Resumen por Proveedor:"
      ForeColor       =   &H00000080&
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   8
      Top             =   3840
      Width           =   2175
   End
End
Attribute VB_Name = "FrmFinazas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()

CenterMe Me
LK_FECHA_DIA = Now
txtCampo1.Text = Format(LK_FECHA_DIA, "dd/mm/yyyy")
txtCampo1.Mask = "##/##/####"
txtCampo2.Text = Format(LK_FECHA_DIA, "dd/mm/yyyy")
txtCampo2.Mask = "##/##/####"

If IsDate(txtCampo1.Text) = False Then
MsgBox "Fecha Inicial Incorrecta "
Exit Sub
End If
If IsDate(txtCampo2.Text) = False Then
MsgBox "Fecha Final Incorrecta "
Exit Sub
End If

End Sub

Public Sub Cabe()
Dim wtcvar As Currency
Dim pstc As rdoResultset
wdias = CDate(txtCampo2.Text) - CDate(txtCampo1.Text) + 1
'MsgBox wdias
gridcta.Cols = 1
gridcta.Rows = 8
gridcta.Clear
gridcta.Cols = wdias + 1
gridcta.RowHeight(0) = 400

gridcta.RowHeight(1) = 300
gridcta.RowHeight(2) = 300
gridcta.RowHeight(3) = 300
gridcta.RowHeight(4) = 300
gridcta.RowHeight(5) = 300
gridcta.RowHeight(6) = 300


gridcta.TextMatrix(0, 0) = "Detalle"

gridcta.TextMatrix(1, 0) = "Nuevo Soles S/.="
gridcta.TextMatrix(2, 0) = "Dolares US$ ="
gridcta.TextMatrix(3, 0) = "US$ a Soles S/.="
gridcta.TextMatrix(4, 0) = "Tipo Cambio S/. ="
gridcta.TextMatrix(5, 0) = "Dif +/-Cambio S/. ="
gridcta.TextMatrix(6, 0) = "Total en S/. ="
gridcta.TextMatrix(7, 0) = "Total en US$. ="


gridcta.ColWidth(0) = 1500
For I = 0 To wdias - 1
  gridcta.ColWidth(I + 1) = 1100
  gridcta.TextMatrix(0, I + 1) = Format(CDate(txtCampo1.Text) + I, "dd/mm/yyyy")
  ''EXEC sp_Abra_CuentasxPagarDetalleResumen '27/04/2000','27/04/2015',0
   If I = 0 Then
     pub_cadena = "EXECUTE [sp_Abra_CuentasxPagarDetalleResumen] '01/01/1900', '" & gridcta.TextMatrix(0, I + 1) & "',0"
     Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
   Else
     pub_cadena = "EXECUTE [sp_Abra_CuentasxPagarDetalleResumen] '" & gridcta.TextMatrix(0, I + 1) & "', '" & gridcta.TextMatrix(0, I + 1) & "',0"
     Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
   End If
  gridcta.TextMatrix(1, I + 1) = Format(X(2), "##,###,##0.00")
  gridcta.TextMatrix(2, I + 1) = Format(X(0), "##,###,##0.00")
  gridcta.TextMatrix(3, I + 1) = Format(X(1), "##,###,##0.00")
  
  pub_cadena = "SELECT TOP 1 * FROM ortt where RateDate = '" & gridcta.TextMatrix(0, I + 1) & "' ORDER BY RateDate desc"
  Set pstc = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
  If pstc.EOF Then
  gridcta.TextMatrix(4, I + 1) = Format(wtcvar, "0.000")
  Else
  wtcvar = Val(pstc(2))
  gridcta.TextMatrix(4, I + 1) = Format(wtcvar, "0.000")
  End If
  
  gridcta.TextMatrix(5, I + 1) = Format(Format(gridcta.TextMatrix(3, I + 1), "0.00") - (Val(X(0)) * Val(gridcta.TextMatrix(4, I + 1))), "##,###,##0.00")
  
  
Next I
End Sub

Private Sub txtCampo2_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Cabe


End Sub
