VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.ocx"
Begin VB.Form FrmDescSL 
   Caption         =   "Politicas Adicionales Alertas"
   ClientHeight    =   8235
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   16950
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8235
   ScaleWidth      =   16950
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame FraClave 
      Caption         =   "Clave de Acceso "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   735
      Left            =   6360
      TabIndex        =   2
      Top             =   3120
      Width           =   2415
      Begin VB.TextBox TClave 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         IMEMode         =   3  'DISABLE
         Left            =   240
         PasswordChar    =   "*"
         TabIndex        =   0
         Top             =   240
         Width           =   1935
      End
   End
   Begin VB.Frame FraDescto 
      Height          =   8175
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Visible         =   0   'False
      Width           =   16815
      Begin VB.TextBox TEXTOVAR 
         BackColor       =   &H00C0C000&
         Height          =   375
         Left            =   8400
         TabIndex        =   8
         Top             =   240
         Visible         =   0   'False
         Width           =   1335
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
         Height          =   465
         Left            =   15240
         Picture         =   "FrmDescSL.frx":0000
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   240
         Width           =   945
      End
      Begin MSComctlLib.ProgressBar pb 
         Height          =   255
         Left            =   3600
         TabIndex        =   6
         Top             =   2280
         Visible         =   0   'False
         Width           =   8895
         _ExtentX        =   15690
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   0
         Scrolling       =   1
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "FrmDescSL.frx":014A
         TabIndex        =   5
         Top             =   360
         Width           =   3855
      End
      Begin VB.CommandButton CmdMstAl 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   4440
         Picture         =   "FrmDescSL.frx":01EC
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   240
         Width           =   1785
      End
      Begin MSFlexGridLib.MSFlexGrid GridDesc 
         Height          =   7335
         Left            =   120
         TabIndex        =   3
         Top             =   720
         Width           =   16575
         _ExtentX        =   29236
         _ExtentY        =   12938
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedRows       =   2
         FixedCols       =   0
         BackColorFixed  =   8421376
         ForeColorFixed  =   16777215
         GridColorFixed  =   8421376
         AllowUserResizing=   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
   End
End
Attribute VB_Name = "FrmDescSL"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdCerrar_Click()
Unload Me
End Sub

Private Sub CmdMstAl_Click()
Dim i As Integer
Dim j As Integer

Dim wsede  As String
Dim wSDIVI As String
    
GridDesc.Clear
CabeDesc
'GridDesc.Rows = 1

pb.Min = 0
pb.Value = 0
pb.Max = GridDesc.Cols
GridDesc.Visible = False
pb.Visible = True
DoEvents
For i = 1 To GridDesc.Cols - 1
   pb.Value = pb.Value + 1
   DoEvents
    For j = 2 To GridDesc.Rows - 1
       wsede = Trim(Right(GridDesc.TextMatrix(0, i), 4)) ' sede
       wSDIVI = Trim(Right(GridDesc.TextMatrix(j, 0), 20))   ' subdivi
        pub_cadena = "SELECT p.id , p.p_sede  , s.name  nameSede , p.p_subdivi,  sd.name nameSDivi,   p.p_porc_util  ,     p.p_porc_aler " & _
        " FROM ABRA_PARALER p , ABRA_SEDES  s  , [@SYP_SUBDIVI] sd  " & _
        "Where (p.p_sede = s.Code) And p.p_subdivi = sd.Code  and p.p_sede = '" & wsede & "' and  p.p_subdivi = '" & wSDIVI & "'"
        Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
        If X.EOF Then
 '               MsgBox "ERROR Informar a Sistemas"
'                MsgBox "ERROR Informar a Sistemas"
        Else
           If Left(GridDesc.TextMatrix(1, i), 1) = "U" Then GridDesc.TextMatrix(j, i) = Format(X!p_porc_util, "0.00")
           If Left(GridDesc.TextMatrix(1, i), 1) = "A" Then GridDesc.TextMatrix(j, i) = Format(X!p_porc_aler, "0.00")
        End If
       
    Next j
Next i
pb.Visible = False
GridDesc.Visible = True
Exit Sub
pub_cadena = "SELECT p.id , p.p_sede  , s.name  nameSede , p.p_subdivi,  sd.name nameSDivi,   p.p_porc_util  ,     p.p_porc_aler " & _
" FROM ABRA_PARALER p , ABRA_SEDES  s  , [@SYP_SUBDIVI] sd  " & _
"Where (p.p_sede = s.Code) And p.p_subdivi = sd.Code "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridDesc.Rows = GridDesc.Rows + 1
    GridDesc.RowHeight(GridDesc.Rows - 1) = 350
    GridDesc.TextMatrix(GridDesc.Rows - 1, 0) = Trim(X!nameSede)
    GridDesc.TextMatrix(GridDesc.Rows - 1, 1) = Trim(X!nameSDivi)
    GridDesc.TextMatrix(GridDesc.Rows - 1, 2) = Format(X!p_porc_util, "0.00")
    GridDesc.TextMatrix(GridDesc.Rows - 1, 3) = Format(X!p_porc_aler, "0.00")
    GridDesc.TextMatrix(GridDesc.Rows - 1, 4) = Val(X!ID)
    GridDesc.TextMatrix(GridDesc.Rows - 1, 5) = "" '  Code SubLine
X.MoveNext
Loop


End Sub

Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
CabeDesc
GridDesc.Rows = 2
GridDesc.Cols = 1

End Sub

Private Sub GridDesc_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub
    If GridDesc.Col = 0 Then Exit Sub
    TEXTOVAR.Left = GridDesc.Left + GridDesc.CellLeft
    TEXTOVAR.Width = GridDesc.CellWidth
    TEXTOVAR.Height = GridDesc.CellHeight
    TEXTOVAR.Top = GridDesc.Top + GridDesc.CellTop
    TEXTOVAR.Text = GridDesc.TextMatrix(GridDesc.Row, GridDesc.Col)
    TEXTOVAR.Visible = True
    Azul TEXTOVAR, TEXTOVAR
    TEXTOVAR.SetFocus


End Sub

Private Sub TClave_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  If Trim(TClave.Text) = 1475963 Then
     FraClave.Visible = False
     FraDescto.Visible = True
  Else
    Unload Me
  End If
End If
End Sub

Public Sub CabeDesc()
Dim f  As Integer
Dim rd_sede As rdoResultset
Dim rd_sdivi As rdoResultset
GridDesc.Cols = 2
GridDesc.Rows = 2
GridDesc.RowHeight(0) = 250
GridDesc.RowHeight(1) = 350

GridDesc.TextMatrix(0, 0) = "SEDES="
GridDesc.TextMatrix(1, 0) = "SUB-DIVISION"
GridDesc.ColAlignment(0) = 1
GridDesc.Col = 0
GridDesc.Row = 0
GridDesc.CellAlignment = 7
GridDesc.CellFontBold = True
GridDesc.Row = 1
GridDesc.CellAlignment = 1
GridDesc.CellFontBold = True
GridDesc.ColWidth(0) = 2000
'GridDesc.ColWidth(0) = 2000
'GridDesc.ColWidth(1) = 2100
'GridDesc.ColWidth(2) = 1100
'GridDesc.ColWidth(3) = 1100
'GridDesc.ColWidth(4) = 0
'GridDesc.ColWidth(5) = 0


pub_cadena = "SELECT * FROM B1H_CSPS.""@SYP_SUBDIVI"" "
Set rd_sdivi = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until rd_sdivi.EOF
   GridDesc.Rows = GridDesc.Rows + 1
   GridDesc.TextMatrix(GridDesc.Rows - 1, 0) = Trim(rd_sdivi(1)) & String(80, " ") & Trim(rd_sdivi(0))
rd_sdivi.MoveNext
Loop

pub_cadena = " SELECT  * FROM SAP_OWN_ADDONS.OTIE where Codigo not in ('08','11','14','13','07','12','99','90') and EmpresaId = 1 order by orden "
Set rd_sede = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
f = 0
Do Until rd_sede.EOF
      f = f + 2
      GridDesc.Cols = GridDesc.Cols + 2
      GridDesc.ColWidth(f - 1) = 800
      GridDesc.ColWidth(f) = 800
      GridDesc.ColAlignment(f - 1) = 1
      GridDesc.ColAlignment(f) = 1
      
      GridDesc.TextMatrix(0, f - 1) = UCase(Trim(rd_sede(1))) & String(80, " ") & Trim(rd_sede(0))
      GridDesc.TextMatrix(0, f) = UCase(Trim(rd_sede(1))) & String(80, " ") & Trim(rd_sede(0))
      GridDesc.TextMatrix(1, f - 1) = "Util(%)"
      GridDesc.TextMatrix(1, f) = "Alert(%)"
      
  rd_sede.MoveNext
Loop
  GridDesc.Cols = GridDesc.Cols - 1

'GridDesc.ColWidth(0) = 2500
'GridDesc.RowHeight(0) = 350


'GridDesc.TextMatrix(0, 0) = "Sede"
'GridDesc.TextMatrix(0, 1) = "SubDivision"
'GridDesc.TextMatrix(0, 2) = "Min.Util(%)"
'GridDesc.TextMatrix(0, 3) = "Max.Ale(%)"
'GridDesc.TextMatrix(0, 4) = "" ' Sede
'GridDesc.TextMatrix(0, 5) = "" '  Code SubLine

End Sub

Private Sub textovar_Change()
'GridDesc.Text = Format(TEXTOVAR.Text, "0.00")
End Sub

Private Sub TEXTOVAR_GotFocus()
 temporal = GridDesc.TextMatrix(GridDesc.Row, GridDesc.Col)
End Sub

Private Sub textovar_KeyPress(KeyAscii As Integer)
Dim wsede  As String
Dim wSDIVI As String
SOLO_DECIMAL TEXTOVAR, KeyAscii
If KeyAscii = 27 Then
  TEXTOVAR.Text = temporal
  TEXTOVAR.Visible = False
  GridDesc.SetFocus
  Exit Sub
End If
'If gridigv.Col = 1 Then Consistencias gridigv, TEXTOVAR, KeyAscii
'If gridigv.Col = 4 Then Consistencias gridigv, TEXTOVAR, KeyAscii
'If gridigv.Col = 5 Or gridigv.Col = 6 Then Consistencias gridigv, TEXTOVAR, KeyAscii
If KeyAscii <> 13 Then
   GoTo fin
End If




GridDesc.Text = Format(TEXTOVAR.Text, "0.00")

wsede = Trim(Right(GridDesc.TextMatrix(0, GridDesc.Col), 4))   ' sede
wSDIVI = Trim(Right(GridDesc.TextMatrix(GridDesc.Row, 0), 20))    ' subdivi
pub_cadena = "SELECT * " & _
" FROM ABRA_PARALER p " & _
"Where p.p_sede = '" & wsede & "' and  p.p_subdivi = '" & wSDIVI & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
   X.AddNew
   X!p_sede = wsede
   X!p_subdivi = wSDIVI
   X!p_porc_util = 0
   X!p_porc_aler = 0
Else
   X.Edit
End If
    If Left(GridDesc.TextMatrix(1, GridDesc.Col), 1) = "U" Then
        X!p_porc_util = Val(Format(TEXTOVAR.Text, "0.00"))
    ElseIf Left(GridDesc.TextMatrix(1, GridDesc.Col), 1) = "A" Then
        X!p_porc_aler = Val(Format(TEXTOVAR.Text, "0.00"))
    End If
   X.Update



'If GridDesc.Col = 1 Or GridDesc.Col = 4 Then
'  If Val(TEXTOVAR.Text) > 99 Then
'    Azul3 TEXTOVAR, TEXTOVAR
'    Exit Sub
'  End If
'End If

'PUB_CAL_INI = gridigv.TextMatrix(gridigv.Row, 2)
'PUB_CAL_FIN = gridigv.TextMatrix(gridigv.Row, 2)
'pu_codcia = LK_CODCIA
'SQ_OPER = 1
'PUB_CODCIA = LK_CODCIA
'LEER_CAL_LLAVE
'cal_llave.Edit
'If gridigv.Col = 4 Then
'   cal_llave!cal_tipo_cambio = Val(TEXTOVAR.Text)
'   If Format(LK_FECHA_DIA, "dd/mm/yyyy") = Format(gridigv.TextMatrix(gridigv.Row, 0), "dd/mm/yyyy") Then
'      pub_cadena = "update pargen set par_tasa_venta = " & Val(TEXTOVAR.Text) & " where par_codcia in ('01','02','03','05')"
'      CN.Execute pub_cadena
'   End If
'End If

If GridDesc.Row >= GridDesc.Rows - 1 Then
Else
  GridDesc.Row = GridDesc.Row + 1
End If
GridDesc.SetFocus
TEXTOVAR.Visible = False

fin:

End Sub

Private Sub TEXTOVAR_LostFocus()
 TEXTOVAR.Visible = False
 TEXTOVAR.Text = ""
 'GridDesc.TextMatrix(GridDesc.Row, GridDesc.Col) = temporal
End Sub

