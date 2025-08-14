VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form FrmTop 
   Caption         =   "Top 100 Productos"
   ClientHeight    =   8505
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12135
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8505
   ScaleWidth      =   12135
   StartUpPosition =   3  'Windows Default
   Begin ACTIVESKINLibCtl.SkinLabel lultimo 
      Height          =   255
      Left            =   7560
      OleObjectBlob   =   "FrmTop.frx":0000
      TabIndex        =   23
      Top             =   120
      Width           =   1575
   End
   Begin VB.ComboBox Cmbcias 
      Height          =   315
      Left            =   5040
      Style           =   2  'Dropdown List
      TabIndex        =   10
      Top             =   120
      Width           =   2295
   End
   Begin ACTIVESKINLibCtl.SkinLabel lbsede 
      Height          =   255
      Left            =   4560
      OleObjectBlob   =   "FrmTop.frx":0086
      TabIndex        =   22
      Top             =   120
      Width           =   735
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
      Height          =   255
      Left            =   120
      OleObjectBlob   =   "FrmTop.frx":00F0
      TabIndex        =   21
      Top             =   840
      Width           =   855
   End
   Begin VB.ComboBox CmbNumUlt 
      Height          =   315
      Left            =   9120
      Style           =   2  'Dropdown List
      TabIndex        =   20
      Top             =   120
      Width           =   1215
   End
   Begin ACTIVESKINLibCtl.SkinLabel lblciaal 
      Height          =   255
      Left            =   4080
      OleObjectBlob   =   "FrmTop.frx":015E
      TabIndex        =   19
      Top             =   840
      Width           =   375
   End
   Begin VB.CommandButton CmdReport 
      Caption         =   "Imprimir"
      Height          =   375
      Left            =   11280
      TabIndex        =   18
      Top             =   600
      Visible         =   0   'False
      Width           =   735
   End
   Begin Crystal.CrystalReport Reportes 
      Left            =   11520
      Top             =   7440
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      PrintFileLinesPerPage=   60
   End
   Begin VB.Frame FraAva 
      Height          =   3375
      Left            =   120
      TabIndex        =   14
      Top             =   8280
      Width           =   12135
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Left            =   5040
         OleObjectBlob   =   "FrmTop.frx":01C2
         TabIndex        =   17
         Top             =   240
         Width           =   2415
      End
      Begin MSFlexGridLib.MSFlexGrid GridR 
         Height          =   2175
         Left            =   120
         TabIndex        =   16
         Top             =   600
         Width           =   11895
         _ExtentX        =   20981
         _ExtentY        =   3836
         _Version        =   393216
         AllowUserResizing=   1
      End
      Begin VB.CommandButton CmdCerr 
         Caption         =   "Cerar Reporte"
         Height          =   375
         Left            =   10440
         TabIndex        =   15
         Top             =   2880
         Width           =   1335
      End
   End
   Begin VB.CommandButton CmbAva 
      Caption         =   "Mostrar Avance en TN"
      Height          =   495
      Left            =   9480
      TabIndex        =   13
      Top             =   6600
      Width           =   2535
   End
   Begin VB.TextBox textovar 
      Height          =   375
      Left            =   9240
      TabIndex        =   12
      Top             =   4440
      Width           =   1215
   End
   Begin VB.CommandButton CmdAddP 
      Caption         =   "Add Codigo"
      Height          =   375
      Left            =   10080
      TabIndex        =   11
      Top             =   600
      Width           =   975
   End
   Begin ACTIVESKINLibCtl.SkinLabel lblcodusu 
      Height          =   255
      Left            =   840
      OleObjectBlob   =   "FrmTop.frx":0260
      TabIndex        =   9
      Top             =   840
      Width           =   1575
   End
   Begin VB.CommandButton CmdActu 
      Caption         =   "Generar Top 100"
      Height          =   375
      Left            =   7800
      TabIndex        =   8
      Top             =   600
      Width           =   2055
   End
   Begin VB.TextBox tfechaultima 
      Height          =   285
      Left            =   2280
      Locked          =   -1  'True
      TabIndex        =   7
      Top             =   480
      Width           =   2175
   End
   Begin VB.TextBox tsede 
      Height          =   285
      Left            =   720
      Locked          =   -1  'True
      TabIndex        =   6
      Top             =   120
      Width           =   3735
   End
   Begin MSFlexGridLib.MSFlexGrid gridcompras 
      Height          =   3255
      Left            =   120
      TabIndex        =   5
      Top             =   5280
      Width           =   9255
      _ExtentX        =   16325
      _ExtentY        =   5741
      _Version        =   393216
      AllowUserResizing=   1
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
      Height          =   255
      Left            =   120
      OleObjectBlob   =   "FrmTop.frx":02DA
      TabIndex        =   4
      Top             =   480
      Width           =   2175
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
      Height          =   255
      Left            =   120
      OleObjectBlob   =   "FrmTop.frx":036C
      TabIndex        =   3
      Top             =   120
      Width           =   615
   End
   Begin VB.CommandButton CmdTop 
      Caption         =   "Mostrar Ultimo Top 100"
      Height          =   375
      Left            =   5040
      TabIndex        =   2
      Top             =   600
      Width           =   2295
   End
   Begin VB.CommandButton CmdUpdate 
      Caption         =   "Enviar Requerimiento TOP 100"
      Height          =   495
      Left            =   9480
      TabIndex        =   1
      Top             =   5520
      Width           =   2535
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   9720
      OleObjectBlob   =   "FrmTop.frx":03D6
      Top             =   7800
   End
   Begin MSFlexGridLib.MSFlexGrid gridtop 
      Height          =   4095
      Left            =   120
      TabIndex        =   0
      Top             =   1080
      Width           =   12015
      _ExtentX        =   21193
      _ExtentY        =   7223
      _Version        =   393216
      AllowUserResizing=   1
   End
End
Attribute VB_Name = "FrmTop"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim filagrid As Integer
Dim waddPro As String
Dim waddCodigoProd As String

Private Sub CmbAva_Click()
FraAva.Visible = True
FraAva.Top = 0
FraAva.Left = 0

GridR.Cols = 11
GridR.Rows = 1
GridR.TextMatrix(0, 0) = "Sede"
GridR.TextMatrix(0, 1) = "Periodo"
GridR.TextMatrix(0, 2) = "Perfiles"
GridR.TextMatrix(0, 3) = "Planchas"
GridR.TextMatrix(0, 4) = "Tubos"
GridR.TextMatrix(0, 5) = "F.Corr/Alam"
GridR.TextMatrix(0, 6) = "Balle/Acc"
GridR.TextMatrix(0, 7) = "Alam/Clavos"
GridR.TextMatrix(0, 8) = "Cemento"
GridR.TextMatrix(0, 9) = "Soldadura"
GridR.TextMatrix(0, 10) = "Otros"


GridR.Rows = GridR.Rows + 1
GridR.TextMatrix(GridR.Rows - 1, 0) = "Toneladas"
pub_cadena = "exec [SYP_VENTAS_TN_SEDE] '" & Format(LK_FECHA_DIA, "dd/mm/yyyy") & "', '" & Format(LK_FECHA_DIA, "yyyy-mm") & "', '" & Format(LK_FECHA_DIA, "yyyy-mm") & "','" & LK_CODCIA_ASOC & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
   GridR.Rows = GridR.Rows + 1
   GridR.RowHeight(GridR.Rows - 1) = 300
    For fila = 0 To X.rdoColumns.Count - 1
       If fila >= 2 Then
        GridR.TextMatrix(GridR.Rows - 1, fila) = Format(X(fila), "#,##0.00")
       Else
        GridR.TextMatrix(GridR.Rows - 1, fila) = X(fila)
       End If
    Next fila
X.MoveNext
Loop
GridR.Rows = GridR.Rows + 1
GridR.TextMatrix(GridR.Rows - 1, 0) = "Nuevo Soles"

pub_cadena = "exec [SYP_VENTAS_SOLES_SEDE] '" & Format(LK_FECHA_DIA, "dd/mm/yyyy") & "', '" & Format(LK_FECHA_DIA, "yyyy-mm") & "', '" & Format(LK_FECHA_DIA, "yyyy-mm") & "','" & LK_CODCIA_ASOC & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
   GridR.Rows = GridR.Rows + 1
   GridR.RowHeight(GridR.Rows - 1) = 300
    For fila = 0 To X.rdoColumns.Count - 1
       If fila >= 2 Then
        GridR.TextMatrix(GridR.Rows - 1, fila) = Format(X(fila), "#,##0.00")
       Else
        GridR.TextMatrix(GridR.Rows - 1, fila) = X(fila)
       End If
    Next fila
X.MoveNext
Loop


End Sub

Private Sub Cmbcias_Click()

pub_cadena = "SELECT * FROM [@SYP_SEDE] AS TABSEDES  where Code = '" & Trim(Cmbcias.Text) & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  MsgBox "El Usuario no tiene Asignado a ninguna Sede, No procede."
  End
End If
LK_CODCIA_ASOC = Trim(Cmbcias.Text)
tsede.Text = X!code & " - " & X!Name
CmbNumUlt.Clear
CmbNumUlt.AddItem "Ultima"
pub_cadena = "select  distinct top 10  top_numfac from ABRA_TOP100P where top_sede= '" & Trim(Cmbcias.Text) & "' order by  top_numfac desc "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
   CmbNumUlt.AddItem X!top_numfac
X.MoveNext
Loop
CmbNumUlt.ListIndex = 0
End Sub

Private Sub CmdActu_Click()
Dim wval  As Currency
Dim wvalporM As Currency
Dim WS_CIAALM As String
Dim WS_CIACONTABLE As String
Dim rs_stockart As rdoResultset
Dim pslistatop As rdoResultset
Dim fila As Integer
If waddPro = "A" Then
Else
pub_mensaje = "Mostrar la informacion Actualizada. ¿Desea Continuar... ?"
Pub_Respuesta = MsgBox(pub_mensaje, vbYesNo + vbDefaultButton2 + vbInformation, "")
If Pub_Respuesta = vbNo Then
   Exit Sub
End If
End If
   
   If LK_CODCIA_ASOC = "01" Then
    WS_CIAALM = "TL01"
    WS_CIACONTABLE = "TC01"
    ElseIf LK_CODCIA_ASOC = "02" Then
    WS_CIAALM = "PL02"
    WS_CIACONTABLE = "PC02"
    ElseIf LK_CODCIA_ASOC = "03" Then
    WS_CIAALM = "CL03"
    WS_CIACONTABLE = "CC03"
    ElseIf LK_CODCIA_ASOC = "04" Then
    WS_CIAALM = "JL04"
    WS_CIACONTABLE = "JC04"
    ElseIf LK_CODCIA_ASOC = "05" Then
    WS_CIAALM = "BL05"
    WS_CIACONTABLE = "BC05"
    ElseIf LK_CODCIA_ASOC = "06" Then
    WS_CIAALM = "AL06"
    WS_CIACONTABLE = "AC06"
    ElseIf LK_CODCIA_ASOC = "07" Then
    WS_CIAALM = "HL07"
    WS_CIACONTABLE = "HC07"
    ElseIf LK_CODCIA_ASOC = "08" Then
    WS_CIAALM = "LL01"
    WS_CIACONTABLE = "LC01"
    ElseIf LK_CODCIA_ASOC = "10" Then
    WS_CIAALM = "LM1L"
    WS_CIACONTABLE = "LM1C"
    End If
lblciaal.Caption = WS_CIACONTABLE
    

'pub_cadena = "select u_nombres,sum(U_sumvta -U_sumcos) as IdGan   from [@SYP_TABCOMPRAS] as Histo  where u_nombres ='" & WS_CIACONTABLE & "'  group   by  u_nombres "
'Set pslistatop = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'wtotalg = 1
'If Not pslistatop.EOF Then
'  wtotalg = Val(pslistatop!IdGan)
'End If
'fila = 0
'pub_cadena = "select(U_sumvta -U_sumcos) as IdGan , U_topg , U_sumcos, U_sumvta from [@SYP_TABCOMPRAS] as Histo  where u_nombres ='" & WS_CIACONTABLE & "'  order by  Histo.U_Almacen , (Histo.U_sumvta - Histo.U_sumcos) desc"
'Set pslistatop = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'Do Until pslistatop.EOF
'    fila = fila + 1
'    wval = Format(Val(pslistatop!IdGan) * 100 / wtotalg, "0.00")
'    wvalporM = 0
'    If pslistatop!U_sumcos <> 0 Then
'    wvalporM = Format(Val(pslistatop!IdGan) * 100 / pslistatop!U_sumcos, "0.00")'
'    End If
'    pub_cadena = Format(fila, "00") & " (" & Format(wval, "0.0") & "%) - (" & Format(wvalporM, "0.0") & "%)"
'    pslistatop.Edit
'    pslistatop!U_topg = pub_cadena
'    pslistatop.Update
'pslistatop.MoveNext
'Loop

gridtop.Visible = False
DoEvents


If waddPro = "A" Then
  pub_cadena = "select top 100 CONVERT(char(20),U_CodigoArticulo) as Codigo,  CONVERT(char(80),U_descripcion) as Nombre, CONVERT(char(10),U_unidadpro) as Unidad, CONVERT(char(10),U_Frecuencia) as frecuencia ,U_stock,U_sumcant , U_topg  from [@SYP_TABCOMPRAS] as Histo where u_nombres ='" & WS_CIACONTABLE & "' and CONVERT(char(20),U_CodigoArticulo)   = '" & waddCodigoProd & "' order by  Histo.U_Almacen , Histo.U_sumcant desc"
Else
  pasa_cabeza
  pub_cadena = "select top 100 CONVERT(char(20),U_CodigoArticulo) as Codigo,  CONVERT(char(80),U_descripcion) as Nombre, CONVERT(char(10),U_unidadpro) as Unidad, CONVERT(char(10),U_Frecuencia) as frecuencia ,U_stock,U_sumcant , U_topg  from [@SYP_TABCOMPRAS] as Histo where u_nombres ='" & WS_CIACONTABLE & "' order by  Histo.U_Almacen , Histo.U_sumcant desc"
   fila = 0
End If
Set pslistatop = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until pslistatop.EOF
    fila = fila + 1
    gridtop.Rows = gridtop.Rows + 1
    gridtop.RowHeight(gridtop.Rows - 1) = 285
    gridtop.TextMatrix(gridtop.Rows - 1, 0) = fila
    gridtop.TextMatrix(gridtop.Rows - 1, 1) = Trim(pslistatop!Codigo)
    gridtop.TextMatrix(gridtop.Rows - 1, 2) = Trim(Nulo_Valors(pslistatop!Nombre))
    gridtop.TextMatrix(gridtop.Rows - 1, 3) = Trim(Nulo_Valors(pslistatop!unidad))
    pub_cadena = "select  * from ABRA_STOCK_ARTI_LOGISTICO where ItemCode = '" & Trim(pslistatop!Codigo) & "' AND Sede = '" & LK_CODCIA_ASOC & "'"
    Set rs_stockart = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    gridtop.TextMatrix(gridtop.Rows - 1, 4) = Format(pslistatop!U_stock, "0.00")
    gridtop.TextMatrix(gridtop.Rows - 1, 5) = Format(pslistatop!U_sumcant, "0.00")
    If Val(pslistatop!U_sumcant) <> 0 Then
     gridtop.TextMatrix(gridtop.Rows - 1, 6) = Format((Val(pslistatop!U_stock) / (Val(pslistatop!U_sumcant) / 15)), "0.00")
    Else
     gridtop.TextMatrix(gridtop.Rows - 1, 6) = "-"
    End If
    gridtop.TextMatrix(gridtop.Rows - 1, 7) = 0
    gridtop.TextMatrix(gridtop.Rows - 1, 8) = Trim(pslistatop!Frecuencia)
    'gridtop.TextMatrix(gridtop.Rows - 1, 9) = Trim(pslistatop!U_topg)
    gridtop.TextMatrix(gridtop.Rows - 1, 11) = "A"
    gridtop.TextMatrix(gridtop.Rows - 1, 12) = LK_FECHA_DIA
    gridtop.TextMatrix(gridtop.Rows - 1, 13) = LK_CODUSU
    If Val(gridtop.TextMatrix(gridtop.Rows - 1, 6)) <= 2 Then
            gridtop.Col = 6
            gridtop.Row = gridtop.Rows - 1
            gridtop.CellForeColor = vbRed
            gridtop.CellFontBold = True
    End If
    If Trim(pslistatop!Frecuencia) = "AR" Then
    gridtop.Col = 8
    gridtop.Row = gridtop.Rows - 1
    gridtop.CellForeColor = QBColor(2)
    gridtop.CellFontBold = True
    ElseIf Trim(pslistatop!Frecuencia) = "MR" Then
    gridtop.Col = 8
    gridtop.Row = gridtop.Rows - 1
    gridtop.CellFontBold = True
    gridtop.CellForeColor = vbYellow
    ElseIf Trim(pslistatop!Frecuencia) = "BR" Then
    gridtop.Col = 8
    gridtop.Row = gridtop.Rows - 1
    gridtop.CellFontBold = True
    gridtop.CellForeColor = vbRed
    End If
pslistatop.MoveNext
Loop
gridtop.Visible = True
DoEvents
pub_mensaje = "¿Desea Mostrar para la Impresion ... ?"
Pub_Respuesta = MsgBox(pub_mensaje, vbYesNo + vbDefaultButton2 + vbInformation, "")
If Pub_Respuesta = vbYes Then
   CmdReport_Click
End If


End Sub

Private Sub CmdAddP_Click()
Dim mivalor As String

If gridtop.Rows = 1 Then Exit Sub
If Trim(gridtop.TextMatrix(1, 11)) <> "A" Then
  MsgBox "El Registro ya se envio. no procede.", 48
  Exit Sub
End If

waddCodigoProd = ""
mivalor = InputBox("Ingrese Codigo del Producto", "Addicionar Codigo a Lista", "")
If mivalor = "" Then Exit Sub
waddPro = "A"
waddCodigoProd = mivalor
CmdActu_Click
waddPro = ""
End Sub

Private Sub CmdCerr_Click()
FraAva.Visible = False

End Sub

Private Sub CmdReport_Click()
Dim wruta As String
wruta = "D:\SAP - 3A\ABRA-Aplica\top100.rpt"
Reportes.Connect = PUB_ODBC
Reportes.Destination = crptToWindow  '= crptToPrinter
Reportes.WindowLeft = 2
Reportes.WindowTop = 70
Reportes.WindowWidth = 635
Reportes.WindowHeight = 390
Reportes.Formulas(1) = ""
'Reportes.Formulas(1) = "SON_EFECTIVO=  'SON: " & CONVER_LETRAS(PUB_NETO, rmoneda) & "'"
Reportes.WindowTitle = "TOP 100"
Reportes.ReportFileName = wruta
pub_cadena = "{ABRA_WTOP100.Codcia} = '" & lblciaal.Caption & "' and {ABRA_WTOP100.fila} <= 100"
Reportes.SelectionFormula = pub_cadena
Reportes.WindowTitle = Reportes.WindowTitle & " Archivo: " & Trim(Reportes.ReportFileName)
On Error GoTo accion
Reportes.Action = 1
On Error GoTo 0
Exit Sub

accion:
''Stop

End Sub

Private Sub CmdTop_Click()
Dim fila As Integer
Dim pslistatop100 As rdoResultset
Dim WNUMFAC As Currency
pasa_cabeza
fila = 1
gridtop.ColWidth(11) = 600
gridtop.ColWidth(12) = 1800
gridtop.ColWidth(13) = 600

If UCase(CmbNumUlt.Text) = "ULTIMA" Or CmbNumUlt.Visible = False Then
    pub_cadena = "SELECT  TOP 1 top_numfac  FROM ABRA_TOP100P where TOP_SEDE = '" & LK_CODCIA_ASOC & "' ORDER BY top_numfac DESC"
    Set pslistatop100 = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If Not pslistatop100.EOF Then
        WNUMFAC = Val(pslistatop100!top_numfac)
    Else
        Exit Sub
    End If
Else
WNUMFAC = Val(CmbNumUlt.Text)
End If

pub_cadena = "SELECT  * FROM ABRA_TOP100P where TOP_NUMFAC = '" & WNUMFAC & "' AND TOP_SEDE = '" & LK_CODCIA_ASOC & "' ORDER BY TOP_NTOPV"
Set pslistatop100 = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

Do Until pslistatop100.EOF
   gridtop.Rows = gridtop.Rows + 1
    gridtop.TextMatrix(gridtop.Rows - 1, 0) = Format(pslistatop100!top_numfac, "0")
    gridtop.TextMatrix(gridtop.Rows - 1, 1) = Trim(pslistatop100!top_Codigo)
    gridtop.TextMatrix(gridtop.Rows - 1, 2) = Trim(pslistatop100!top_Descripcion)
    gridtop.TextMatrix(gridtop.Rows - 1, 3) = Trim(pslistatop100!top_unidad)
    gridtop.TextMatrix(gridtop.Rows - 1, 4) = Format(pslistatop100!top_stock, "0.00")
    gridtop.TextMatrix(gridtop.Rows - 1, 5) = Format(pslistatop100!top_venta, "0.00")
    gridtop.TextMatrix(gridtop.Rows - 1, 6) = Format(pslistatop100!top_SemVta, "0.00")
    gridtop.TextMatrix(gridtop.Rows - 1, 7) = Format(pslistatop100!top_cantidad, "0.00")
    gridtop.TextMatrix(gridtop.Rows - 1, 8) = Trim(pslistatop100!top_frec)
    'gridtop.TextMatrix(gridtop.Rows - 1, 10) = Format(pslistatop100!top_cantidad_ult, "0.00")
    gridtop.TextMatrix(gridtop.Rows - 1, 11) = Trim(pslistatop100!top_estado)
    gridtop.TextMatrix(gridtop.Rows - 1, 12) = Trim(pslistatop100!top_fechahora)
    gridtop.TextMatrix(gridtop.Rows - 1, 13) = Trim(pslistatop100!top_usuario)
    gridtop.TextMatrix(gridtop.Rows - 1, 14) = Trim(pslistatop100!top_comentario)
pslistatop100.MoveNext
Loop


End Sub

Private Sub CmdUpdate_Click()

Dim fila As Integer

Dim pslistatop100 As rdoResultset

If gridtop.Rows = 1 Then Exit Sub
If Trim(gridtop.TextMatrix(1, 11)) <> "A" Then
  MsgBox "El Registro ya se envio. no procede.", 48
  Exit Sub
End If

pub_mensaje = "Confirmar el Envio de la información (NO podra modificarlo) ¿Desea Continuar... ?"
Pub_Respuesta = MsgBox(pub_mensaje, vbYesNo + vbDefaultButton2, "")
If Pub_Respuesta = vbNo Then
   Exit Sub
End If

pub_cadena = "SELECT * FROM CONTROLL"
Set con_llave = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurLock)

pub_cadena = "select top 1 top_numfac  from ABRA_TOP100P order by top_numfac desc"
Set pslistatop100 = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
pub_numfac = 1
If Not pslistatop100.EOF Then pub_numfac = pub_numfac + Nulo_Valor0(pslistatop100!top_numfac)

pub_cadena = "SELECT  * FROM ABRA_TOP100P where TopID = -1"
Set pslistatop100 = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

For fila = 1 To gridtop.Rows - 1
If Val(gridtop.TextMatrix(fila, 7)) <> 0 Then
    pslistatop100.AddNew
    pslistatop100!top_numfac = pub_numfac
    pslistatop100!top_sede = Left(tsede.Text, 2)
    pslistatop100!top_Codigo = Trim(gridtop.TextMatrix(fila, 1))
    pslistatop100!top_Descripcion = Trim(gridtop.TextMatrix(fila, 2))
    pslistatop100!top_unidad = Trim(gridtop.TextMatrix(fila, 3))
    pslistatop100!top_stock = Val(gridtop.TextMatrix(fila, 4))
    pslistatop100!top_venta = Val(gridtop.TextMatrix(fila, 5))
    pslistatop100!top_SemVta = Val(gridtop.TextMatrix(fila, 6))
    pslistatop100!top_cantidad = Val(gridtop.TextMatrix(fila, 7))
    pslistatop100!top_cantidad_ult = Val(gridtop.TextMatrix(fila, 7))
    pslistatop100!top_frec = Trim(gridtop.TextMatrix(fila, 8))
    pslistatop100!top_NTopV = Val(gridtop.TextMatrix(fila, 0))
    pslistatop100!top_comentario = Trim(gridtop.TextMatrix(fila, 14))
    pslistatop100!top_NTopG = 0
    pslistatop100!top_estado = "C"
    pslistatop100!top_fechahora = Format(LK_FECHA_DIA, "dd/mm/yyyy") & " " & Format(Now, "hh:mm:ss")
    
    pslistatop100!top_usuario = LK_CODUSU
    pslistatop100.Update
End If
Next fila
con_llave.Close
pasa_cabeza

End Sub

Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
CONEXION_GEN
pasa_cabeza
Cabe_compras
pub_cadena = "SELECT * FROM [@SYP_SEDE] AS TABSEDES  where Code = '" & LK_CODCIA_ASOC & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  MsgBox "El Usuario no tiene Asignado a ninguna Sede, No procede."
  End
End If
tsede.Text = X!code & " - " & X!Name

pub_cadena = "SELECT TOP 1 * FROM ortt ORDER BY RateDate desc"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  LK_FECHA_DIA = Date
Else
  LK_FECHA_DIA = X!RateDate '- 1
End If
tfechaultima.Text = Format(LK_FECHA_DIA, "dd/mm/yyyy")
lblcodusu.Caption = LK_CODUSU
Cmbcias.Visible = False
CmbNumUlt.Visible = False
lbsede.Visible = False
lultimo.Visible = False
If LK_CODCIA_ASOC = "99" Then
lbsede.Visible = True
lultimo.Visible = True
CmbNumUlt.Visible = True
Cmbcias.Visible = True
Cmbcias.Clear
Cmbcias.AddItem "01"
Cmbcias.AddItem "02"
Cmbcias.AddItem "03"
Cmbcias.AddItem "04"
Cmbcias.AddItem "05"
Cmbcias.AddItem "06"
Cmbcias.AddItem "07"
Cmbcias.AddItem "08"
Cmbcias.AddItem "09"
Cmbcias.AddItem "10"
End If
waddPro = ""
End Sub

Public Sub pasa_cabeza()
gridtop.Cols = 15
gridtop.Rows = 1
gridtop.RowHeight(0) = 285
gridtop.ColWidth(0) = 450 ' TOP N Vta
gridtop.ColWidth(1) = 900 '
gridtop.ColWidth(2) = 2800
gridtop.ColWidth(3) = 600
gridtop.ColWidth(4) = 900
gridtop.ColWidth(5) = 900
gridtop.ColWidth(6) = 900
gridtop.ColWidth(7) = 900
gridtop.ColWidth(8) = 600
gridtop.ColWidth(9) = 0
gridtop.ColWidth(10) = 0
'gridtop.ColWidth(11) = 600
'gridtop.ColWidth(12) = 1500
'gridtop.ColWidth(13) = 600
gridtop.ColWidth(11) = 0
gridtop.ColWidth(12) = 0
gridtop.ColWidth(13) = 0
gridtop.ColWidth(14) = 2200
gridtop.TextMatrix(0, 0) = "Top"
gridtop.TextMatrix(0, 1) = "Codigo"
gridtop.TextMatrix(0, 2) = "Descripción"
gridtop.TextMatrix(0, 3) = "Unidad"
gridtop.TextMatrix(0, 4) = "Stock"
gridtop.TextMatrix(0, 5) = "VtasCant"
gridtop.TextMatrix(0, 6) = "SemVta"
gridtop.TextMatrix(0, 7) = "Cnt.Suger"
gridtop.TextMatrix(0, 8) = "Frec"
gridtop.TextMatrix(0, 9) = "TopG"
gridtop.TextMatrix(0, 10) = "Cnt.Suger_Ult"
gridtop.TextMatrix(0, 11) = "Est"
gridtop.TextMatrix(0, 12) = "FechaH"
gridtop.TextMatrix(0, 13) = "Usuario"
gridtop.TextMatrix(0, 14) = "Comentario"


textovar.Visible = False
End Sub

Private Sub gridtop_EnterCell()
If gridtop.Visible = False Then Exit Sub
If filagrid <> gridtop.Row Then
Dim ps_liscomp As rdoResultset
Cabe_compras
pub_cadena = "select  * from  Abra_UltimasComprasItem where ItemCode ='" & Trim(gridtop.TextMatrix(gridtop.Row, 1)) & "' AND IDsede = '" & LK_CODCIA_ASOC & "' order by FechaFactProveedor  desc"
Set ps_liscomp = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until ps_liscomp.EOF
  gridcompras.Rows = gridcompras.Rows + 1
  gridcompras.RowHeight(gridcompras.Rows - 1) = 275
  gridcompras.TextMatrix(gridcompras.Rows - 1, 0) = Nulo_Valors(ps_liscomp!FechaOrdenCompra)
  gridcompras.TextMatrix(gridcompras.Rows - 1, 1) = Nulo_Valors(ps_liscomp!FechaFactProveedor)
  gridcompras.TextMatrix(gridcompras.Rows - 1, 2) = Nulo_Valors(ps_liscomp!DocComReferencia)
  gridcompras.TextMatrix(gridcompras.Rows - 1, 3) = Nulo_Valors(ps_liscomp!DocFactReferencia)
  gridcompras.TextMatrix(gridcompras.Rows - 1, 4) = Nulo_Valors(ps_liscomp(4))
  gridcompras.TextMatrix(gridcompras.Rows - 1, 5) = ps_liscomp!UniMedida
  gridcompras.TextMatrix(gridcompras.Rows - 1, 6) = ps_liscomp!Cantidad
  gridcompras.TextMatrix(gridcompras.Rows - 1, 7) = ps_liscomp!Proveedor
  ps_liscomp.MoveNext
Loop


'select  * from  Abra_UltimasComprasItem where ItemCode ='AAA004' AND IDsede = '01'

End If
End Sub

Private Sub gridtop_GotFocus()
filagrid = gridtop.Row
End Sub

Private Sub gridtop_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 And (gridtop.Col = 7 Or gridtop.Col = 14) Then
    If gridtop.TextMatrix(gridtop.Row, 11) <> "A" Then
       MsgBox "Registro Cerrado.", 48
       Exit Sub
    End If
    textovar.Left = gridtop.Left + gridtop.CellLeft
    textovar.Width = gridtop.CellWidth
    textovar.Height = gridtop.CellHeight
    textovar.Top = gridtop.Top + gridtop.CellTop
    textovar.Text = gridtop.TextMatrix(gridtop.Row, gridtop.Col)
    textovar.Visible = True
    Azul textovar, textovar
    textovar.SetFocus
End If

End Sub

Private Sub gridtop_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 46 And gridtop.Col = 7 Then
gridtop.TextMatrix(gridtop.Row, 7) = "0"
End If

End Sub

Private Sub textovar_Change()
gridtop.TextMatrix(gridtop.Row, gridtop.Col) = Format(textovar.Text, "0.00")
End Sub

Private Sub textovar_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then Exit Sub

If gridtop.Col = 5 Then
 ' pub_cadena = "Update ITM1 set ITM1.Price = " & Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 5)) & "   FROM ITM1, OPLN WHERE ITM1.ItemCode = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) & "' AND  (ITM1.PriceList =  OPLN.ListNum)  AND  (OPLN.U_SYP_MON = 'US$' AND OPLN.U_SYP_TIPO = 'PM' AND OPLN.U_SYP_SEDE = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 12)) & "')"
 'CN.Execute pub_cadena
End If

If gridtop.Col = 4 Then
 ' pub_cadena = "Update ITM1 set ITM1.Price = " & Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 4)) & "   FROM ITM1, OPLN WHERE ITM1.ItemCode = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) & "' AND  (ITM1.PriceList =  OPLN.ListNum)  AND  (OPLN.U_SYP_MON = 'US$' AND OPLN.U_SYP_TIPO = 'PV' AND OPLN.U_SYP_SEDE = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 12)) & "')"
 'CN.Execute pub_cadena
End If
textovar.Visible = False
If gridtop.Rows = gridtop.Row + 1 Then
Else
  gridtop.Row = gridtop.Row + 1
End If
gridtop.SetFocus


End Sub

Private Sub textovar_LostFocus()
textovar.Visible = False
End Sub


Public Sub Cabe_compras()
gridcompras.Cols = 8
gridcompras.Rows = 1
gridcompras.ColWidth(0) = 1000
gridcompras.ColWidth(1) = 1000 '
gridcompras.ColWidth(2) = 900
gridcompras.ColWidth(3) = 900
gridcompras.ColWidth(4) = 1200
gridcompras.ColWidth(5) = 900
gridcompras.ColWidth(6) = 1000
gridcompras.ColWidth(7) = 2300

gridcompras.TextMatrix(0, 0) = "Fec.O/Compra"
gridcompras.TextMatrix(0, 1) = "Fe.FactProv"
gridcompras.TextMatrix(0, 2) = "DocComRefe"
gridcompras.TextMatrix(0, 3) = "DocFactRef"
gridcompras.TextMatrix(0, 4) = "N.Comprobante"
gridcompras.TextMatrix(0, 5) = "Unidad"
gridcompras.TextMatrix(0, 6) = "Cantidad"
gridcompras.TextMatrix(0, 7) = "Proveedor"


End Sub
