VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.ocx"
Begin VB.Form Frmdoubleblack 
   Caption         =   "Double Black"
   ClientHeight    =   9270
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   19380
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9270
   ScaleWidth      =   19380
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame Frame5 
      Height          =   4815
      Left            =   16800
      TabIndex        =   18
      Top             =   960
      Width           =   2535
      Begin VB.ListBox List1 
         Height          =   1815
         Left            =   120
         TabIndex        =   36
         Top             =   2400
         Visible         =   0   'False
         Width           =   2295
      End
      Begin VB.CommandButton Command2 
         Caption         =   "Ver Excel"
         Height          =   315
         Left            =   960
         TabIndex        =   35
         Top             =   4320
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Agregar Producto a Lista :"
         Height          =   315
         Left            =   240
         TabIndex        =   34
         Top             =   2040
         Visible         =   0   'False
         Width           =   2055
      End
      Begin VB.TextBox m_ValorINV 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   29
         Text            =   "0.00"
         Top             =   1200
         Width           =   1335
      End
      Begin VB.TextBox m_ValorTN 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   28
         Text            =   "0.00"
         Top             =   720
         Width           =   1335
      End
      Begin VB.TextBox m_NP 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   1080
         Locked          =   -1  'True
         TabIndex        =   27
         Text            =   "0.00"
         Top             =   240
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "Frmdoubleblack.frx":0000
         TabIndex        =   24
         Top             =   240
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Index           =   1
         Left            =   120
         OleObjectBlob   =   "Frmdoubleblack.frx":0074
         TabIndex        =   25
         Top             =   720
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   255
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "Frmdoubleblack.frx":00E6
         TabIndex        =   26
         Top             =   1200
         Width           =   975
      End
   End
   Begin VB.Frame Frame4 
      Caption         =   "Ofrecer a Clientes:"
      Height          =   3495
      Left            =   10440
      TabIndex        =   3
      Top             =   5760
      Width           =   8895
      Begin VB.CommandButton Command3 
         Caption         =   "Compran Medidias Similares: "
         Height          =   255
         Left            =   1560
         TabIndex        =   37
         Top             =   120
         Width           =   2415
      End
      Begin MSFlexGridLib.MSFlexGrid GridAl 
         Height          =   2895
         Left            =   120
         TabIndex        =   33
         Top             =   480
         Width           =   8655
         _ExtentX        =   15266
         _ExtentY        =   5106
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedCols       =   0
         BackColorFixed  =   4210688
         ForeColorFixed  =   16777215
         GridColorFixed  =   12961418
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
   Begin VB.Frame Frame3 
      Caption         =   "Opciones para Translados : "
      Height          =   3495
      Left            =   0
      TabIndex        =   2
      Top             =   5760
      Width           =   10335
      Begin MSFlexGridLib.MSFlexGrid GridTra 
         Height          =   3135
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   10095
         _ExtentX        =   17806
         _ExtentY        =   5530
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedCols       =   0
         BackColorFixed  =   4210688
         ForeColorFixed  =   16777215
         GridColorFixed  =   12961418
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
   Begin VB.Frame Frame1 
      Caption         =   "Parametros : "
      Height          =   975
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   18735
      Begin VB.TextBox t_codigo 
         Enabled         =   0   'False
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   350
         Left            =   6600
         Locked          =   -1  'True
         TabIndex        =   39
         Top             =   480
         Width           =   1095
      End
      Begin VB.CheckBox ChkPro 
         Caption         =   "Codigo"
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
         Left            =   6600
         TabIndex        =   38
         Top             =   240
         Width           =   1095
      End
      Begin VB.CheckBox CheExcel 
         Caption         =   "Excel"
         Height          =   255
         Left            =   17880
         TabIndex        =   32
         Top             =   360
         Width           =   735
      End
      Begin ACTIVESKINLibCtl.SkinLabel lblMsgF 
         Height          =   255
         Left            =   8040
         OleObjectBlob   =   "Frmdoubleblack.frx":0160
         TabIndex        =   31
         Top             =   645
         Width           =   2895
      End
      Begin VB.ComboBox cmbSede 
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
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   4
         Top             =   480
         Width           =   3015
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   495
         Index           =   2
         Left            =   7800
         OleObjectBlob   =   "Frmdoubleblack.frx":01C2
         TabIndex        =   22
         Top             =   240
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "Frmdoubleblack.frx":0244
         TabIndex        =   20
         Top             =   240
         Width           =   495
      End
      Begin VB.ComboBox CmdLinea 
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
         Left            =   3240
         Style           =   2  'Dropdown List
         TabIndex        =   19
         Top             =   480
         Width           =   3135
      End
      Begin VB.CommandButton CmdMostrar 
         Caption         =   "Mostrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   570
         Left            =   16200
         TabIndex        =   15
         Top             =   200
         Width           =   1575
      End
      Begin VB.CheckBox ChkNNI5 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   15600
         TabIndex        =   14
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNI4 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   15000
         TabIndex        =   13
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNI3 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   14400
         TabIndex        =   12
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNI2 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C0C0&
         Height          =   255
         Left            =   13800
         TabIndex        =   11
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNI1 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   13200
         TabIndex        =   10
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNR5 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   11400
         TabIndex        =   9
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNR4 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000C0&
         Height          =   255
         Left            =   10800
         TabIndex        =   8
         Top             =   360
         Value           =   1  'Checked
         Width           =   495
      End
      Begin VB.CheckBox ChkNNR3 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   10200
         TabIndex        =   7
         Top             =   360
         Width           =   495
      End
      Begin VB.CheckBox ChkNNR2 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H0000C0C0&
         Height          =   255
         Left            =   9600
         TabIndex        =   6
         Top             =   360
         Width           =   495
      End
      Begin VB.CheckBox ChkNNR1 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   14.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00008000&
         Height          =   255
         Left            =   9000
         TabIndex        =   5
         Top             =   360
         Width           =   495
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   1
         Left            =   3240
         OleObjectBlob   =   "Frmdoubleblack.frx":02AC
         TabIndex        =   21
         Top             =   240
         Width           =   495
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   375
         Index           =   3
         Left            =   12000
         OleObjectBlob   =   "Frmdoubleblack.frx":0316
         TabIndex        =   23
         Top             =   240
         Width           =   1095
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Productos No Rotativos :"
      Height          =   4815
      Left            =   120
      TabIndex        =   1
      Top             =   960
      Width           =   16575
      Begin MSComctlLib.ProgressBar pb 
         Height          =   255
         Left            =   4920
         TabIndex        =   40
         Top             =   2160
         Visible         =   0   'False
         Width           =   6255
         _ExtentX        =   11033
         _ExtentY        =   450
         _Version        =   393216
         Appearance      =   0
      End
      Begin MSFlexGridLib.MSFlexGrid GridProd 
         Height          =   4335
         Left            =   120
         TabIndex        =   16
         Top             =   360
         Width           =   16335
         _ExtentX        =   28813
         _ExtentY        =   7646
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedCols       =   0
         BackColorFixed  =   4210688
         ForeColorFixed  =   16777215
         GridColorFixed  =   12961418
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
      Begin MSFlexGridLib.MSFlexGrid GridO 
         Height          =   4335
         Left            =   120
         TabIndex        =   30
         Top             =   240
         Width           =   16335
         _ExtentX        =   28813
         _ExtentY        =   7646
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedRows       =   0
         FixedCols       =   0
         BackColor       =   32768
         BackColorFixed  =   32768
         ForeColorFixed  =   16777215
         GridColorFixed  =   12961418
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
Attribute VB_Name = "Frmdoubleblack"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Check1_Click()

End Sub

Private Sub ChkPro_Click()
t_codigo.Text = ""
If ChkPro.Value = 1 Then
    t_codigo.Locked = False
    t_codigo.Enabled = True
    ChkNNR1.Value = 1
    ChkNNR2.Value = 1
    ChkNNR3.Value = 1
    ChkNNR4.Value = 1
    ChkNNR5.Value = 1
    ChkNNI1.Value = 1
    ChkNNI2.Value = 1
    ChkNNI3.Value = 1
    ChkNNI4.Value = 1
    ChkNNI5.Value = 1
    Azul t_codigo, t_codigo
Else
    t_codigo.Enabled = False
    t_codigo.Locked = True
End If
End Sub

Private Sub CmdMostrar_Click()
Dim WCANTIXI As Currency
Dim MsgF As String
Dim ws_sumav As Currency
Dim ws_sumatn As Currency
Dim CadeN1  As String
Dim CadeN2  As String
Dim subline As String
Dim wrsoco As rdoResultset
'********************
Dim wcodprod As String
Dim ValorxSem As Currency
Dim wcosuni  As Currency
Dim xl As Object
Dim wsfile1
Dim efil As Integer
Dim wcia As String
If CheExcel.Value = 1 Then
Screen.MousePointer = 13
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open PUB_RUTAFP & "FotoProducto\ProductoNR.xlsx"
Screen.MousePointer = 0

End If

GridTra.Cols = 1
GridTra.Clear
GridTra.Rows = 10
MsgF = ""
GridProd.Visible = False
DoEvents
subline = ""
CadeN1 = "(1,2,3,4,5)"
CadeN2 = "(1,2,3,4,5)"
wsede = ""
wcodprod = ""

If Val(Trim(Right(cmbSede.Text, 4))) <> -1 Then
  wsede = " and frep.sede in ('" & Trim(Right(cmbSede.Text, 4)) & "')"
End If

If ChkNNR1.Value = 1 Or ChkNNR2.Value = 1 Or ChkNNR3.Value = 1 Or ChkNNR4.Value = 1 Or ChkNNR5.Value = 1 Then
    CadeN1 = "("
    If ChkNNR1.Value = 1 Then CadeN1 = CadeN1 + "1,": MsgF = MsgF + "15, "
    If ChkNNR2.Value = 1 Then CadeN1 = CadeN1 + "2,": MsgF = MsgF + "45, "
    If ChkNNR3.Value = 1 Then CadeN1 = CadeN1 + "3,": MsgF = MsgF + "60, "
    If ChkNNR4.Value = 1 Then CadeN1 = CadeN1 + "4,": MsgF = MsgF + "90, "
    If ChkNNR5.Value = 1 Then CadeN1 = CadeN1 + "5,": MsgF = MsgF + ">90 "
    CadeN1 = Left(Trim(CadeN1), Len(CadeN1) - 1) + ")"
End If
If ChkNNI1.Value = 1 Or ChkNNI2.Value = 1 Or ChkNNI3.Value = 1 Or ChkNNI4.Value = 1 Or ChkNNI5.Value = 1 Then
    CadeN2 = "("
    If ChkNNI1.Value = 1 Then CadeN2 = CadeN2 + "1,"
    If ChkNNI2.Value = 1 Then CadeN2 = CadeN2 + "2,"
    If ChkNNI3.Value = 1 Then CadeN2 = CadeN2 + "3,"
    If ChkNNI4.Value = 1 Then CadeN2 = CadeN2 + "4,"
    If ChkNNI5.Value = 1 Then CadeN2 = CadeN2 + "5,"
    CadeN2 = Left(Trim(CadeN2), Len(CadeN2) - 1) + ")"
End If

lblMsgF.Caption = "Analisis a " & MsgF & "Dias"

If ChkPro.Value = 1 Then
    pub_cadena = "select  * from ABRA_STOCK_ARTI_LOGISTICO where  ItemCode = '" & Trim(t_codigo.Text) & "'"
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If X.EOF Then
       MsgBox "Codigo Ingresado, No Existe!! Verificar ", 48, "No Existe."
      Exit Sub
    End If
    CmdLinea.ListIndex = 0
    wcodprod = " and frep.itemcode in ('" & Trim(t_codigo.Text) & "') "
End If
If Val(Right(CmdLinea.Text, 8)) <> -1 Then
   subline = " and SubD.code = " & Val(Right(CmdLinea.Text, 8)) & ""
End If




pub_cadena = "select  * from bdatos.t_FrecNR freP , B1H_CSPS.ABRA_STOCK_ARTI_LOGISTICO Prod , B1H_CSPS.""@SYP_SUBDIVI"" " & _
" SubD , B1H_CSPS.ABRA_SEDE_FOTOPROD NSede where (NSede.CodSEDE = frep.sede) and to_varchar(frep.itemcode) = to_varchar(Prod.itemcode) and  " & _
            " to_varchar(frep.sede) = to_varchar(Prod.Sede)  and  " & _
            " Prod.u_syp_subdivi = SubD.code  " & _
            " and frep.nivelnr in " & CadeN1 & " and frep.nivelRV in " & CadeN2 & " " & _
            " " & wsede & " and frep.itemcode <> 'AIA222' " & subline & " " & wcodprod & "  order by SubD.Name ,NSede.SedOrden  "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
pb.Visible = True
DoEvents
If Not X.EOF Then
  pb.Min = 1
  pb.Max = X.RowCount + 1
  pb.Value = 1
End If
GridProd.Rows = 1
fila = 0
ws_sumav = 0
ws_sumatn = 0
    
Do Until X.EOF
    pb.Value = pb.Value + 1
    GridProd.Rows = GridProd.Rows + 1
    fila = fila + 1
    GridProd.RowHeight(GridProd.Rows - 1) = 320
    If Val(X!nivelnr) = 4 Then
        GridProd.Row = GridProd.Rows - 1
        GridProd.Col = 9
        GridProd.CellForeColor = QBColor(12)
        GridProd.CellFontBold = True
        
    End If
    If Val(X!nivelnr) = 5 Then
        GridProd.Row = GridProd.Rows - 1
        GridProd.Col = 9
        GridProd.CellBackColor = QBColor(7)
        GridProd.CellForeColor = QBColor(0)
        GridProd.CellFontBold = True
        
    End If
    GridProd.TextMatrix(GridProd.Rows - 1, 0) = Trim(X!DesSede)
    GridProd.TextMatrix(GridProd.Rows - 1, 1) = Trim(X!Name)
    GridProd.TextMatrix(GridProd.Rows - 1, 2) = Trim(X!Itemcode)
    GridProd.TextMatrix(GridProd.Rows - 1, 3) = Trim(X!ItemName)
    GridProd.TextMatrix(GridProd.Rows - 1, 4) = "--"
    GridProd.TextMatrix(GridProd.Rows - 1, 5) = Format(Val(X!STOCK), "##,##0.00")
    GridProd.TextMatrix(GridProd.Rows - 1, 6) = Format((Val(X!STOCK) * Val(X!SWeight1)) / 1000, "##,##0.00")
    GridProd.TextMatrix(GridProd.Rows - 1, 7) = Format(Val(X!STOCK) * Val(X!AVGPRICE), "##,##0.00")
    GridProd.TextMatrix(GridProd.Rows - 1, 8) = Format(X!ultdnr, "0") & "/" & Format(X!dpronr, "0")
    GridProd.TextMatrix(GridProd.Rows - 1, 9) = Val(X!nivelnr)
    GridProd.TextMatrix(GridProd.Rows - 1, 10) = Format(X!fechaUV, "dd/mm/yyyy")
    GridProd.TextMatrix(GridProd.Rows - 1, 11) = Format(Val(X!cantidadUC), "##,##0.00")
    GridProd.TextMatrix(GridProd.Rows - 1, 12) = Format(X!fechaUC, "dd/mm/yyyy")
    GridProd.TextMatrix(GridProd.Rows - 1, 13) = Val(X!nivelrv)
    
    GridProd.TextMatrix(GridProd.Rows - 1, 14) = Trim(X!sede)
    GridProd.TextMatrix(GridProd.Rows - 1, 15) = Val(X!STOCK) * Val(X!AVGPRICE)
    GridProd.TextMatrix(GridProd.Rows - 1, 16) = X!fechaUV
    GridProd.TextMatrix(GridProd.Rows - 1, 17) = X!U_SYP_CLASE
    WCANTIXI = 0
 '     pub_cadena = " select  SUM(cantidad) as cantOC from vwu_Abra_OC_Pendientes where sede = '" & Trim(X!sede) & "' and itemcode = '" & Trim(X!Itemcode) & "'"
    pub_cadena = " select  SUM(cantidad) as cantOC from vwu_Abra_OC_Pendientes where sede in ('06','05','04','03','01','02','09','10', '13') and itemcode = '" & Trim(X!Itemcode) & "'"
    Set wrsoco = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If Not wrsoco.EOF Then
      WCANTIXI = Val(Nulo_Valor0(wrsoco!cantOC))
      If WCANTIXI <> 0 Then
           GridProd.TextMatrix(GridProd.Rows - 1, 18) = Format(WCANTIXI, "#,##0.00")
      End If
    End If
    pub_cadena = "select  SUM(CANTIDAD) AS CANTTRNS from vwu_Abra_Transf_Pendientes WHERE sede in ('06','05','04','03','01','02','09','10', '13') and itemcode = '" & Trim(X!Itemcode) & "'"
    Set wrsoco = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If Not wrsoco.EOF Then
       WCANTIXI = Val(Nulo_Valor0(wrsoco!CANTTRNS))
      If WCANTIXI <> 0 Then
           GridProd.TextMatrix(GridProd.Rows - 1, 19) = Format(WCANTIXI, "#,##0.00")
      End If
    End If
    
    
    ws_sumav = ws_sumav + (Val(X!STOCK) * Val(X!AVGPRICE))
    ws_sumatn = ws_sumatn + ((Val(X!STOCK) * Val(X!SWeight1)) / 1000)
    If CheExcel.Value = 1 Then
    xl.Cells(GridProd.Rows - 1 + 2, 1) = GridProd.TextMatrix(GridProd.Rows - 1, 0)
    xl.Cells(GridProd.Rows - 1 + 2, 2) = GridProd.TextMatrix(GridProd.Rows - 1, 1)
    xl.Cells(GridProd.Rows - 1 + 2, 3) = GridProd.TextMatrix(GridProd.Rows - 1, 2)
    xl.Cells(GridProd.Rows - 1 + 2, 4) = GridProd.TextMatrix(GridProd.Rows - 1, 3)
    xl.Cells(GridProd.Rows - 1 + 2, 5) = GridProd.TextMatrix(GridProd.Rows - 1, 4)
    xl.Cells(GridProd.Rows - 1 + 2, 6) = GridProd.TextMatrix(GridProd.Rows - 1, 5)
    xl.Cells(GridProd.Rows - 1 + 2, 7) = GridProd.TextMatrix(GridProd.Rows - 1, 6)
    xl.Cells(GridProd.Rows - 1 + 2, 8) = GridProd.TextMatrix(GridProd.Rows - 1, 7)
    xl.Cells(GridProd.Rows - 1 + 2, 9) = GridProd.TextMatrix(GridProd.Rows - 1, 8)
    xl.Cells(GridProd.Rows - 1 + 2, 10) = GridProd.TextMatrix(GridProd.Rows - 1, 9)
    xl.Cells(GridProd.Rows - 1 + 2, 11) = GridProd.TextMatrix(GridProd.Rows - 1, 10)
    xl.Cells(GridProd.Rows - 1 + 2, 12) = GridProd.TextMatrix(GridProd.Rows - 1, 11)
    xl.Cells(GridProd.Rows - 1 + 2, 13) = GridProd.TextMatrix(GridProd.Rows - 1, 12)
    xl.Cells(GridProd.Rows - 1 + 2, 14) = GridProd.TextMatrix(GridProd.Rows - 1, 13)
    xl.Cells(GridProd.Rows - 1 + 2, 15) = GridProd.TextMatrix(GridProd.Rows - 1, 14)
    xl.Cells(GridProd.Rows - 1 + 2, 16) = GridProd.TextMatrix(GridProd.Rows - 1, 15)
    xl.Cells(GridProd.Rows - 1 + 2, 17) = GridProd.TextMatrix(GridProd.Rows - 1, 16)
    End If
    
X.MoveNext
Loop
Me.m_NP.Text = Format(fila, "##,##0")
Me.m_ValorTN.Text = Format(ws_sumatn, "##,##0.00")
Me.m_ValorINV.Text = Format(ws_sumav, "##,##0.00")
If CheExcel.Value = 1 Then
    xl.DisplayAlerts = False
    xl.Application.Visible = True
    Set xl = Nothing
    Screen.MousePointer = 0
    DoEvents
End If

pb.Visible = False
GridProd.Visible = True
DoEvents



End Sub

Private Sub CmdOrden_Click(Index As Integer)
GridProd.Visible = False
If Index = 0 Then
GridProd.Col = 15
GridProd.Sort = flexSortNumericDescending
GridProd.Refresh
Else
GridProd.Col = 1
GridProd.Sort = flexSortStringAscending
End If
GridProd.Visible = True
End Sub

Private Sub Command3_Click()
Dim wdni  As String
Dim rsdetvta  As rdoResultset
Dim rFecha  As Date
rFecha = Format(Now - 60, "dd/mm/yyyy")
GridAl.Visible = False
DoEvents
GridAl.Clear
GridAl.RowHeight(0) = 350
GridAl.Cols = 13
GridAl.Rows = 1

GridAl.ColWidth(0) = 400
GridAl.ColWidth(1) = 800
GridAl.ColWidth(2) = 2300
GridAl.ColWidth(3) = 700
GridAl.ColWidth(4) = 900
GridAl.ColWidth(5) = 2500
GridAl.ColWidth(6) = 0
GridAl.ColWidth(7) = 0
GridAl.ColWidth(8) = 0
GridAl.ColWidth(9) = 0
GridAl.ColWidth(10) = 900
GridAl.ColWidth(11) = 900
GridAl.ColWidth(12) = 1800

GridAl.TextMatrix(0, 0) = "Sede"
GridAl.TextMatrix(0, 1) = "Codigo"
GridAl.TextMatrix(0, 2) = "Producto"
GridAl.TextMatrix(0, 3) = "Cantidad"
GridAl.TextMatrix(0, 4) = "CodClient"
GridAl.TextMatrix(0, 5) = "Cliente"
GridAl.TextMatrix(0, 10) = "Fec.UVta"
GridAl.TextMatrix(0, 11) = "Cantid"
GridAl.TextMatrix(0, 12) = "Asesora"



'  pub_cadena = "select    count (distinct logo.CardCode)  as canticli from LogOperaciones_3A logO , OITM art  where  (logO.ItemCode =  art.ItemCode) and  logo.DocDate >= '" & Format(rFecha, "dd/mm/yyyy") & "'  and logO.Sede = '" & Trim(X!CODE) & "' and art.U_SYP_CLASE = " & codClase & " and  logo.itemcode <> '" & Trim(codpro) & "'  "
'  Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'  If Not rs_Promed.EOF Then
'      GridTra.TextMatrix(10, GridTra.Cols - 1) = Format(rs_Promed!canticli, "0")
'  End If

pub_cadena = " select top 20 * from ( select distinct logo.sede, logo.CardCode, logo.CardName ,logo.ItemCode, LOGO.Dscription  , SUM(logo.Quantity) as Cantid from LogOperaciones_3A logO , OITM art  where " & _
" (logO.ItemCode =  art.ItemCode) and  logo.DocDate >= '" & Format(rFecha, "dd/mm/yyyy") & "' and logO.itemcode  like  '" & Left(Trim(GridProd.TextMatrix(GridProd.Row, 2)), 3) & "%'  and logO.Sede = '" & Trim(GridProd.TextMatrix(GridProd.Row, 14)) & "' " & _
" and art.U_SYP_CLASE = " & Val(GridProd.TextMatrix(GridProd.Row, 17)) & "  GROUP BY  logo.sede, logo.CardCode, logo.CardName ,logo.ItemCode,  LOGO.Dscription)  t1 ORDER BY t1.Cantid  DESC  "
  Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
  Do Until X.EOF
        GridAl.Rows = GridAl.Rows + 1
        GridAl.RowHeight(GridAl.Rows - 1) = 300
        GridAl.TextMatrix(GridAl.Rows - 1, 0) = Trim(X!sede)
        GridAl.TextMatrix(GridAl.Rows - 1, 1) = Trim(X!Itemcode)
        GridAl.TextMatrix(GridAl.Rows - 1, 2) = Trim(X!Dscription)
        GridAl.TextMatrix(GridAl.Rows - 1, 3) = Format(Val(X!Cantid), "#,##0")
        GridAl.TextMatrix(GridAl.Rows - 1, 4) = Trim(X!cardcode)
        GridAl.TextMatrix(GridAl.Rows - 1, 5) = Trim(Nulo_Valors(X!CardName))
        If Trim(GridProd.TextMatrix(GridProd.Row, 2)) = Trim(X!Itemcode) Then
           GridAl.Col = 2
           GridAl.Row = GridAl.Rows - 1
           GridAl.CellForeColor = QBColor(12)
           'GridAl.Col = 3
        End If
        
        pub_cadena = "select  top 1 logO.DocDate , logO.Quantity ,  logO.DniEmpleado  from LogOperaciones_3A logO where  logo.DocDate >= '" & Format(rFecha, "dd/mm/yyyy") & "'   and logO.itemcode   = '" & Trim(X!Itemcode) & "'  and logO.Sede = '" & Trim(X!sede) & "' and  logO.CardCode = '" & Trim(X!cardcode) & " '  order by  logO.Quantity desc "
         Set rsdetvta = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
        If Not rsdetvta.EOF Then
          GridAl.TextMatrix(GridAl.Rows - 1, 10) = Format(rsdetvta!DOCDATE, "dd/mm/yyyy")
          GridAl.TextMatrix(GridAl.Rows - 1, 11) = Format((rsdetvta!Quantity), "#,##0.00")
          wdni = Trim(rsdetvta!DniEmpleado)
        End If
        
        pub_cadena = "SELECT * FROM vwu_Abra_Empleados where NroDocumento =  '" & wdni & "'"
        Set rsdetvta = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
        If Not rsdetvta.EOF Then
          GridAl.TextMatrix(GridAl.Rows - 1, 12) = Trim(Nulo_Valors(rsdetvta!fullname))
        End If
        
        
        
        X.MoveNext
  Loop

GridAl.Visible = True
DoEvents


End Sub

Private Sub Form_Load()
Aplicar_skin Me
CabeceraG

CenterMe Me

GridAl.Cols = 1
GridAl.Rows = 1
GridTra.Rows = 1
GridTra.Cols = 1

cmbSede.Clear
If Loc_TipoAcceso = 2 Then
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code In  ('" & Loc_codcia_asoc & "')  order by orden"
ElseIf Loc_TipoAcceso = 3 Then
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'N'  order by orden"
ElseIf Loc_TipoAcceso = 4 Then
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'S'  order by orden"
Else
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code In ('06','05','04','03','01','02','09','10', '13') order by orden"
cmbSede.AddItem "(Todos)" & String(80, " ") & -1
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
   cmbSede.AddItem UCase(X!Name) & String(80, " ") & X!Code
X.MoveNext
Loop
If cmbSede.ListCount <= 1 Then
  cmbSede.ListIndex = 0
Else
cmbSede.ListIndex = 1
End If


pub_cadena = "select * from [@SYP_SUBDIVI]"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmdLinea.Clear
CmdLinea.AddItem "(Todos)" & String(80, " ") & -1
Do Until X.EOF
   CmdLinea.AddItem UCase(X!Name) & String(80, " ") & X!Code
X.MoveNext
Loop
CmdLinea.ListIndex = 0


End Sub

Private Sub CabeceraG()
Dim i As Integer

GridProd.Cols = 20
GridProd.Rows = 1
GridProd.RowHeight(0) = 350
GridProd.TextMatrix(0, 0) = "Sede"
GridProd.ColWidth(0) = 700
GridProd.TextMatrix(0, 1) = "Linea"
GridProd.ColWidth(1) = 1400
GridProd.TextMatrix(0, 2) = "CodProd"
GridProd.ColWidth(2) = 900
GridProd.TextMatrix(0, 3) = "Descripcion Producto"
GridProd.ColWidth(3) = 2900
GridProd.TextMatrix(0, 4) = "Und"
GridProd.ColWidth(4) = 350
GridProd.TextMatrix(0, 5) = "StkUND"
GridProd.ColWidth(5) = 900
GridProd.TextMatrix(0, 6) = "Stk.TN"
GridProd.ColWidth(6) = 900
GridProd.TextMatrix(0, 7) = "ValorInv"
GridProd.ColWidth(7) = 1000
GridProd.TextMatrix(0, 8) = "D-NR"
GridProd.ColWidth(8) = 800
GridProd.TextMatrix(0, 9) = "Niv-NR"
GridProd.ColWidth(9) = 600
GridProd.TextMatrix(0, 10) = "Fec.UV"
GridProd.ColWidth(10) = 1000
GridProd.TextMatrix(0, 11) = "Cant.UC"
GridProd.ColWidth(11) = 900
GridProd.TextMatrix(0, 12) = "Fec.UC"
GridProd.ColWidth(12) = 1000
GridProd.TextMatrix(0, 13) = "Niv-INNR"
GridProd.ColWidth(13) = 800
GridProd.TextMatrix(0, 14) = "Cod Sede"
GridProd.ColWidth(14) = 0
GridProd.TextMatrix(0, 15) = "Valor Numeroco del Inv"
GridProd.ColWidth(15) = 0

GridProd.ColWidth(16) = 0
GridProd.ColWidth(17) = 0 ' PARA EL CODIGO U_SYP_CLASE

GridProd.ColWidth(18) = 650 ' PARA EL CODIGO U_SYP_CLASE
GridProd.TextMatrix(0, 18) = "OC Abie"
GridProd.ColWidth(19) = 650 ' PARA EL CODIGO U_SYP_CLASE
GridProd.TextMatrix(0, 19) = "Traf Abie"

GridO.Rows = 2
GridO.Cols = GridProd.Cols
For i = 0 To GridProd.Cols - 1
   GridO.ColWidth(i) = GridProd.ColWidth(i)
Next i
End Sub


Private Sub opcionTra(codpro As String, codSede As String, codClase As Integer)
Dim wcostosede  As Currency
Dim rs_Promed As rdoResultset
Dim promdv As Currency
GridTra.Cols = 1
GridTra.Rows = 12
GridTra.RowHeight(0) = 350
GridTra.TextMatrix(0, 0) = "Sede: "
GridTra.TextMatrix(1, 0) = "Indicador= "
GridTra.TextMatrix(2, 0) = "Tip.Frec ="
GridTra.TextMatrix(3, 0) = "Pro.30d ="
GridTra.TextMatrix(4, 0) = "Stock ="
GridTra.TextMatrix(5, 0) = "St.TN="
GridTra.TextMatrix(6, 0) = "Valor S/.="
GridTra.TextMatrix(7, 0) = "Fec.UV ="
GridTra.TextMatrix(8, 0) = "RotaCada ="
GridTra.TextMatrix(9, 0) = "%UB(20%) ="
GridTra.TextMatrix(10, 0) = "OC Abie="
GridTra.TextMatrix(11, 0) = "Tranf Abie="

wcostosede = 0
If Loc_TipoAcceso = 2 Then
pub_cadena = "select * from ABRA_SEDES where code In  ('" & Loc_codcia_asoc & "')  order by orden"
ElseIf Loc_TipoAcceso = 3 Then
pub_cadena = "select * from ABRA_SEDES where zonaventas = 'N'  order by orden"
ElseIf Loc_TipoAcceso = 4 Then
pub_cadena = "select * from ABRA_SEDES where zonaventas = 'S'  order by orden"
Else
pub_cadena = "select * from ABRA_SEDES where code <> '" & codSede & "' and code in ('06','05','04','03','01','02','09','10','13') order by orden"
End If



Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
  GridTra.Cols = GridTra.Cols + 1
  GridTra.TextMatrix(0, GridTra.Cols - 1) = X!Name
  GridTra.ColWidth(GridTra.Cols - 1) = 1100
  
  GridTra.TextMatrix(1, GridTra.Cols - 1) = ""
  
  pub_cadena = "select  CONVERT(char(2),U_Frecuencia)  Frec , U_NroVecesVenta , CONVERT(char(10),u_promedio) as promdio,  CONVERT(char(5),U_Moneda) codPareto   from [@SYP_TABCOMPRAS] WHERE U_CodigoArticulo = '" & Trim(codpro) & "' and  U_topg = '" & Trim(X!Code) & "'"
  Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
  If Not rs_Promed.EOF Then
    If Trim(rs_Promed!Frec) = "--" Then
    GridTra.TextMatrix(2, GridTra.Cols - 1) = "--"
    Else
     GridTra.TextMatrix(2, GridTra.Cols - 1) = Trim(rs_Promed!Frec) & "(" & rs_Promed!U_NroVecesVenta & ")"
    End If
    promdv = Val(Nulo_Valors(rs_Promed!promdio))
    If Val(promdv) <> 0 Then GridTra.TextMatrix(3, GridTra.Cols - 1) = promdv
  End If
  

  
  
  pub_cadena = "select  * from ABRA_STOCK_ARTI_LOGISTICO where ItemCode = '" & Trim(codpro) & "' AND Sede = '" & Trim(X!Code) & "'"
  Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
  If Not rs_Promed.EOF Then
     If Val(rs_Promed!STOCK) <> 0 Then
        GridTra.TextMatrix(4, GridTra.Cols - 1) = Format(rs_Promed!STOCK, "#,##0.00")
        GridTra.TextMatrix(5, GridTra.Cols - 1) = Format(Format((Val(rs_Promed!STOCK) * Val(rs_Promed!SWeight1)) / 1000, "##,##0.00"), "#,##0.00")
        GridTra.TextMatrix(6, GridTra.Cols - 1) = Format(Val(rs_Promed!AVGPRICE) * Val(rs_Promed!STOCK), "#,##0.00")
        wcostosede = Val(rs_Promed!AVGPRICE)
     End If
  End If
  pub_cadena = "select  * from bdatos.t_FrecNR freP where freP.itemcode =  '" & Trim(codpro) & "' and  freP.sede =   '" & Trim(X!Code) & "' "
  Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
  If Not rs_Promed.EOF Then
     GridTra.TextMatrix(7, GridTra.Cols - 1) = Format(rs_Promed!fechaUV, "dd/mm/yyyy")
     GridTra.TextMatrix(8, GridTra.Cols - 1) = Trim(rs_Promed!dpronr) & " Dia(s)"
  End If
  
    WCANTIXI = 0
    If (Val(GridProd.TextMatrix(GridProd.Row, 18)) + Val(GridProd.TextMatrix(GridProd.Row, 19))) <> 0 Then
        pub_cadena = " select  SUM(cantidad) as cantOC from vwu_Abra_OC_Pendientes where sede = '" & Trim(X!Code) & "' and itemcode = '" & Trim(codpro) & "'"
        Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
        WCANTIXI = 0
        If Not rs_Promed.EOF Then WCANTIXI = Val(Nulo_Valor0(rs_Promed!cantOC))
        If WCANTIXI <> 0 Then
            GridTra.Row = 10
            GridTra.Col = GridTra.Cols - 1
            GridTra.CellForeColor = QBColor(12)
            GridTra.CellFontBold = True
            GridTra.TextMatrix(10, GridTra.Cols - 1) = Format(WCANTIXI, "##,##0.00")
        End If
        
        pub_cadena = "select  SUM(CANTIDAD) AS CANTTRNS from vwu_Abra_Transf_Pendientes WHERE sede = '" & Trim(X!Code) & "' and itemcode = '" & Trim(codpro) & "'"
        Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
        WCANTIXI = 0
        If Not rs_Promed.EOF Then WCANTIXI = WCANTIXI + Val(Nulo_Valor0(rs_Promed!CANTTRNS))
        
        If WCANTIXI <> 0 Then
               GridTra.Row = 11
               GridTra.Col = GridTra.Cols - 1
               GridTra.CellForeColor = QBColor(12)
               GridTra.CellFontBold = True
               GridTra.TextMatrix(11, GridTra.Cols - 1) = Format(WCANTIXI, "##,##0.00")
        End If
        
   End If
  
  If Val(Format(GridTra.TextMatrix(4, GridTra.Cols - 1), "0.00")) <> 0 Or GridTra.TextMatrix(2, GridTra.Cols - 1) <> "--" Then
    pub_cadena = "select  price from ITM1, opln    where  ITM1.PriceList = opln.ListNum and ITM1.ItemCode = '" & Trim(codpro) & "' and  opln.U_SYP_SEDE ='" & Trim(X!Code) & "' and opln.U_SYP_TIPO = 'PV' and ITM1.Currency= 'S/'"
    Set rs_Promed = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    PorUB = 0
    
    If Not rs_Promed.EOF Then
       If (Val(rs_Promed!price) * 0.8) <> 0 Then
         PorUB = ((Val(rs_Promed!price) * 0.8) - wcostosede) / (Val(rs_Promed!price) * 0.8)
       End If
       'wcostosede = 0
       If PorUB <> 0 Then
         GridTra.TextMatrix(9, GridTra.Cols - 1) = Format(PorUB * 100, "0.00") & "%"
       End If
       
    End If
  End If
  X.MoveNext
Loop
GridTra.Cols = GridTra.Cols + 1
GridTra.TextMatrix(0, GridTra.Cols - 1) = codpro
GridTra.ColWidth(GridTra.Cols - 1) = 0
  
  

End Sub

Private Sub GridO_DblClick()
GridProd.Visible = False
Dim TipoOrdenAsc As Integer
Dim TipoOrdenDes As Integer
If GridO.Col = 7 Then
  GridProd.Col = 15 ' orden columna almacenado Valor
ElseIf GridO.Col = 10 Then
  GridProd.Col = 16 ' orden columna almacenado Valor
Else
  GridProd.Col = GridO.Col
End If
If GridProd.Rows > 1 Then
  wfi = 1
Else
  wfi = -1
End If
If wfi = -1 Then
    TipoOrdenAsc = flexSortNumericAscending
    TipoOrdenDes = flexSortNumericDescending
Else
    If IsNumeric(GridProd.TextMatrix(wfi, GridProd.Col)) Then
    TipoOrdenAsc = flexSortNumericAscending
    TipoOrdenDes = flexSortNumericDescending
    Else
    TipoOrdenAsc = flexSortGenericAscending
    TipoOrdenDes = flexSortGenericDescending
    End If
End If
GridO.Row = 1
If Val(GridO.TextMatrix(1, GridO.Col)) = TipoOrdenDes Then
  GridProd.Sort = TipoOrdenAsc
  GridO.TextMatrix(1, GridO.Col) = TipoOrdenAsc
Else
   GridProd.Sort = TipoOrdenDes
   GridO.TextMatrix(1, GridO.Col) = TipoOrdenDes
End If

GridProd.Refresh

'Else
'GridProd.Col = 1
'GridProd.Sort = flexSortStringAscending
'End If
GridProd.Visible = True
GridTra.Cols = 1
GridTra.Clear
GridTra.Rows = 10

End Sub


Private Sub GridProd_EnterCell()
'''ridTra.Refresh
If GridProd.Visible = False Then Exit Sub
If GridTra.Visible = False Then Exit Sub


'If GridTra.Row <= 1 Then Exit Sub
GridAl.Cols = 1
GridAl.Rows = 1

GridTra.Visible = False

DoEvents
'If Loc_TipoAcceso = 1 Then
   opcionTra Trim(GridProd.TextMatrix(GridProd.Row, 2)), Trim(GridProd.TextMatrix(GridProd.Row, 14)), Val(GridProd.TextMatrix(GridProd.Row, 17))
'End If
GridProd.Col = 0:
GridProd.ColSel = GridProd.Cols - 1
GridTra.Visible = True
DoEvents

End Sub

Private Sub GridTra_DblClick()
'GridTra.TextMatrix(0, GridTra.Cols - 1) = codSede
FrmFotoProd.Show
FrmFotoProd.t_codigo.Text = GridTra.TextMatrix(0, GridTra.Cols - 1)
FrmFotoProd.LblProducto.Caption = GridProd.TextMatrix(GridTra.Row, 3)

FrmFotoProd.MostrarFiltroFP

End Sub

Private Sub MSFlexGrid1_Click()

End Sub
