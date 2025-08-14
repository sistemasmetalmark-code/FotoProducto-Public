VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomct2.ocx"
Begin VB.Form FrmMoni 
   Caption         =   "Monitoreo.."
   ClientHeight    =   5100
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   19125
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   5100
   ScaleWidth      =   19125
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      BackColor       =   &H80000000&
      Caption         =   "SALIR"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1365
      Left            =   17880
      Picture         =   "FrmMoni.frx":0000
      Style           =   1  'Graphical
      TabIndex        =   8
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton Command2 
      BackColor       =   &H80000000&
      Caption         =   "PRODUCTO"
      BeginProperty Font 
         Name            =   "MS Serif"
         Size            =   6.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1365
      Left            =   17880
      Picture         =   "FrmMoni.frx":0B5C
      Style           =   1  'Graphical
      TabIndex        =   7
      Top             =   1920
      Width           =   1095
   End
   Begin VB.Timer Timer1 
      Interval        =   3000
      Left            =   16680
      Top             =   120
   End
   Begin MSComCtl2.DTPicker Fecha 
      Height          =   375
      Left            =   6600
      TabIndex        =   1
      Top             =   0
      Width           =   1335
      _ExtentX        =   2355
      _ExtentY        =   661
      _Version        =   393216
      Format          =   121503745
      CurrentDate     =   43097
   End
   Begin VB.ListBox l_lineas 
      Height          =   4560
      Left            =   120
      Style           =   1  'Checkbox
      TabIndex        =   0
      Top             =   240
      Width           =   3495
   End
   Begin MSFlexGridLib.MSFlexGrid GridQuiebre 
      Height          =   4455
      Left            =   3720
      TabIndex        =   6
      Top             =   360
      Width           =   13815
      _ExtentX        =   24368
      _ExtentY        =   7858
      _Version        =   393216
      Rows            =   3
      Cols            =   3
      FixedCols       =   0
      BackColorFixed  =   4210688
      ForeColorFixed  =   16777215
      BackColorBkg    =   16777215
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
   Begin VB.Label LblM 
      Caption         =   "MONITOREANDO..."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00008000&
      Height          =   375
      Left            =   11520
      TabIndex        =   5
      Top             =   120
      Width           =   2895
   End
   Begin VB.Label Label1 
      Caption         =   "Fecha :"
      Height          =   255
      Index           =   2
      Left            =   5880
      TabIndex        =   4
      Top             =   0
      Width           =   615
   End
   Begin VB.Label Label1 
      Caption         =   "Productos Con Quiebre"
      Height          =   255
      Index           =   1
      Left            =   3840
      TabIndex        =   3
      Top             =   0
      Width           =   1695
   End
   Begin VB.Label Label1 
      Caption         =   "Lineas"
      Height          =   255
      Index           =   0
      Left            =   120
      TabIndex        =   2
      Top             =   0
      Width           =   1695
   End
End
Attribute VB_Name = "FrmMoni"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim pub_filtro_Linea As String
Private Sub Form_Load()
CenterMe Me
pub_cadena = "select * from [@SYP_subdivi]"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
l_lineas.Clear
Do Until X.EOF
  l_lineas.AddItem X!Name & String(80, " ") & X!Code
X.MoveNext
Loop
'cade
End Sub

Private Sub Timer1_Timer()
LblM.Visible = Not LblM.Visible
BuscaQ
End Sub

Private Sub BuscaQ()
Dim sxp As rdoResultset
Dim wcountonline As Currency


pub_cadena = "SELECT count(df_fecha) nreg FROM SAP_OWN_Addons.dbo.Z_MOV_DIA where df_fecha=  '" & Format(LK_FECHA_DIA, "dd/mm/yyyy") & "' "
Set sxp = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
If sxp.EOF Then
wcountonline = 0
Else
wcountonline = sxp!nreg
End If
If Val(l_lineas.Tag) = wcountonline Then Exit Sub


pub_cadena = "SELECT * FROM SAP_OWN_Addons.dbo.Z_MOV_DIA where df_fecha=  '" & Format(LK_FECHA_DIA, "dd/mm/yyyy") & "'"
Set sxp = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
If Val(l_lineas.Tag) = 0 Then
 l_lineas.Tag = wcountonline
Else
 sxp.AbsolutePosition = Val(l_lineas.Tag)
 l_lineas.Tag = wcountonline
 sxp.MoveNext
End If

Do Until sxp.EOF
   AnalisisQ LK_FECHA_DIA, sxp!df_itemcode, sxp!df_sede
    'listProd.AddItem sxp!df_sede & " : " & sxp!df_itemcode & " :  " & sxp!df_cantidad
    'pub_cadena = "select  md.df_fecha, md.df_sede, md.df_itemcode , o.itemname ,sv.name  ,  sum(md.df_cantidad) md.df_cantidad  ,  " & _
    '"FROM SAP_OWN_Addons.dbo.Z_MOV_DIA md , oitm o ,abra_sedes s  ,  [@SYP_subdivi] sv where  " & _
    '" md.df_fecha = '" & Format(LK_FECHA_DIA, "dd/mm/yyyy") & "' and o.u_syp_subdivi = sv.code And convert(Char(10), md.Df_ItemCode) = convert(Char(10), o.itemcode)  " & _
    '" COLLATE SQL_Latin1_General_CP1_CI_AS And convert(Char(10), md.Df_Sede) = convert(Char(10), s.code) COLLATE SQL_Latin1_General_CP1_CI_AS group by md.df_fecha, md.df_sede, md.df_itemcode , o.itemname ,sv.name "
    'Set sxp = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
    'Do Until sxp.EOF
    '   listProd.AddItem " 9.00 %" & " --> " & Left(sxp!Name, 20) & " : " & sxp!df_itemcode & " - " & sxp!itemname
    '   sxp.MoveNext
    'Loop
    sxp.MoveNext
Loop
End Sub

Private Sub AnalisisQ(aq_fecha As Date, aq_ItemCode As String, aq_Sede As String)
Dim pqx As rdoResultset
Dim psQuiebre As rdoResultset
Dim wsemanas  As Currency
'pub_cadena = "delete SAP_OWN_Addons.dbo.Z_QuiebresItem where m_fecha = '" & Format(aq_fecha, "dd/mm/yyyy") & "' and m_itemCode= '" & aq_ItemCode & "' and m_sede = '" & aq_Sede & "'"
'Set psQuiebre = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)

pub_cadena = "SELECT distinct df_sede, df_itemcode FROM SAP_OWN_Addons.dbo.Z_MOV_DIA where df_fecha= '" & Format(aq_fecha, "dd/mm/yyyy") & "'  and df_itemcode = '" & aq_ItemCode & "' AND DF_SEDE = '" & aq_Sede & "'"
Set pqx = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
Do Until pqx.EOF
 pub_cadena = " Insert into SAP_OWN_Addons.dbo.Z_QuiebresItem select  '" & Format(aq_fecha, "dd/mm/yyyy") & "' fecha , convert(char(40),oslp.SlpName) SlpName , convert(char(20),clas.Name) Name , " & _
 "   convert(char(20),st.ItemCode) ItemCode ,  convert(char(80),stprom.U_Descripcion) U_Descripcion ," & _
     " convert(char(10), clas.Code) Code ,    Convert(Char(10), oslp.U_SYP_VCOD) u_syp_vcod, " & _
       " ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) as proy  , st.StockNeto , st.AvgPrice , " & _
         " Convert(Char(10), stprom.U_Frecuencia) U_Frecuencia , st.Sede ,  0  porc  from [Abra_Stock_Tipo_Almacen]  as st , " & _
          " [@SYP_TABCOMPRAS] as stprom  ,  oitm, [@SYP_SUBDIVI] clas , oslp where  (clas.Code = oitm.U_SYP_SUBDIVI )  and " & _
          "  (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla)) " & _
           " and oitm.ItemCode = st.ItemCode    and st.ItemCode = stprom.U_CodigoArticulo " & _
              " and st.Sede = stprom.U_topg and  st.U_SYP_TALM = 'LO'  and st.U_Columna  IN ('PR') and stprom.U_Promedio <> 0  and " & _
               " st.Sede  = '" & aq_Sede & "'  and oitm.ItemCode= '" & aq_ItemCode & "'    AND Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0 " & _
               "   then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0  " & _
        " end    >=0  order by Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0 " & _
     " then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))       else 0 end "
    'psQuiebre
    Set psQuiebre = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
'    If psQuiebre.EOF Then Exit Sub
 '   wsemanas = Val(psQuiebre!proy)
   
  pqx.MoveNext
Loop


End Sub

Private Sub FiltroLinea()
Dim i As Integer
pub_filtro_Linea = ""
For i = 0 To l_lineas.ListCount
    pub_filtro_Linea = pub_filtro_Linea & "'" & Trim(Right(l_lineas.Text, 20)) & "',"
Next i
pub_filtro_Linea = "(" & Mid(pub_filtro_Linea, 1, Len(pub_filtro_Linea) - 1) & ")"
End Sub

