VERSION 5.00
Begin VB.Form FrmMercNoRotaGraf 
   BackColor       =   &H00404000&
   Caption         =   "De :"
   ClientHeight    =   8145
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   13215
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8145
   ScaleWidth      =   13215
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton CmdDetRot 
      Caption         =   "Mostrar por Articulo"
      Height          =   495
      Left            =   240
      TabIndex        =   9
      Top             =   4560
      Width           =   1575
   End
   Begin VB.CommandButton CmdMG 
      Caption         =   "Mostrar por Sede"
      Height          =   495
      Left            =   240
      TabIndex        =   7
      Top             =   3960
      Width           =   1575
   End
   Begin VB.ListBox LstSedes 
      Height          =   2310
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   4
      Top             =   1560
      Width           =   2055
   End
   Begin VB.TextBox tHasta 
      Height          =   285
      Left            =   1560
      TabIndex        =   3
      Text            =   "0"
      Top             =   960
      Width           =   375
   End
   Begin VB.TextBox tDe 
      Height          =   285
      Left            =   480
      TabIndex        =   2
      Text            =   "0"
      Top             =   960
      Width           =   375
   End
   Begin VB.OLE OLE2 
      Class           =   "Excel.Sheet.12"
      Height          =   7335
      Left            =   2160
      OleObjectBlob   =   "FrmMercNoRotaGraf.frx":0000
      SourceDoc       =   "C:\Grupoabra\AMR_Det.xlsx"
      TabIndex        =   10
      Top             =   600
      Visible         =   0   'False
      Width           =   10815
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Hasta"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   3
      Left            =   960
      TabIndex        =   8
      Top             =   960
      Width           =   615
   End
   Begin VB.OLE OLE1 
      Class           =   "Excel.Sheet.12"
      Height          =   7215
      Left            =   2160
      OleObjectBlob   =   "FrmMercNoRotaGraf.frx":1841A
      SourceDoc       =   "C:\Grupoabra\AMR.xlsx"
      TabIndex        =   6
      Top             =   720
      Visible         =   0   'False
      Width           =   10815
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Sedes:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   2
      Left            =   0
      TabIndex        =   5
      Top             =   1320
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Nro Veces que han rotado en Vta.:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   435
      Index           =   1
      Left            =   120
      TabIndex        =   1
      Top             =   240
      Width           =   1860
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "De :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   960
      Width           =   735
   End
End
Attribute VB_Name = "FrmMercNoRotaGraf"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmdDetRot_Click()
On Error GoTo sale
Dim ValorxSem As Currency
Dim wcosuni  As Currency
Dim xl As Object
Dim wsfile1
Dim efil As Integer
'If Val(Right(CmbClase.Text, 8)) = 0 Then
'  MsgBox "Selecionar alguna Clase.", 48, "Clase"
'  Exit Sub
'End If
If Val(tDe.Text) > Val(tHasta.Text) Then
  MsgBox " Verificar Parametros de consulta", 48, "Filtro"
  Exit Sub
End If
OLE1.Visible = False
OLE2.Visible = False
DoEvents
Screen.MousePointer = 13
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "C:\Grupoabra\AMR_det.xlsx"
xl.Cells(1, 1) = "RESUMEN DE MERCADERIA DE LOS ULTIMOS 90 DIAS  CON ROTACION DE : " & tDe.Text & " HASTA: " & tHasta.Text
 xl.Cells(2, 1) = "3A S.A. " & Now

xl.Rows("5:1800").Select
xl.Selection.Delete
fila = 4
For efil = 0 To LstSedes.ListCount - 1
  If LstSedes.Selected(efil) = True Then
    
    xl.Cells(fila, 1) = Trim(Left(LstSedes.List(efil), 20))
 pub_cadena = " select T1.ItemCode,ItemName = (select o.ItemName from OITM o where o.ItemCode=T1.ItemCode)" & _
 ",T1.vValorActual,isnull(T2.VIndicador,0) as VIndicador From  (select st.ItemCode ,sum(st.Stock * st.AvgPrice ) as vValorActual " & _
   "from [Abra_Stock_Tipo_Almacen]  as st  , ABRA_SEDES as  cdesede   where    (st.Sede = cdesede.Code)  and cdesede.Code = '" & Trim(Right(LstSedes.List(efil), 10)) & "' group by st.ItemCode) T1 LEFT JOIN " & _
  " (select st.ItemCode ,sum(st.Stock * st.AvgPrice ) as VIndicador    from [Abra_Stock_Tipo_Almacen]  as st , [@SYP_TABCOMPRAS] as stprom  , oitm , ABRA_SEDES as NSed " & _
   "where (NSed.code =st.sede) and oitm.itemcode  = st.ItemCode  and st.ItemCode = stprom.U_CodigoArticulo and " & _
   "st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO'  and ST.ItemCode <> 'PUB0001' AND  st.Sede  = '" & Trim(Right(LstSedes.List(efil), 10)) & "' and " & _
   " (stprom.u_nrovecesventa) >= " & Val(tDe.Text) & "  and (stprom.u_nrovecesventa) < = " & Val(tHasta.Text) & "   " & _
  "group by st.ItemCode ) T2   ON T1.ItemCode = T2.ItemCode order by isnull(T2.VIndicador,0) desc"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
 Do Until X.EOF
    If Nulo_Valor0(X!VIndicador) <> 0 Then
        fila = fila + 1
        xl.Cells(fila, 1) = Trim(Left(LstSedes.List(efil), 20))
        xl.Cells(fila, 2) = Trim(X!Itemcode)
        xl.Cells(fila, 3) = Trim(X!ItemName)
        xl.Cells(fila, 4) = Val(Nulo_Valor0(X!vValorActual))
        xl.Cells(fila, 5) = Val(Nulo_Valor0(X!VIndicador))
    End If
    X.MoveNext
 Loop
 End If
    
Next efil

xl.DisplayAlerts = False
'xl.Application.Visible = True
xl.Workbooks(1).Save
xl.Workbooks(1).Close

Set xl = Nothing
Screen.MousePointer = 0
OLE2.Update
OLE2.Visible = True
DoEvents




sale:



End Sub

Private Sub CmdMG_Click()
On Error GoTo sale
Dim ValorxSem As Currency
Dim wcosuni  As Currency
Dim xl As Object
Dim wsfile1
Dim efil As Integer
'If Val(Right(CmbClase.Text, 8)) = 0 Then
'  MsgBox "Selecionar alguna Clase.", 48, "Clase"
'  Exit Sub
'End If
If Val(tDe.Text) > Val(tHasta.Text) Then
  MsgBox " Verificar Parametros de consulta", 48, "Filtro"
  Exit Sub
End If
OLE1.Visible = False
OLE2.Visible = False
DoEvents
Screen.MousePointer = 13
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "C:\Grupoabra\AMR.xlsx"
xl.Cells(1, 1) = "RESUMEN DE MERCADERIA DE LOS ULTIMOS 90 DIAS CON ROTACION DE : " & tDe.Text & " HASTA: " & tHasta.Text
 xl.Cells(2, 1) = "3A S.A. " & Now
For efil = 5 To 16
 xl.Cells(efil, 1) = ""
 xl.Cells(efil, 2) = ""
 xl.Cells(efil, 3) = ""
Next efil

fila = 4
For efil = 0 To LstSedes.ListCount - 1
  If LstSedes.Selected(efil) = True Then
    fila = fila + 1
    xl.Cells(fila, 1) = Trim(Left(LstSedes.List(efil), 20))
 pub_cadena = " select T1.Name,T1.vValorActual,T2.VIndicador from " & _
"(select cdesede.Name ,sum(st.Stock * st.AvgPrice ) as vValorActual " & _
"from [Abra_Stock_Tipo_Almacen]  as st  , ABRA_SEDES as  cdesede  where " & _
"(st.Sede = cdesede.Code)  and cdesede.Code = '" & Trim(Right(LstSedes.List(efil), 10)) & "' group by cdesede.Name) T1 LEFT JOIN " & _
"(select NSed.Name ,sum(st.Stock * st.AvgPrice ) as VIndicador  from " & _
" [Abra_Stock_Tipo_Almacen]  as st , [@SYP_TABCOMPRAS] as stprom  , oitm , ABRA_SEDES as NSed " & _
"where (NSed.code =st.sede) and oitm.itemcode  = st.ItemCode  and st.ItemCode = stprom.U_CodigoArticulo and  " & _
"st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO'  and ST.ItemCode <> 'PUB0001' AND  st.Sede  = '" & Trim(Right(LstSedes.List(efil), 10)) & "' and " & _
 "( stprom.u_nrovecesventa) >= " & Val(tDe.Text) & "  and (stprom.u_nrovecesventa) < = " & Val(tHasta.Text) & " group by NSed.Name ) T2 ON T1.Name = T2.Name"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
 If Not X.EOF Then
 xl.Cells(fila, 2) = Nulo_Valor0(X!vValorActual)
 xl.Cells(fila, 3) = Nulo_Valor0(X!VIndicador)
 End If

    
    
  End If
    
Next efil

xl.DisplayAlerts = False
'xl.Application.Visible = True
xl.Workbooks(1).Save
xl.Workbooks(1).Close

Set xl = Nothing
Screen.MousePointer = 0
OLE1.Update
OLE1.Visible = True
DoEvents


Exit Sub


pub_cadena = "select * from Abra_Proyeccion_Semana where clase = " & Val(Right(CmbClase.Text, 8)) & " "
'pub_cadena = "select * from Abra_Proyeccion_Semana where clase = 20 "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
efil = 2
If Not X.EOF Then
 If Val(X!StockAct) <> 0 Then
    wcosuni = Format(X!ValorAct / Val(X!StockAct), "0.0000")
 Else
   wcosuni = 0
 End If
 ValorxSem = Format((Val(X!vtasact) * Val(wcosuni)) * Val(tMax.Text), "0.00")
 xl.Cells(4, 17) = Format(X!PesoAct, "0.0000")    'StockAct
 xl.Cells(6, 17) = Format(X!ValorAct, "0.00")
 xl.Cells(8, 17) = Format(ValorxSem, "0.00")
 If Val(X!ValorAct) - Val(ValorxSem) < 0 Then
   xl.Cells(10, 16) = "Valor Faltante S/. ="
   xl.Cells(10, 17) = Format(Val(X!ValorAct) - Val(ValorxSem), "0.00")
 Else
 xl.Cells(10, 16) = "Valor Sobrante  S/. ="
   xl.Cells(10, 17) = Format(Val(X!ValorAct) - Val(ValorxSem), "0.00")
 End If
   xl.Cells(2, 2) = Format(X(2).Name, "ddd dd-mm-yy")
   xl.Cells(2, 3) = Format(X(3).Name, "ddd dd-mm-yy")
   xl.Cells(2, 4) = Format(X(4).Name, "ddd dd-mm-yy")
   xl.Cells(2, 5) = Format(X(5).Name, "ddd dd-mm-yy")
   xl.Cells(2, 6) = Format(X(6).Name, "ddd dd-mm-yy")
   xl.Cells(2, 7) = Format(X(7).Name, "ddd dd-mm-yy")
   xl.Cells(2, 8) = Format(X(8).Name, "ddd dd-mm-yy")
   xl.Cells(2, 9) = Format(X(9).Name, "ddd dd-mm-yy")
   xl.Cells(2, 10) = Format(X(10).Name, "ddd dd-mm-yy")
   

End If
Do Until X.EOF
 efil = efil + 1
 If X.AbsolutePosition > 12 Then Exit Do
 xl.Cells(efil, 15) = Format(Val(Tmin.Text), "0")
 xl.Cells(efil, 14) = Format(Val(tMax.Text), "0")
  
 xl.Cells(efil, 1) = Format(X(1), "ddd dd-mm-yy")
 xl.Cells(efil, 2) = Format(X(2), "0.00")
 xl.Cells(efil, 3) = Format(X(3), "0.00")
 xl.Cells(efil, 4) = Format(X(4), "0.00")
 xl.Cells(efil, 5) = Format(X(5), "0.00")
 xl.Cells(efil, 6) = Format(X(6), "0.00")
 xl.Cells(efil, 7) = Format(X(7), "0.00")
 xl.Cells(efil, 8) = Format(X(8), "0.00")
 xl.Cells(efil, 9) = Format(X(9), "0.00")
 If Check1.Value = 1 Then
 xl.Cells(efil, 10) = 0 'Format(X(10), "0.00")
 Else
 xl.Cells(efil, 10) = Format(X(10), "0.00")
 End If
 X.MoveNext
'xl.Cells(3, 2) = Val(Text1.Text)
'xl.Cells(3, 6) = Val(Text1.Text)
Loop



sale:


End Sub


Private Sub Form_Load()
CenterMe Me

LstSedes.Clear

pub_cadena = "select  * from ABRA_SEDES"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
Do Until X.EOF
  LstSedes.AddItem X!Name & String(80, " ") & X!Code
X.MoveNext
Loop

End Sub

