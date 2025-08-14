VERSION 5.00
Begin VB.Form FrmProcesos 
   Caption         =   "Otros Procesos Compras"
   ClientHeight    =   6045
   ClientLeft      =   120
   ClientTop       =   450
   ClientWidth     =   6180
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6045
   ScaleWidth      =   6180
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command3 
      Caption         =   "CRM -  CLIENTES NO Rotativo"
      Height          =   735
      Left            =   720
      TabIndex        =   2
      Top             =   4080
      Width           =   4455
   End
   Begin VB.CommandButton Command2 
      Caption         =   "Genera Tabla de Productos NO Rotativo"
      Height          =   735
      Left            =   720
      TabIndex        =   1
      Top             =   2160
      Width           =   4455
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Actualizar Acompras con Stock"
      Height          =   735
      Left            =   720
      TabIndex        =   0
      Top             =   480
      Width           =   4455
   End
End
Attribute VB_Name = "FrmProcesos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
Dim mst_sede As rdoResultset
Dim pro_sedes As rdoResultset
Dim recorre_pro As rdoResultset
Dim var_cantidad As Currency

pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES"
Set mst_sede = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If mst_sede.EOF Then
    Exit Sub
End If
Do Until mst_sede.EOF
    pub_cadena = "SELECT t2.U_SYP_SEDE,t1.ItemCode,sum(t1.OnHand)OnHand,SUM(t1.OnHand * t1.AvgPrice) valor " & _
        " FROM OITW t1 INNER JOIN OWHS t2 ON t1.WhsCode=t2.WhsCode  WHERE  t2.U_SYP_SEDE  = '" & mst_sede!Code & "' " & _
        "GROUP BY t2.U_SYP_SEDE,t1.ItemCode  " & _
        "Having Sum(t1.OnHand) <> 0  " & _
        "ORDER BY t2.U_SYP_SEDE,t1.ItemCode"
    Set pro_sedes = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    Do Until pro_sedes.EOF
    
         var_cantidad = Val(pro_sedes!OnHand)
        
         pub_cadena = "select  * from bdatos.acompras where left(u_syp_sede,2) = '" & Trim(mst_sede!Code) & "' and ItemCode = '" & Trim(pro_sedes!Itemcode) & "'  order by docdate desc"
         Set recorre_pro = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
        Do Until recorre_pro.EOF
           
           recorre_pro.Edit
           If var_cantidad >= Val(recorre_pro!Quantity) Then
           recorre_pro!aplicacant = Val(recorre_pro!Quantity)
           Else
           recorre_pro!aplicacant = Val(recorre_pro!Quantity) - Val(var_cantidad)
           End If
           var_cantidad = var_cantidad - Val(recorre_pro!Quantity)
           recorre_pro.Update
           If var_cantidad <= 0 Then GoTo salereg
         recorre_pro.MoveNext
        Loop
salereg:
     pro_sedes.MoveNext
    Loop
   mst_sede.MoveNext
Loop


End Sub

Private Sub Command2_Click()

Dim rFechaUCompra As Date
Dim ultDiasNR As Currency
Dim wfecdif  As Currency
Dim rs_producto As rdoResultset
Dim rs_ventas As rdoResultset
Dim rs_conteo  As rdoResultset
Dim rFecha As Date
Dim rFIni As Date
Dim wsumafre As Currency
Dim wcontsuma As Currency
Dim WPORC As Currency
Dim wstock As Currency
Dim wcantidadUC  As Currency
Dim wvalorEs As Currency
Dim wcodNivelES As Integer
Dim wcodNivelVal As Integer
Dim addTableFRE As rdoResultset
Dim wfechaUC  As Date
Dim wfechaUV As Date
Dim WCANTINI As Currency
Dim WCANTISALDO As Currency
Dim wosbconcep As String
Stop

'CN.Execute "truncate table bdatos.t_FrecNR"
'pub_cadena = "select  * from bdatos.t_FrecNR"
'Set addTableFRE = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)



'pub_cadena = "select CONVERT(char(10),ItemCode ) AS ItemCode ,  CONVERT(char(2),sede) AS sede , Stock, AvgPrice ,  SWeight1   from ABRA_STOCK_ARTI_LOGISTICO  where Sede in ('06','05','04','03','01','02','09','10','13') and stock <> 0 and sede = '13' order by sede , ItemCode"
'Set rs_producto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

'If rs_producto.EOF Then
'    Exit Sub
'End If
'Do Until rs_producto.EOF
'     ' Analisis de la fecha de innicio para determinar la rotacion de productos!
'    rFecha = Format(Now - 180, "dd/mm/yyyy")
'    wfecdif = 0
'    pub_cadena = " SELECT SUM(temp.InQty )  AS CANTITOT FROM ( SELECT y.*,o.U_SYP_SEDE  FROM [SBO_2016_STEELMARK].[dbo].OINM Y INNER JOIN [SBO_2016_STEELMARK].[dbo].OWHS o ON y.Warehouse=o.WhsCode WHERE o.U_SYP_TALM='LO' " & _
'                "  Union All SELECT y.*,o.U_SYP_SEDE FROM [SBO_STEELMARK].[dbo].OINM Y INNER JOIN [SBO_STEELMARK].[dbo].OWHS o ON y.Warehouse=o.WhsCode WHERE o.U_SYP_TALM='LO') temp " & _
'                "WHERE  temp.DocDate  BETWEEN '" & rFecha & "' AND '" & Format(Now, "dd/mm/yyyy") & "' and temp.U_SYP_SEDE='" & rs_producto!sede & "' AND temp.ItemCode=  '" & rs_producto!Itemcode & "' AND temp.TransType IN (67,20) and temp.OutQty  = 0  "
'    Set rs_ventas = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'    WCANTINI = 0
'    WCANTISALDO = 0
 '   wosbconcep = "< " & rFecha
 ''   rFechaUCompra = rFecha
 '   If Not rs_ventas.EOF Then
 '       WCANTINI = Nulo_Valor0(rs_ventas!CANTITOT)
 '       WCANTISALDO = WCANTINI - Val(rs_producto!STOCK)
  ''      If WCANTISALDO < 0 Then
  '         rFecha = Format(Now - 180, "dd/mm/yyyy")
  '         WCANTISALDO = Abs(WCANTISALDO)
  '      Else
  '          pub_cadena = " SELECT temp.DOCDATE , temp.InQty  , TEMP.BASE_REF  FROM ( SELECT y.*,o.U_SYP_SEDE  FROM [SBO_2016_STEELMARK].[dbo].OINM Y INNER JOIN [SBO_2016_STEELMARK].[dbo].OWHS o ON y.Warehouse=o.WhsCode WHERE o.U_SYP_TALM='LO' " & _
'                        "  Union All SELECT y.*,o.U_SYP_SEDE FROM [SBO_STEELMARK].[dbo].OINM Y INNER JOIN [SBO_STEELMARK].[dbo].OWHS o ON y.Warehouse=o.WhsCode WHERE o.U_SYP_TALM='LO') temp " & _
'                        "WHERE  temp.DocDate  BETWEEN '" & rFecha & "' AND '" & Format(Now, "dd/mm/yyyy") & "' and temp.U_SYP_SEDE='" & rs_producto!sede & "' AND temp.ItemCode= '" & rs_producto!Itemcode & "' AND temp.TransType IN (67,20) and temp.OutQty  = 0  order by  temp.DOCDATE "
'            Set rs_ventas = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            rFecha = Format(rs_ventas!DOCDATE, "dd/mm/yyyy")
'            rs_ventas.MoveLast
'            rFechaUCompra = Format(rs_ventas!DOCDATE, "dd/mm/yyyy")
'            WCANTISALDO = Val(rs_ventas!INQTY)
'            wosbconcep = Trim(rs_ventas!BASE_REF)
'
'        End If
'    Else
'        rFecha = Format(Now - 180, "dd/mm/yyyy")
'        WCANTISALDO = 0
'    End If
'
'    If Trim(rs_producto!sede) <> "13" Then
 '   pub_cadena = " select   distinct mov.docDate from   LogOperaciones_3A mov   where  mov.DocDate >= '" & Format(rFecha, "dd/mm/yyyy") & "'   and left(mov.U_SYP_SEDE,2) = '" & Trim(rs_producto!sede) & "'  and mov.ItemCode = '" & Trim(rs_producto!Itemcode) & "' order by mov.docDate  "
 '   Else
 '   pub_cadena = " SELECT  DISTINCT DOCDATE docDate FROM ABRA_TRANF_HUACHIPA WHERE DOCDATE >= '" & Format(rFecha, "dd/mm/yyyy") & "' AND ItemCode = '" & Trim(rs_producto!Itemcode) & "'    ORDER BY  DOCDATE "
 ''   End If
 '   Set rs_ventas = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
 '   If rs_ventas.EOF Then
 '   End If
  '
  ''
  '  wsumafre = 0
'    wcontsuma = 0
'
'   ' CN.Execute "truncate table bdatos.dbo.ConteoFecha"
'   ' pub_cadena = "select  * from bdatos.dbo.ConteoFecha"
'   ' Set rs_conteo = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
''    rs_conteo.AddNew
'   ' rs_conteo!fecha = rFecha
 '  ' rs_conteo.Update
 ''   rFIni = rFecha
 '   Do Until rs_ventas.EOF
 '       'rs_conteo.AddNew
  ''      'rs_conteo!fecha = Format(rs_ventas!DocDate)
  '      wfecdif = CDate(rs_ventas!DOCDATE) - CDate(rFIni)
  '      'rs_conteo!inter = wfecdif
   ''     If wfecdif <> 0 Then
   '       wsumafre = wsumafre + wfecdif
 '         wcontsuma = wcontsuma + 1
 '       End If
'       ' rs_conteo.Update
'        rFIni = Format(rs_ventas!DOCDATE, "dd/mm/yyyy")
'    rs_ventas.MoveNext
'    Loop
'    'rs_conteo.AddNew
'    'rs_conteo!fecha = Format(Now, "dd/mm/yyyy")
'    wfecdif = CDate(Format(Now, "dd/mm/yyyy")) - CDate(rFIni)
'    ultDiasNR = wfecdif
'    'rs_conteo!inter = wfecdif
'    If wfecdif <> 0 Then
'       wsumafre = wsumafre + wfecdif
'       wcontsuma = wcontsuma + 1
'    End If
'    If wcontsuma = 1 Then
'    wfechaUV = "01/01/1900"
'    Else
'    wfechaUV = rFIni
'    End If
'    'rs_conteo.Update
'
'    WPORC = 0
'    wstock = Val(rs_producto!STOCK)
'    wfechaUC = rFechaUCompra
'    wcantidadUC = WCANTISALDO
 '   'wosbconcep
 ''   If wcantidadUC <> 0 Then
'      WPORC = Format((wstock / Val(wcantidadUC)) * 100, "0.00")
 ''   End If
'
'
    
    'pub_cadena = "EXECUTE [SYP_LlenarGrillaCompraItem_Temp] '" & Trim(rs_producto!itemcode) & "', '" & Trim(rs_producto!sede) & "'"
    'Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    'If Not X.EOF Then
    '   Do Until X.EOF
    '     If CDate(X(1)) <= CDate("01/01/2000") Then
    '         'Stop
    '     Else
    '      WPORC = Format((wstock / Val(X!cantidad)) * 100, "0.00")
    '      wcantidadUC = Val(X!cantidad)
    '      wfechaUC = CDate(X(1))
    '     End If
    '     X.MoveNext
    '   Loop
    'End If
    
'    wvalorEs = Format(Val(wsumafre / wcontsuma), "0")
'     wcodNivelES = 0
'    If wvalorEs >= 1 And wvalorEs <= 15 Then
'     wcodNivelES = 1
'    ElseIf wvalorEs >= 16 And wvalorEs <= 45 Then
'     wcodNivelES = 2
'    ElseIf wvalorEs >= 46 And wvalorEs <= 60 Then
'     wcodNivelES = 3
'    ElseIf wvalorEs >= 61 And wvalorEs <= 90 Then
'     wcodNivelES = 4
'    ElseIf wvalorEs >= 91 Then
'     wcodNivelES = 5
'    End If
 '
'    wcodNivelVal = 0
'    If WPORC >= 1 And WPORC <= 25 Then
'     wcodNivelVal = 1
'    ElseIf WPORC >= 26 And WPORC <= 50 Then
'     wcodNivelVal = 2
'    ElseIf WPORC >= 51 And WPORC <= 75 Then
'     wcodNivelVal = 3
'    ElseIf WPORC >= 76 And WPORC <= 100 Then
'     wcodNivelVal = 4
'    ElseIf WPORC >= 101 Then
'     wcodNivelVal = 5
'    End If'

    'If Val(Format(wsumafre / wcontsuma, "0.00")) >= 80 And WPORC >= 100 Then
    '   MsgBox "DOBLE BLACK !!! sede : " & rs_producto!Sede & " Codigo: " & rs_producto!ItemCode & " " & wsumafre & " " & wcontsuma & " Promedio : " & Format(wsumafre / wcontsuma, "0.00") & Chr(13) & " Cant :  " & wstock & " Valor = " & Format(Val(rs_producto!AvgPrice) * wstock, "##,##0.00")
    'End If

'    addTableFRE.AddNew
'    addTableFRE!sede = rs_producto!sede
'    addTableFRE!Itemcode = Trim(rs_producto!Itemcode)
'    addTableFRE!dpronr = wvalorEs
'    addTableFRE!nivelnr = Val(wcodNivelES)
'    addTableFRE!nivelrv = Val(wcodNivelVal)
'    addTableFRE!CantidadStock = Val(rs_producto!STOCK)
'    addTableFRE!Costo = Val(rs_producto!AVGPRICE)
'    addTableFRE!cantidadUC = Val(wcantidadUC)
'    addTableFRE!fechaUC = Format(wfechaUC, "dd/mm/yyyy")
'    addTableFRE!fechaUV = Format(wfechaUV, "dd/mm/yyyy")
'    addTableFRE!ultdnr = ultDiasNR
'       ' wosbconcep ' Referencia
'    addTableFRE.Update
'
'    Command2.Caption = rs_producto.AbsolutePosition & "/" & rs_producto.RowCount
'    DoEvents
 '
    
    

'rs_producto.MoveNext
'Loop




End Sub

Private Sub Command3_Click()

Dim wfecdif  As Currency
Dim rs_producto As rdoResultset
Dim rs_ventas As rdoResultset
Dim rs_conteo  As rdoResultset
Dim rFecha As Date
Dim rFIni As Date
Dim wsumafre As Currency
Dim wcontsuma As Currency
Dim WPORC As Currency
Dim wstock As Currency
Dim wcantidadUC  As Currency
Dim wvalorEs As Currency
Dim wcodNivelES As Integer
Dim wcodNivelVal As Integer
Dim addTableFRE As rdoResultset
Dim wfechaUC  As Date
Dim wfechaUV As Date



Dim wv As Integer

Dim wap As Integer
Dim wrec As Integer
Dim wpend As Integer
       

'Exit Sub
Stop
CN.Execute "truncate table bdatos.t_FrecNRCLI"

pub_cadena = "select  * from bdatos.t_FrecNRCLI"
Set addTableFRE = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)


rFecha = Format(Now - 180, "dd/mm/yyyy")
wfecdif = 0


CN.Execute "exec [usp_GetFrecuenciaClientes_FR] 180"

CN.Execute "insert into bdatos.t_FrecNRCLI select  u_syp_sede , cardcode , '' cardNome ," & _
    " 0 [FC_Ind_DM] ,    0 [FC_Ind_DM_V],    0 [FC_Ind_PU] ,    0 [FC_Ind_PU_V], " & _
     " CASE          WHEN promedio >=  1  and promedio <=  10 THEN 1          WHEN promedio >=  11  and promedio <=  30 THEN 2 " & _
       "  WHEN promedio >=  31  and promedio <=  45 THEN 3          WHEN promedio >=  46  and promedio <=  60 THEN 4 " & _
       " WHEN promedio >=  61  THEN 5        End " & _
     " [FC_Ind_FR] ,   promedio [FC_Ind_FR_V],    ultcompra [FC_Ind_FR_V_Ult] ,  0 [FC_Ind_PT] ,0 [FC_Ind_PT_V], 0 [FC_Ind_AA] ,0 [FC_Ind_AA_V]  From tab_FrecuenciaClientes"

CN.Execute "EXEC  [usp_GetPromedioMoraClientes] 180 "
pub_cadena = "select * from tab_AtrasoPagoCliente"
Set rs_producto = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
If rs_producto.EOF Then
    Exit Sub
End If

Do Until rs_producto.EOF
   
    If IsNull(rs_producto(3)) Then
       If IsNull(rs_producto(4)) Then
          wv = 9999
       Else
          wv = Val(rs_producto(4))
       End If
    Else
          wv = Val(rs_producto(3))
    End If
    
    wap = Val(Nulo_Valor0(rs_producto(5)))
    wrec = Val(Nulo_Valor0(rs_producto(6)))
    wpend = Val(Nulo_Valor0(rs_producto(7)))
    If wap <> 0 Then
       WPORC = ((wap + wrec + wpend) / wap) * 100
    Else
      WPORC = 0
    End If
    'WPORC = 0
    ' identificacion de dias de atraso en pago
    wcodNivelES = 0
    If WPORC = 0 Then
    ElseIf WPORC >= 0.01 And WPORC <= 15 Then
    wcodNivelES = 1
    ElseIf WPORC >= 16 And WPORC <= 35 Then
    wcodNivelES = 2
    ElseIf WPORC >= 36 And WPORC <= 60 Then
    wcodNivelES = 3
    ElseIf WPORC >= 61 And WPORC <= 90 Then
    wcodNivelES = 4
    ElseIf WPORC >= 91 Then
    wcodNivelES = 5
    End If
        
    
    wvalorEs = 0
    If wv = 9999 Then
    ElseIf wv <= 0 Then
    wvalorEs = 1
    ElseIf (wv >= 1 And wv <= 7) Then
    wvalorEs = 2
    ElseIf (wv >= 8 And wv <= 15) Then
    wvalorEs = 3
    ElseIf (wv >= 16 And wv <= 30) Then
    wvalorEs = 4
    ElseIf wv >= 31 Then
    wvalorEs = 5
    End If
    
    'If Val(Format(wsumafre / wcontsuma, "0.00")) >= 80 And WPORC >= 100 Then
    '   MsgBox "DOBLE BLACK !!! sede : " & rs_producto!Sede & " Codigo: " & rs_producto!ItemCode & " " & wsumafre & " " & wcontsuma & " Promedio : " & Format(wsumafre / wcontsuma, "0.00") & Chr(13) & " Cant :  " & wstock & " Valor = " & Format(Val(rs_producto!AvgPrice) * wstock, "##,##0.00")
    'End If
    If IsNull(rs_producto(0)) Then
    Else
        pub_cadena = "select  * from bdatos.t_FrecNRCLI WHERE FC_SEDE = '" & Trim(rs_producto(0)) & "' and FC_CODCLI =  '" & Trim(rs_producto(1)) & "'"
        Set addTableFRE = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
        If Not addTableFRE.EOF Then
        addTableFRE.Edit
        addTableFRE!FC_CodCli_N = Trim(rs_producto(2))
        addTableFRE!FC_Ind_DM = wvalorEs
        addTableFRE!FC_Ind_DM_V = wv
        addTableFRE!FC_Ind_AA = wcodNivelES
        addTableFRE!FC_Ind_AA_V = Val(WPORC)
        
        addTableFRE.Update
        End If
    End If
    Command3.Caption = rs_producto.AbsolutePosition & "/" & rs_producto.RowCount
    DoEvents
 
   rs_producto.MoveNext
Loop






    'CN.Execute "exec [usp_GetFrecuenciaClientes_FR] 180"
   ' pub_cadena = "select * from tab_FrecuenciaClientes"
  '  Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
 '
'    Do Until X.EOF
'        pub_cadena = "select  * from bdatos.dbo.t_FrecNRCLI WHERE FC_SEDE = '" & X!u_syp_sede & "' and FC_CODCLI =  '" & Trim(X!CARDcODE) & "'"
'        Set addTableFRE = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
'        If Not addTableFRE.EOF Then
'        addTableFRE.Edit
'        If Val(X!promedio) >= 0 And Val(X!promedio) <= 10 Then
'        addTableFRE!FC_Ind_FR = 1
'        ElseIf Val(X!promedio) >= 11 And Val(X!promedio) <= 30 Then
'        addTableFRE!FC_Ind_FR = 2
'        ElseIf Val(X!promedio) >= 31 And Val(X!promedio) <= 45 Then
'        addTableFRE!FC_Ind_FR = 3
'        ElseIf Val(X!promedio) >= 46 And Val(X!promedio) <= 60 Then
'        addTableFRE!FC_Ind_FR = 4
'        ElseIf Val(X!promedio) >= 61 Then
'        addTableFRE!FC_Ind_FR = 5
'        End If
'
'        addTableFRE!FC_Ind_FR_V = Val(X!promedio)
'        addTableFRE!FC_Ind_FR_V_Ult = X!ultcompra
'        addTableFRE.Update
'        End If
'
'        Command3.Caption = X.AbsolutePosition & "/" & X.RowCount
 '       DoEvents
''
'
'    X.MoveNext
'    Loop
       
    

MsgBox "Termino"


 'Stop





End Sub

Private Sub Form_Load()
CenterMe Me
End Sub
