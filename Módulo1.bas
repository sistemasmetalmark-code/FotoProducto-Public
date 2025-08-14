Attribute VB_Name = "Módulo1"
Public PUB_DSN_LOCAL  As String
Public ACCE_BDATOS As String

Public Loc_codcia_asoc   As String
Public Loc_TipoAcceso As Integer
Public PUB_RUTAFP As String
Public PUB_EMPRESAFP As String
Public PUB_EXT_CODIGO As String
Public PUB_IND_QUIEBRE As Currency
Public PUB_ODBC As String
Public con_llave As rdoResultset
Public LK_FECHA_DIA As Date
Public pub_numfac As Currency
Public LK_CODUSU As String
Public LK_CLAVE As String
Public LK_CODCIA_ASOC As String
Public pub_cadena  As String
Public PUB_DSN As String
Public CN As rdoConnection
Public CONn As String
Public EN As rdoEnvironment
Public GEN As rdoResultset
Public X As rdoResultset
Public X2 As rdoResultset
Public LK_CODCIA As String
Public LK_TIPOACCESO As Integer
Public Loc_GrupoUser As Integer

 
Public Sub CONEXION_GEN()
  Dim success%
  Dim iStatusBarWidth As Integer
  Dim Srutas As String
  Dim ws_color As Integer
  Dim wAcceso As String
  wdsn = "DSN_SAP"
  PUB_DSN = UCase(wdsn)
  wAcceso = "Passw0rd"
  
  iStatusBarWidth = 4075
  Screen.MousePointer = 13
  DoEvents
  NL = Chr(13) & Chr(10)
  Set EN = rdoEnvironments(0)
  CONn$ = "DSN=" & wdsn & ";UID=SYSTEM;PWD=" & wAcceso
  DoEvents
  Set CN = EN.OpenConnection(" ", False, False, CONn$)
  CN.QueryTimeout = 90
  'PUB_ODBC = "ODBC;DRIVER={SQL Server};UID=sa;PWD=" & wAcceso & ";APP=Data From Designer;WSID=serversap;LANGUAGE=us_english;DATABASE=SBO_METALMARK_P1"
  PUB_ODBC = "ODBC;DRIVER={HDBODBC};UID=SYSTEM;PWD=" & wAcceso & ";SERVERNODE=192.168.1.12:30015;DATABASENAME=B1H_CSPS;DATABASE=B1H_CSPS"
  'FrmBegin.LBLGEN.Caption = Trim(GEN!CompnyName)
  DoEvents
  
  Screen.MousePointer = 0
Exit Sub
ALGUN_ERROR:
 MsgBox "Verificar si esta en la Red de WINDOWS    ... Detalle : " & Err.Description, 48, Pub_Titulo
 End
End Sub



Public Sub Azul(vart As Variant, varc As TextBox)
If varc.Enabled = True And varc.Visible = True Then
   varc.SetFocus
   varc.SelStart = 0
   varc.SelLength = Len(vart)
End If
End Sub
Public Sub Azul2(vart As Variant, varc As MaskEdBox)
If varc.Enabled = True And varc.Visible = True Then
   varc.SetFocus
   varc.SelStart = 0
   varc.SelLength = Len(vart)
End If
End Sub
'Public Sub Azul3(vart As Variant, varc As RichTextBox)
'If varc.Enabled And varc.Visible Then
'   varc.SetFocus
'   varc.SelStart = 0
'   varc.SelLength = Len(vart)
'End If
'End Sub


Public Function Nulo_Valor0(Optional valor) As Variant
If IsNull(valor) = True Or valor = "" Then
   Nulo_Valor0 = 0
Else
   Nulo_Valor0 = valor
End If

End Function
Public Function Nulo_Valors(Optional valor) As Variant
If IsNull(valor) = True Then
   Nulo_Valors = ""
Else
   Nulo_Valors = valor
End If

End Function


Public Sub SOLO_DECIMAL(wsTexto As TextBox, Optional wsKeyAscii)
Dim car
    car = Chr$(wsKeyAscii)
    car = UCase$(Chr$(wsKeyAscii))
    wsKeyAscii = Asc(car)
    If wsKeyAscii = 45 Then
      If wsTexto.Text <> "" Then
         Beep
         wsKeyAscii = 0
         Exit Sub
      End If
    End If
    If wsKeyAscii = 46 Then
      If InStr(1, wsTexto.Text, ".") <> 0 Then
        Beep
        wsKeyAscii = 0
        Exit Sub
      End If
    End If
    If car < "0" Or car > "9" Then
      If wsKeyAscii <> 8 And wsKeyAscii <> 13 And car <> "." And car <> "-" Then
          wsKeyAscii = 0
          Beep
          Exit Sub
        End If
    End If
End Sub
Public Sub SOLO_ENTERO(Optional tecla)

Dim car As String, Longt As Integer
car = Chr$(tecla)
car = UCase$(Chr$(tecla))
tecla = Asc(car)
If car < "0" Or car > "9" Then
    If tecla <> 8 And tecla <> 13 Then
        tecla = 0
        Beep
    End If
End If
End Sub



Public Sub FinConexion()
Screen.MousePointer = 11
      MDIForm1.WindowState = 1
        MDIForm1.Caption = "Descargando SAP con ABRA..."
        EN.Close
        CN.Close
        Screen.MousePointer = 0
        End
      Screen.MousePointer = 0
End Sub
Public Sub CenterMe(frmForm As Form)
  frmForm.Left = (Screen.Width - frmForm.Width) / 2
  frmForm.Top = (Screen.Height - frmForm.Height) / 2
End Sub

Public Sub Aplicar_skin(ByVal Formulario As Form)
   FrmFotoProd.Skin1.LoadSkin App.Path & "\Skins\MediaBlue.skn"
   FrmFotoProd.Skin1.ApplySkin Formulario.hWnd
End Sub


