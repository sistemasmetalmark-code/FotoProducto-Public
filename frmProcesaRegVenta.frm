VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form frmProcesaRegVenta 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Procesar Libros Contables"
   ClientHeight    =   2550
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   4560
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2550
   ScaleWidth      =   4560
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   3795
      OleObjectBlob   =   "frmProcesaRegVenta.frx":0000
      Top             =   2625
   End
   Begin VB.Frame Frame1 
      Height          =   2550
      Left            =   15
      TabIndex        =   0
      Top             =   -45
      Width           =   4500
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel2 
         Height          =   315
         Left            =   105
         OleObjectBlob   =   "frmProcesaRegVenta.frx":0234
         TabIndex        =   8
         Top             =   300
         Width           =   1575
      End
      Begin VB.ComboBox cboContab 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   7
         Top             =   240
         Width           =   2745
      End
      Begin ACTIVESKINLibCtl.SkinLabel lblmensaje 
         Height          =   210
         Left            =   1560
         OleObjectBlob   =   "frmProcesaRegVenta.frx":02B6
         TabIndex        =   6
         Top             =   1920
         Visible         =   0   'False
         Width           =   1545
      End
      Begin VB.CommandButton cmdcancelar 
         Caption         =   "&Cancelar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   2565
         TabIndex        =   5
         Top             =   1215
         Width           =   1710
      End
      Begin VB.CommandButton Command1 
         Caption         =   "&Procesar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   105
         TabIndex        =   4
         Top             =   1200
         Width           =   1710
      End
      Begin MSComctlLib.ProgressBar PB 
         Height          =   285
         Left            =   90
         TabIndex        =   3
         Top             =   2160
         Visible         =   0   'False
         Width           =   4335
         _ExtentX        =   7646
         _ExtentY        =   503
         _Version        =   393216
         Appearance      =   1
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   300
         Left            =   120
         OleObjectBlob   =   "frmProcesaRegVenta.frx":0330
         TabIndex        =   2
         Top             =   765
         Width           =   900
      End
      Begin VB.ComboBox cboPeriodo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         Left            =   1665
         Style           =   2  'Dropdown List
         TabIndex        =   1
         Top             =   675
         Width           =   2760
      End
   End
End
Attribute VB_Name = "frmProcesaRegVenta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub cmdcancelar_Click()
End
End Sub

Private Sub Command1_Click()

If Right(Trim(cboContab.Text), 1) = "1" Then
    Registro_Ventas
End If

If Right(Trim(cboContab.Text), 1) = "2" Then
    Registro_Compras
End If




End Sub

Private Sub Command2_Click()
End
End Sub

Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
CONEXION_GEN

pub_cadena = "Select Code from OFPR"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
Do Until X.EOF
    cboPeriodo.AddItem X!code
    X.MoveNext
Loop

cboContab.AddItem "Registro de Ventas" & Space(60) & "1"
cboContab.AddItem "Registro de Compras" & Space(60) & "2"
'cboContab.SetFocus
End Sub

Sub Registro_Ventas()
Dim llave_busca As rdoResultset
Dim F1 As Integer
Dim c As Integer
Dim xl As Object


If cboPeriodo.ListIndex = -1 Then
    MsgBox "Seleccionar Periodo!!", 48, "Proceso"
    Exit Sub
End If
cmdcancelar.Enabled = False




pub_cadena = "EXECUTE Abra_ProcesaRegVenta '" & Trim(cboPeriodo.Text) & "'"
CN.Execute pub_cadena

pub_cadena = "SELECT * FROM TempRegistroVenta order by FechaEmision"
Set llave_busca = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)

GoSub WEXCEL
F1 = 1  'Fila Inicial
c = 1

DoEvents

If Not llave_busca.EOF Then
    PB.Max = llave_busca.RowCount
    PB.Min = 0
    PB.Value = 0
    PB.Visible = True
    lblmensaje.Visible = True
End If

Do Until llave_busca.EOF
  DoEvents
      PB.Value = PB.Value + 1
      F1 = F1 + 1
      xl.Cells(F1, 1) = "'" & Format(llave_busca!FechaEmision, "dd/mm/yyyy") ' Fecha Emision
      xl.Cells(F1, 2) = Val(c)
      xl.Cells(F1, 3) = "'" & Format(llave_busca!FechaEmision, "dd/mm/yyyy") ' Fecha Emision
      xl.Cells(F1, 4) = "'" & Format(llave_busca!FechaVcto, "dd/mm/yyyy")   ' Fecha Vencimiento
      xl.Cells(F1, 5) = llave_busca!TipoDocumento ' Tipo Documento
      xl.Cells(F1, 6) = llave_busca!SerieDocumento ' Serie Documento
      xl.Cells(F1, 7) = llave_busca!NroDocumento ' Numero Documento
      xl.Cells(F1, 8) = ""
      
      
      If Left(Trim(llave_busca!NroDocCliente), 9) = "999999999" Then
        xl.Cells(F1, 9) = "0" ' Tipo Documento Cliente
        xl.Cells(F1, 10) = llave_busca!NroDocCliente ' Numero doc. cliente
      Else
        xl.Cells(F1, 9) = llave_busca!TipoDocCliente ' Tipo Documento Cliente
        xl.Cells(F1, 10) = llave_busca!NroDocCliente ' Numero doc. cliente
      End If
      

      xl.Cells(F1, 11) = llave_busca!RazonSocial ' Nombre cliente
      xl.Cells(F1, 12) = Nulo_Valor0(llave_busca!ValorExp)
      xl.Cells(F1, 13) = Nulo_Valor0(llave_busca!ImpGrabado)
      xl.Cells(F1, 14) = Nulo_Valor0(llave_busca!ImpExonerado)
      xl.Cells(F1, 15) = Nulo_Valor0(llave_busca!ImpInafecta)
      xl.Cells(F1, 16) = Nulo_Valor0(llave_busca!isc)
      xl.Cells(F1, 17) = Nulo_Valor0(llave_busca!IGV)
      xl.Cells(F1, 18) = ""
      xl.Cells(F1, 19) = ""
      xl.Cells(F1, 20) = Nulo_Valor0(llave_busca!Otros)
      xl.Cells(F1, 21) = Nulo_Valor0(llave_busca!ImpComprobante)
      xl.Cells(F1, 22) = Nulo_Valor0(llave_busca!TipoCambio)
      xl.Cells(F1, 23) = "'" & Format(llave_busca!FechaEmisionV, "dd/mm/yyyy")
      xl.Cells(F1, 24) = llave_busca!TipoDocV
      xl.Cells(F1, 25) = llave_busca!SerieDocumentoV
      xl.Cells(F1, 26) = llave_busca!NroDocumentoV
      
      If Trim(llave_busca!RazonSocial) = "Anulado" Then
        xl.Cells(F1, 27) = "2"
      Else
        xl.Cells(F1, 27) = "1"
      End If
      
 c = c + 1
 llave_busca.MoveNext
Loop





  MsgBox "Proceso Terminado !!!!"

  PB.Visible = False
  lblmensaje.Visible = False
  cmdcancelar.Enabled = True
  xl.DisplayAlerts = False
  xl.Application.Visible = True
  DoEvents
  Set xl = Nothing
  Screen.MousePointer = 0
Exit Sub


CANCELA:
  If xl Is Nothing Then
  Else
   xl.Application.Visible = True
  End If
   Set xl = Nothing
  Screen.MousePointer = 0
Exit Sub
WEXCEL:
  Dim dd As Excel.Application
  Dim wsfile1

  If xl Is Nothing Then
     Set xl = CreateObject("Excel.Application")
  End If
  DoEvents
  xl.Workbooks.Open "C:\REPORTE\REGISTRO.xls", 0, True, 4, PUB_CLAVE, PUB_CLAVE
Return





FINTODO:
 MsgBox Err.Description & " .-  Reintente Nuevamente ..", 48, Pub_titulo
 GoTo CANCELA
 Resume Next


End Sub


Sub Registro_Compras()
Dim llave_busca As rdoResultset
Dim F1 As Integer
Dim c As Integer
Dim xl As Object


If cboPeriodo.ListIndex = -1 Then
    MsgBox "Seleccionar Periodo!!", 48, "Proceso"
    Exit Sub
End If
cmdcancelar.Enabled = False

pub_cadena = "EXECUTE Abra_ProcesaRegCompras '" & Trim(cboPeriodo.Text) & "'"
CN.Execute pub_cadena

pub_cadena = "SELECT * FROM TempRegistroCompras"
Set llave_busca = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)

GoSub WEXCEL
F1 = 1  'Fila Inicial
c = 1

DoEvents

If Not llave_busca.EOF Then
    PB.Max = llave_busca.RowCount
    PB.Min = 0
    PB.Value = 0
    PB.Visible = True
    lblmensaje.Visible = True
End If

Do Until llave_busca.EOF
  DoEvents
      PB.Value = PB.Value + 1
      F1 = F1 + 1
      xl.Cells(F1, 1) = "01/" & Right(Trim(cboPeriodo.Text), 2) & "/" & Left(Trim(cboPeriodo.Text), 4) '"'" & Format(llave_busca!FechaEmision, "dd/mm/yyyy") ' Fecha Emision
      xl.Cells(F1, 2) = Val(c)
      xl.Cells(F1, 3) = "'" & Format(llave_busca!FechaEmision, "dd/mm/yyyy") ' Fecha Emision
      xl.Cells(F1, 4) = "'" & Format(llave_busca!FechaVcto, "dd/mm/yyyy")   ' Fecha Vencimiento
      xl.Cells(F1, 5) = llave_busca!TipoDocumento ' Tipo Documento
      xl.Cells(F1, 6) = llave_busca!SerieDocumento ' Serie Documento
      xl.Cells(F1, 7) = llave_busca!AnioDua ' Año dua
      xl.Cells(F1, 8) = llave_busca!NroDocumento ' Numero Documento
    
      
'      If Left(Trim(llave_busca!NroDocCliente), 9) = "999999999" Then
'        xl.Cells(F1, 9) = "0" ' Tipo Documento Cliente
'        xl.Cells(F1, 10) = llave_busca!NroDocCliente ' Numero doc. cliente
'      Else
        xl.Cells(F1, 10) = llave_busca!TipoDocCliente ' Tipo Documento Cliente
        xl.Cells(F1, 11) = llave_busca!NroDocCliente ' Numero doc. cliente
'      End If
      

      xl.Cells(F1, 12) = llave_busca!RazonSocial ' Nombre cliente
      xl.Cells(F1, 13) = Nulo_Valor0(llave_busca!BaseImpA)
      xl.Cells(F1, 14) = Nulo_Valor0(llave_busca!IgvA)
      xl.Cells(F1, 15) = Nulo_Valor0(llave_busca!BaseImpB)
      xl.Cells(F1, 16) = Nulo_Valor0(llave_busca!IgvB)
      xl.Cells(F1, 17) = Nulo_Valor0(llave_busca!BaseImpC)
      xl.Cells(F1, 18) = Nulo_Valor0(llave_busca!IgvC)
      xl.Cells(F1, 19) = Nulo_Valor0(llave_busca!AdqNoGrab)
      xl.Cells(F1, 20) = Nulo_Valor0(llave_busca!isc)
      xl.Cells(F1, 21) = Nulo_Valor0(llave_busca!Otros)
      xl.Cells(F1, 22) = Nulo_Valor0(llave_busca!ImpComprobante)
      xl.Cells(F1, 23) = Nulo_Valor0(llave_busca!TipoCambio)
      xl.Cells(F1, 24) = "'" & Format(llave_busca!FechaEmisionV, "dd/mm/yyyy")
      xl.Cells(F1, 25) = llave_busca!TipoDocV
      xl.Cells(F1, 26) = llave_busca!SerieDocumentoV
      xl.Cells(F1, 27) = llave_busca!NroDocumentoV
      xl.Cells(F1, 28) = llave_busca!NroCompNoDomici
      xl.Cells(F1, 29) = "'" & Format(llave_busca!FechaDeposito, "dd/mm/yyyy")
      xl.Cells(F1, 30) = llave_busca!ConsDep
      
      If Nulo_Valors(llave_busca!Ref) = "N" Then
            xl.Cells(F1, 31) = "0"
      Else
            xl.Cells(F1, 31) = "1"
      End If
      
      If (Format(llave_busca!FechaEmision, "yyyy") < Val(Left(Trim(cboPeriodo.Text), 4))) Or (Format(llave_busca!FechaEmision, "mm") < Val(Right(Trim(cboPeriodo.Text), 2))) Then
        xl.Cells(F1, 32) = "6"
      Else
        xl.Cells(F1, 32) = "1"
      End If
      
      'If Trim(llave_busca!RazonSocial) = "Anulado" Then
      '  xl.Cells(F1, 27) = "2"
      'Else
      '  xl.Cells(F1, 27) = "1"
      'End If
      
 c = c + 1
 llave_busca.MoveNext
Loop





  MsgBox "Proceso Terminado !!!!"

  PB.Visible = False
  lblmensaje.Visible = False
  cmdcancelar.Enabled = True
  xl.DisplayAlerts = False
  xl.Application.Visible = True
  DoEvents
  Set xl = Nothing
  Screen.MousePointer = 0
Exit Sub


CANCELA:
  If xl Is Nothing Then
  Else
   xl.Application.Visible = True
  End If
   Set xl = Nothing
  Screen.MousePointer = 0
Exit Sub
WEXCEL:
  Dim dd As Excel.Application
  Dim wsfile1

  If xl Is Nothing Then
     Set xl = CreateObject("Excel.Application")
  End If
  DoEvents
  xl.Workbooks.Open "C:\REPORTE\REG_COMPRA.xls", 0, True, 4, PUB_CLAVE, PUB_CLAVE
Return





FINTODO:
 MsgBox Err.Description & " .-  Reintente Nuevamente ..", 48, Pub_titulo
 GoTo CANCELA
 Resume Next


End Sub


