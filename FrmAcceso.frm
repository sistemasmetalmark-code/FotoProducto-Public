VERSION 5.00
Begin VB.Form FrmAcceso 
   BackColor       =   &H00FFFFFF&
   ClientHeight    =   9120
   ClientLeft      =   120
   ClientTop       =   120
   ClientWidth     =   12090
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   Picture         =   "FrmAcceso.frx":0000
   ScaleHeight     =   9120
   ScaleWidth      =   12090
   StartUpPosition =   3  'Windows Default
   Begin VB.Frame fra 
      BorderStyle     =   0  'None
      Height          =   6135
      Left            =   4320
      TabIndex        =   5
      Top             =   840
      Width           =   3735
      Begin VB.ComboBox CmbEmp 
         BackColor       =   &H00C0FFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   360
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   10
         Top             =   1080
         Width           =   3495
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   840
         Picture         =   "FrmAcceso.frx":2689FE
         Style           =   1  'Graphical
         TabIndex        =   1
         Top             =   3600
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   2040
         Picture         =   "FrmAcceso.frx":2696F1
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   4560
         Width           =   1095
      End
      Begin VB.TextBox tcoda 
         Height          =   405
         IMEMode         =   3  'DISABLE
         Left            =   1080
         PasswordChar    =   "*"
         TabIndex        =   0
         Top             =   2040
         Width           =   1455
      End
      Begin VB.CommandButton CmdDB 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Double Black"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   2040
         Picture         =   "FrmAcceso.frx":269DC0
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   3600
         Width           =   1095
      End
      Begin VB.CommandButton cmdCRM 
         BackColor       =   &H00FFFFFF&
         Caption         =   "CRM"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   855
         Left            =   840
         Picture         =   "FrmAcceso.frx":26A202
         Style           =   1  'Graphical
         TabIndex        =   3
         Top             =   4560
         Width           =   1095
      End
      Begin VB.Label Label2 
         BackColor       =   &H80000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Empresa :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   9
         Top             =   840
         Width           =   1095
      End
      Begin VB.Label Label1 
         BackColor       =   &H80000000&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo Autorización:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1080
         TabIndex        =   8
         Top             =   1560
         Width           =   1455
      End
      Begin VB.Label lblUsuario 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1080
         TabIndex        =   7
         Top             =   2520
         Width           =   1455
      End
      Begin VB.Label lblTipo 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   255
         Left            =   1080
         TabIndex        =   6
         Top             =   2880
         Width           =   1455
      End
      Begin VB.Image Image1 
         Height          =   630
         Left            =   120
         Picture         =   "FrmAcceso.frx":26A644
         Top             =   120
         Width           =   1170
      End
   End
End
Attribute VB_Name = "FrmAcceso"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub CmbEmp_LostFocus()
tcoda.Text = ""
lblUsuario.Caption = ""
lblTipo.Caption = ""
PUB_DSN_LOCAL = Trim(Right(CmbEmp.Text, 20))
ACCE_BDATOS = "SBO_STEELMARK"
Loc_TipoAcceso = 0
Loc_codcia_asoc = ""
CONEXION_GEN

End Sub

Private Sub Command1_Click()
End
End Sub

Private Sub Command2_Click()
If lblUsuario.Caption = "" Then
        Exit Sub
End If

Dim pcName As String
pcName = Environ("computername")
pub_cadena = "CALL SAP_OWN_ADDONS.usp_InsertLogAccesoFP ('FOTO PRODUCTO','" & Trim(lblUsuario.Caption) & "','" & LK_CLAVE & "','INGRESO A FOTO PRODUCTO', '" & pcName & "')"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)

Me.Hide
Load FrmFotoProd
FrmFotoProd.Show
End Sub

Private Sub Form_Load()
Loc_TipoAcceso = 0
CenterMe Me
PUB_RUTAFP = "\\192.168.1.6\SAP - Aplica\"
PUB_EMPRESAFP = "STEELMARK S.A."
PUB_EXT_CODIGO = Command
CmbEmp.AddItem "STEELMARK S.A." & String(80, " ") & "DSN_SAP"
CmbEmp.AddItem "STEELMARK SELVA S.A." & String(80, " ") & "DSN_SAP_SELVA"
CmbEmp.ListIndex = 0
PUB_DSN_LOCAL = Trim(Right(CmbEmp.Text, 20))
ACCE_BDATOS = "SBO_STEELMARK"
Loc_TipoAcceso = 0
Loc_codcia_asoc = ""
CONEXION_GEN
'Aplicar_skin Me

End Sub
Private Sub tcoda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  Loc_TipoAcceso = 0
  Loc_codcia_asoc = ""
  If Trim(tcoda.Text) = "" Then Exit Sub
  pub_cadena = "select nameOSB, GrupoUser, codautoriza, to_varchar(ifnull(ciaasoc,'')) ciaasoc from B1H_CSPS.ABRA_USEROSB where codautoriza= '" & Trim(tcoda.Text) & "'"
  Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
  If X.EOF Then
    MsgBox "Codigo de Autorizacion No Existe, Verificar", vbInformation, "Codigo"
    Azul tcoda, tcoda
    lblUsuario.Caption = ""
    lblTipo.Caption = ""
    Exit Sub
  End If
  lblUsuario.Caption = Trim(X!nameOSB)
  LK_CODUSU = Trim(X!nameOSB)
  Loc_GrupoUser = Nulo_Valor0(X!GrupoUser)
  LK_CLAVE = Trim(X!codautoriza)
  If Trim(X!ciaasoc) = "99" Then
    lblTipo.Caption = "01 - LOGISTICA"
    Loc_TipoAcceso = 1
    
    'If Nulo_Valor0(X!GrupoUser) = 1 Then
    '    Loc_TipoAcceso = 2
    'End If
    
'    CmdAutogenManual.Visible = True
'    CmdCS.Visible = True
  Else
    If Trim(X!ciaasoc) = "98" Then
        lblTipo.Caption = "02 - SEDES"
        Loc_codcia_asoc = Trim(X!ciaasoc)
        Loc_TipoAcceso = 3
    Else
        If Trim(X!ciaasoc) = "97" Then
            lblTipo.Caption = "02 - SEDES"
            Loc_codcia_asoc = Trim(X!ciaasoc)
            Loc_TipoAcceso = 4
        Else
            lblTipo.Caption = "02 - SEDES"
            Loc_codcia_asoc = Trim(X!ciaasoc)
            Loc_TipoAcceso = 2
        End If
    End If
  End If
  If Loc_codcia_asoc = "" Then
    Wre_filtro = ""
  Else
    Wre_filtro = "AND SEDE = '" & Loc_codcia_asoc & "'"
  End If
  

End If

End Sub

