VERSION 5.00
Begin VB.Form frmSplash 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   2745
   ClientLeft      =   255
   ClientTop       =   1410
   ClientWidth     =   5325
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   Icon            =   "frmSplash.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "frmSplash.frx":000C
   ScaleHeight     =   2745
   ScaleWidth      =   5325
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton Command1 
      Caption         =   "Salir"
      Height          =   375
      Left            =   3840
      TabIndex        =   8
      Top             =   840
      Width           =   735
   End
   Begin VB.CommandButton cmdaceptar 
      Caption         =   "Aceptar"
      Height          =   375
      Left            =   2640
      TabIndex        =   2
      Top             =   840
      Width           =   975
   End
   Begin VB.TextBox txtclave 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   1200
      PasswordChar    =   "*"
      TabIndex        =   1
      Top             =   840
      Width           =   1215
   End
   Begin VB.TextBox txtuser 
      Height          =   285
      Left            =   1200
      TabIndex        =   0
      Top             =   480
      Width           =   1215
   End
   Begin VB.Label lnombre 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   255
      Left            =   2640
      TabIndex        =   7
      Top             =   480
      Width           =   2055
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Clave:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   255
      Index           =   1
      Left            =   480
      TabIndex        =   6
      Top             =   840
      Width           =   735
   End
   Begin VB.Label Label1 
      BackStyle       =   0  'Transparent
      Caption         =   "Usuario:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00E0E0E0&
      Height          =   255
      Index           =   0
      Left            =   480
      TabIndex        =   5
      Top             =   480
      Width           =   735
   End
   Begin VB.Label Label2 
      BackStyle       =   0  'Transparent
      Caption         =   "Estado:"
      Height          =   255
      Left            =   2280
      TabIndex        =   4
      Top             =   120
      Width           =   855
   End
   Begin VB.Label lblestado 
      BackStyle       =   0  'Transparent
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3000
      TabIndex        =   3
      Top             =   120
      Width           =   2775
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit


Private Sub cmdaceptar_Click()

pub_cadena = "SELECT OUSR.USER_CODE, OUSR.U_NAME,ABRA_USEROSB.passw, ABRA_USEROSB.TIPOACCESO, ABRA_USEROSB.ciaasoc FROM OUSR, ABRA_USEROSB where (ABRA_USEROSB.USERosb = OUSR.USER_CODE) and OUSR.USER_CODE = '" & Trim(txtuser.Text) & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  MsgBox "Usuario Incorrecto.", 48
  Azul txtclave, txtclave
  Exit Sub
End If
If Trim(txtclave.Text) = "" Then
Exit Sub
End If
lnombre.Caption = Trim(X!U_NAME)
LK_TIPOACCESO = Val(X!TIPOACCESO)
LK_CODCIA_ASOC = Trim(X!ciaasoc)
If txtclave.Text = Trim(X!passw) Then
Else
  MsgBox "Clave Incorrecto.", 48
  Azul txtclave, txtclave
  Exit Sub
Exit Sub
End If
LK_CODUSU = Trim(X!USER_CODE)
If LK_TIPOACCESO = 7 Then
    Load FrmAddP
    Unload Me
    FrmAddP.Show 1
End If

If LK_TIPOACCESO = 8 Then
    Load FrmExpRuc
    Unload Me
    FrmExpRuc.Show 1
End If
MDIForm1.UpMae.Enabled = True
If LK_TIPOACCESO = 9 Or LK_TIPOACCESO = 10 Then
'    Load FrmAutorizaciones
'    Unload Me
'    FrmAutorizaciones.Show 1
    Load MDIForm1
    Unload Me
    If LK_TIPOACCESO = 10 Then
    MDIForm1.UpArt.Enabled = False
    MDIForm1.FAuto.Enabled = False
    
    Else
    MDIForm1.UpMae.Enabled = False
    End If
    
    MDIForm1.Show

Else
    Load MDIForm1
    Unload Me
    MDIForm1.Show
End If

End Sub

Private Sub Command1_Click()
  FinConexion
End Sub

Private Sub Form_Load()
CenterMe Me
frmSplash.Show
lblestado.Caption = "Conectandose a SAP Business One"
CONEXION_GEN
pub_cadena = "SELECT CompnyName  , CompnyAddr FROM OADM"
Set GEN = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
lblestado.Caption = GEN!CompnyName

End Sub

Private Sub Frame1_Click()
    Unload Me
End Sub

Private Sub txtclave_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
cmdaceptar.SetFocus
End If
End Sub

Private Sub txtuser_Change()
lnombre.Caption = ""
End Sub

Private Sub txtuser_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then Azul txtclave, txtclave

End Sub
