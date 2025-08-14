VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form FrmTransfer 
   Caption         =   "Transfer Recomienda Sedes"
   ClientHeight    =   7275
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   11670
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   7275
   ScaleWidth      =   11670
   StartUpPosition =   3  'Windows Default
   Begin MSFlexGridLib.MSFlexGrid GridT 
      Height          =   4935
      Left            =   2040
      TabIndex        =   4
      Top             =   1320
      Width           =   9375
      _ExtentX        =   16536
      _ExtentY        =   8705
      _Version        =   393216
   End
   Begin VB.ListBox List1 
      Height          =   4335
      Left            =   0
      Style           =   1  'Checkbox
      TabIndex        =   2
      Top             =   1440
      Width           =   1815
   End
   Begin VB.ComboBox CmdOrigenO 
      Height          =   315
      Left            =   0
      Style           =   2  'Dropdown List
      TabIndex        =   1
      Top             =   360
      Width           =   1695
   End
   Begin VB.Label Etiq 
      Caption         =   "Sede(s) Destino :"
      Height          =   255
      Index           =   1
      Left            =   0
      TabIndex        =   3
      Top             =   1200
      Width           =   1575
   End
   Begin VB.Label Etiq 
      Caption         =   "Sede : Origen :"
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   1575
   End
End
Attribute VB_Name = "FrmTransfer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()

CenterMe Me



pub_cadena = "SELECT * FROM ABRA_SEDES WHERE Code NOT IN ('99','06','07','11')"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    CmdOrigenO.AddItem X!Name
X.MoveNext
Loop
   

End Sub
