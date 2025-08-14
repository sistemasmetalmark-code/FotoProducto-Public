VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "Msflxgrd.ocx"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmRegAuto 
   Caption         =   "Form1"
   ClientHeight    =   7815
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9870
   LinkTopic       =   "Form1"
   ScaleHeight     =   7815
   ScaleWidth      =   9870
   StartUpPosition =   3  'Windows Default
   Begin VB.ListBox List1 
      Height          =   2790
      Left            =   5760
      TabIndex        =   5
      Top             =   3720
      Width           =   3615
   End
   Begin VB.TextBox Text1 
      Height          =   4095
      Left            =   0
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   3600
      Width           =   5535
   End
   Begin MSFlexGridLib.MSFlexGrid MSFlexGrid1 
      Height          =   2895
      Left            =   0
      TabIndex        =   2
      Top             =   600
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   5106
      _Version        =   393216
   End
   Begin VB.ComboBox Combo1 
      Height          =   315
      Left            =   840
      TabIndex        =   1
      Text            =   "Combo1"
      Top             =   120
      Width           =   2415
   End
   Begin MSMask.MaskEdBox txtFecha 
      Height          =   285
      Left            =   4560
      TabIndex        =   3
      Top             =   120
      Width           =   1215
      _ExtentX        =   2143
      _ExtentY        =   503
      _Version        =   393216
      BackColor       =   14737632
      ForeColor       =   128
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      PromptChar      =   "_"
   End
   Begin VB.Label lblg 
      Caption         =   "Fecha :"
      Height          =   255
      Index           =   1
      Left            =   3720
      TabIndex        =   6
      Top             =   120
      Width           =   735
   End
   Begin VB.Label lblg 
      Caption         =   "Empresa :"
      Height          =   255
      Index           =   0
      Left            =   0
      TabIndex        =   0
      Top             =   120
      Width           =   735
   End
End
Attribute VB_Name = "FrmRegAuto"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Form_Load()
 txtFecha.Text = Format(Now, "dd/mm/yyyy")
 txtFecha.Mask = "##/##/####"
 
End Sub
