VERSION 5.00
Object = "{BDC217C8-ED16-11CD-956C-0000C04E4C0A}#1.1#0"; "TABCTL32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmBeginRepo 
   Caption         =   "SAP-Informatica 3A"
   ClientHeight    =   9390
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   12780
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   9390
   ScaleWidth      =   12780
   WindowState     =   2  'Maximized
   Begin TabDlg.SSTab SSTab1 
      Height          =   9495
      Left            =   3960
      TabIndex        =   1
      Top             =   120
      Width           =   7815
      _ExtentX        =   13785
      _ExtentY        =   16748
      _Version        =   393216
      Style           =   1
      TabHeight       =   520
      TabCaption(0)   =   "Articulos"
      TabPicture(0)   =   "FrmBegin.frx":0000
      Tab(0).ControlEnabled=   -1  'True
      Tab(0).Control(0)=   "lblArtis(0)"
      Tab(0).Control(0).Enabled=   0   'False
      Tab(0).Control(1)=   "lblArtis(1)"
      Tab(0).Control(1).Enabled=   0   'False
      Tab(0).Control(2)=   "lblArtis(2)"
      Tab(0).Control(2).Enabled=   0   'False
      Tab(0).Control(3)=   "lblArtis(3)"
      Tab(0).Control(3).Enabled=   0   'False
      Tab(0).Control(4)=   "lblArtis(4)"
      Tab(0).Control(4).Enabled=   0   'False
      Tab(0).Control(5)=   "lblArtis(5)"
      Tab(0).Control(5).Enabled=   0   'False
      Tab(0).Control(6)=   "lblArtis(6)"
      Tab(0).Control(6).Enabled=   0   'False
      Tab(0).Control(7)=   "Text1"
      Tab(0).Control(7).Enabled=   0   'False
      Tab(0).Control(8)=   "List2"
      Tab(0).Control(8).Enabled=   0   'False
      Tab(0).Control(9)=   "CmbGrupo1"
      Tab(0).Control(9).Enabled=   0   'False
      Tab(0).Control(10)=   "CmbGrupo2"
      Tab(0).Control(10).Enabled=   0   'False
      Tab(0).Control(11)=   "CmbGrupo3"
      Tab(0).Control(11).Enabled=   0   'False
      Tab(0).Control(12)=   "CmbGrupo4"
      Tab(0).Control(12).Enabled=   0   'False
      Tab(0).ControlCount=   13
      TabCaption(1)   =   "Socios de Negocios"
      TabPicture(1)   =   "FrmBegin.frx":001C
      Tab(1).ControlEnabled=   0   'False
      Tab(1).ControlCount=   0
      TabCaption(2)   =   "Usuarios/Vendedores"
      TabPicture(2)   =   "FrmBegin.frx":0038
      Tab(2).ControlEnabled=   0   'False
      Tab(2).ControlCount=   0
      Begin VB.ComboBox CmbGrupo4 
         Height          =   315
         Left            =   4080
         TabIndex        =   28
         Text            =   "Combo1"
         Top             =   4200
         Width           =   3135
      End
      Begin VB.ComboBox CmbGrupo3 
         Height          =   315
         Left            =   120
         TabIndex        =   26
         Text            =   "Combo1"
         Top             =   4200
         Width           =   3135
      End
      Begin VB.ComboBox CmbGrupo2 
         Height          =   315
         Left            =   4080
         TabIndex        =   24
         Text            =   "Combo1"
         Top             =   3600
         Width           =   3135
      End
      Begin VB.ComboBox CmbGrupo1 
         Height          =   315
         Left            =   120
         TabIndex        =   22
         Text            =   "Combo1"
         Top             =   3600
         Width           =   3135
      End
      Begin VB.ListBox List2 
         Height          =   1860
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   15
         Top             =   1200
         Width           =   7455
      End
      Begin VB.TextBox Text1 
         Height          =   285
         Left            =   120
         TabIndex        =   14
         Text            =   "Text1"
         Top             =   600
         Width           =   1815
      End
      Begin VB.Label lblArtis 
         Caption         =   "Grupo 4"
         Height          =   255
         Index           =   6
         Left            =   4200
         TabIndex        =   27
         Top             =   3960
         Width           =   1335
      End
      Begin VB.Label lblArtis 
         Caption         =   "Grupo 3"
         Height          =   255
         Index           =   5
         Left            =   120
         TabIndex        =   25
         Top             =   3960
         Width           =   1095
      End
      Begin VB.Label lblArtis 
         Caption         =   "Grupo 2"
         Height          =   255
         Index           =   4
         Left            =   4200
         TabIndex        =   23
         Top             =   3360
         Width           =   1335
      End
      Begin VB.Label lblArtis 
         Caption         =   "Grupo 1"
         Height          =   255
         Index           =   3
         Left            =   120
         TabIndex        =   21
         Top             =   3360
         Width           =   1095
      End
      Begin VB.Label lblArtis 
         Caption         =   "Categorias."
         Height          =   255
         Index           =   2
         Left            =   3000
         TabIndex        =   20
         Top             =   3120
         Width           =   1095
      End
      Begin VB.Label lblArtis 
         Caption         =   "Lista de Articulos :"
         Height          =   255
         Index           =   1
         Left            =   240
         TabIndex        =   16
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label lblArtis 
         Caption         =   "Cod.Articulo:"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   13
         Top             =   360
         Width           =   1095
      End
   End
   Begin VB.Frame FrmFil1 
      Caption         =   "Parametros Generales :"
      Height          =   9615
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   3735
      Begin VB.Frame Frame1 
         Caption         =   "Estado Conexion SAP Business ONE"
         Height          =   2775
         Left            =   240
         TabIndex        =   17
         Top             =   6360
         Width           =   3375
         Begin VB.CommandButton Command1 
            Caption         =   "Conectar"
            Height          =   375
            Left            =   480
            TabIndex        =   18
            Top             =   360
            Width           =   2175
         End
         Begin VB.Label LBLGEN 
            Alignment       =   2  'Center
            Caption         =   "<>"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   1080
            TabIndex        =   19
            Top             =   1440
            Width           =   1215
         End
      End
      Begin VB.Frame FraAlm 
         Height          =   2775
         Left            =   120
         TabIndex        =   9
         Top             =   1680
         Width           =   3495
         Begin VB.ListBox List1 
            Height          =   2205
            Left            =   120
            TabIndex        =   12
            Top             =   360
            Width           =   3255
         End
         Begin VB.OptionButton OpModoEmp 
            Caption         =   "Almacenes"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   1920
            TabIndex        =   11
            Top             =   120
            Width           =   1335
         End
         Begin VB.OptionButton OpModoEmp 
            Caption         =   "Empresa"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   120
            TabIndex        =   10
            Top             =   120
            Width           =   1335
         End
      End
      Begin VB.OptionButton OpFec 
         Caption         =   "Fec. Vcto."
         Height          =   255
         Index           =   2
         Left            =   120
         TabIndex        =   6
         Top             =   720
         Width           =   1815
      End
      Begin VB.OptionButton OpFec 
         Caption         =   "Fec. Documento."
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   5
         Top             =   480
         Width           =   1935
      End
      Begin VB.OptionButton OpFec 
         Caption         =   "Fec. Contabilizacion."
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   4
         Top             =   240
         Value           =   -1  'True
         Width           =   1935
      End
      Begin MSMask.MaskEdBox txtCampo2 
         Height          =   285
         Left            =   1920
         TabIndex        =   2
         Top             =   1320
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
      Begin MSMask.MaskEdBox txtCampo1 
         Height          =   285
         Left            =   240
         TabIndex        =   3
         Top             =   1320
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
      Begin VB.Label lblFiltroR 
         Caption         =   "Fec. Final :"
         Height          =   255
         Index           =   1
         Left            =   2040
         TabIndex        =   8
         Top             =   1080
         Width           =   855
      End
      Begin VB.Label lblFiltroR 
         Caption         =   "Fec. Inicial:"
         Height          =   255
         Index           =   0
         Left            =   240
         TabIndex        =   7
         Top             =   1080
         Width           =   855
      End
   End
End
Attribute VB_Name = "FrmBeginRepo"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Combo1_Change()

End Sub

