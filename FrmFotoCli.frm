VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.ocx"
Begin VB.Form FrmFotoCliente 
   Caption         =   "Foto del Cliente"
   ClientHeight    =   9690
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   19755
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   9690
   ScaleWidth      =   19755
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox CheSNF 
      Caption         =   "Ir SN."
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   495
      Left            =   4560
      TabIndex        =   118
      Top             =   960
      Width           =   855
   End
   Begin MSFlexGridLib.MSFlexGrid GridD1 
      Height          =   5415
      Left            =   120
      TabIndex        =   89
      Top             =   4200
      Width           =   6735
      _ExtentX        =   11880
      _ExtentY        =   9551
      _Version        =   393216
      Rows            =   3
      Cols            =   3
      FixedRows       =   2
      FixedCols       =   0
      BackColorFixed  =   8421376
      ForeColorFixed  =   16777215
      GridColorFixed  =   8421376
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
   Begin VB.Frame Fralista 
      Height          =   1455
      Left            =   3600
      TabIndex        =   103
      Top             =   7920
      Visible         =   0   'False
      Width           =   3375
      Begin VB.CommandButton CmdCB 
         Caption         =   "Cerrar"
         Height          =   375
         Left            =   2520
         TabIndex        =   105
         Top             =   960
         Width           =   735
      End
      Begin VB.ComboBox CmbLista 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   30
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   104
         Top             =   360
         Width           =   3255
      End
      Begin ACTIVESKINLibCtl.SkinLabel LblNombus 
         Height          =   615
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":0000
         TabIndex        =   106
         Top             =   720
         Width           =   2415
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":0064
         TabIndex        =   107
         Top             =   1800
         Visible         =   0   'False
         Width           =   3135
      End
      Begin ACTIVESKINLibCtl.SkinLabel LblDescrip 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":010A
         TabIndex        =   108
         Top             =   120
         Width           =   2655
      End
   End
   Begin VB.Frame Frame5 
      Height          =   5295
      Left            =   6960
      TabIndex        =   92
      Top             =   4320
      Width           =   12735
      Begin MSFlexGridLib.MSFlexGrid gridProd 
         Height          =   2175
         Left            =   120
         TabIndex        =   95
         Top             =   3000
         Width           =   12495
         _ExtentX        =   22040
         _ExtentY        =   3836
         _Version        =   393216
         Rows            =   4
         Cols            =   1
         FixedCols       =   0
         BackColorFixed  =   8421376
         ForeColorFixed  =   16777215
         GridColorFixed  =   12961418
         AllowUserResizing=   1
         Appearance      =   0
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Tahoma"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin MSFlexGridLib.MSFlexGrid gridDoc 
         Height          =   2295
         Left            =   5760
         TabIndex        =   99
         Top             =   480
         Width           =   6855
         _ExtentX        =   12091
         _ExtentY        =   4048
         _Version        =   393216
         Rows            =   4
         Cols            =   1
         FixedCols       =   0
         BackColorFixed  =   8421376
         ForeColorFixed  =   16777215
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
      Begin VB.ListBox ListaPro 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   270
         Left            =   6720
         TabIndex        =   115
         Top             =   4560
         Visible         =   0   'False
         Width           =   4695
      End
      Begin VB.ComboBox CmbSede 
         Height          =   315
         Left            =   1680
         Style           =   2  'Dropdown List
         TabIndex        =   110
         Top             =   4920
         Visible         =   0   'False
         Width           =   2655
      End
      Begin VB.TextBox tPerMes 
         Height          =   285
         Left            =   1320
         TabIndex        =   109
         Text            =   "6"
         Top             =   4440
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ComboBox CmbFre 
         Height          =   315
         ItemData        =   "FrmFotoCli.frx":016E
         Left            =   1080
         List            =   "FrmFotoCli.frx":017B
         Style           =   2  'Dropdown List
         TabIndex        =   93
         Top             =   120
         Width           =   1815
      End
      Begin MSFlexGridLib.MSFlexGrid gridvd 
         Height          =   2295
         Left            =   120
         TabIndex        =   94
         Top             =   480
         Width           =   5535
         _ExtentX        =   9763
         _ExtentY        =   4048
         _Version        =   393216
         Rows            =   4
         Cols            =   1
         FixedRows       =   3
         FixedCols       =   0
         BackColorFixed  =   8421376
         ForeColorFixed  =   16777215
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
      Begin ACTIVESKINLibCtl.SkinLabel LblNom 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "FrmFotoCli.frx":01AE
         TabIndex        =   96
         Top             =   7500
         Width           =   6135
      End
      Begin ACTIVESKINLibCtl.SkinLabel VErSede 
         Height          =   255
         Left            =   3600
         OleObjectBlob   =   "FrmFotoCli.frx":0212
         TabIndex        =   97
         Top             =   120
         Width           =   2175
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel16 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":0272
         TabIndex        =   98
         Top             =   2760
         Width           =   1815
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel13 
         Height          =   255
         Left            =   5880
         OleObjectBlob   =   "FrmFotoCli.frx":02FA
         TabIndex        =   100
         Top             =   240
         Width           =   1695
      End
      Begin ACTIVESKINLibCtl.SkinLabel lan 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":037E
         TabIndex        =   101
         Top             =   120
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel lan 
         Height          =   255
         Index           =   1
         Left            =   3000
         OleObjectBlob   =   "FrmFotoCli.frx":03F2
         TabIndex        =   102
         Top             =   120
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel18 
         Height          =   255
         Left            =   360
         OleObjectBlob   =   "FrmFotoCli.frx":045C
         TabIndex        =   111
         Top             =   4920
         Visible         =   0   'False
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel17 
         Height          =   255
         Left            =   1800
         OleObjectBlob   =   "FrmFotoCli.frx":04DE
         TabIndex        =   112
         Top             =   4440
         Visible         =   0   'False
         Width           =   615
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel6 
         Height          =   255
         Left            =   360
         OleObjectBlob   =   "FrmFotoCli.frx":0546
         TabIndex        =   113
         Top             =   4440
         Visible         =   0   'False
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel9 
         Height          =   375
         Left            =   3720
         OleObjectBlob   =   "FrmFotoCli.frx":05BE
         TabIndex        =   114
         Top             =   4440
         Visible         =   0   'False
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel7 
         Height          =   255
         Left            =   4440
         OleObjectBlob   =   "FrmFotoCli.frx":063C
         TabIndex        =   116
         Top             =   4680
         Visible         =   0   'False
         Width           =   375
      End
      Begin ACTIVESKINLibCtl.SkinLabel lbldetalle 
         Height          =   255
         Left            =   6000
         OleObjectBlob   =   "FrmFotoCli.frx":06A4
         TabIndex        =   117
         Top             =   4560
         Width           =   3495
      End
   End
   Begin MSComctlLib.ProgressBar pb 
      Height          =   255
      Left            =   7560
      TabIndex        =   91
      Top             =   1440
      Visible         =   0   'False
      Width           =   10095
      _ExtentX        =   17806
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin VB.TextBox tcoda 
      Height          =   405
      IMEMode         =   3  'DISABLE
      Left            =   1200
      PasswordChar    =   "*"
      TabIndex        =   87
      Top             =   6000
      Visible         =   0   'False
      Width           =   1455
   End
   Begin VB.Frame FramCabe 
      Height          =   2175
      Left            =   0
      TabIndex        =   61
      Top             =   1800
      Width           =   6855
      Begin VB.TextBox Text6 
         Height          =   285
         Left            =   2640
         TabIndex        =   65
         Top             =   3000
         Visible         =   0   'False
         Width           =   3975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   8
         Left            =   2640
         OleObjectBlob   =   "FrmFotoCli.frx":0708
         TabIndex        =   83
         Top             =   2790
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.CommandButton CmdActualizar 
         Caption         =   "Actualizar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   5640
         TabIndex        =   73
         Top             =   0
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox t_codigo 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   72
         Top             =   360
         Width           =   1695
      End
      Begin VB.ListBox LisCont 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1110
         Left            =   120
         TabIndex        =   71
         Top             =   2160
         Visible         =   0   'False
         Width           =   2415
      End
      Begin VB.TextBox tRuc 
         Height          =   285
         Left            =   120
         TabIndex        =   70
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox tdir 
         Height          =   285
         Left            =   120
         TabIndex        =   69
         Top             =   960
         Width           =   5055
      End
      Begin VB.TextBox tCumple 
         Height          =   285
         Left            =   1440
         TabIndex        =   68
         Top             =   1680
         Width           =   1215
      End
      Begin VB.TextBox Text4 
         Height          =   285
         Left            =   2640
         TabIndex        =   67
         Top             =   2520
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox Text5 
         Height          =   285
         Left            =   3960
         TabIndex        =   66
         Top             =   2520
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.TextBox Text7 
         Height          =   285
         Left            =   5400
         TabIndex        =   64
         Top             =   2520
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.TextBox Text8 
         Height          =   285
         Left            =   1560
         TabIndex        =   63
         Top             =   3600
         Visible         =   0   'False
         Width           =   5175
      End
      Begin VB.TextBox tWeb 
         Height          =   285
         Left            =   2760
         TabIndex        =   62
         Top             =   1680
         Visible         =   0   'False
         Width           =   2415
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   0
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":0774
         TabIndex        =   74
         Top             =   120
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel LblProducto 
         Height          =   615
         Left            =   1920
         OleObjectBlob   =   "FrmFotoCli.frx":07EA
         TabIndex        =   75
         Top             =   240
         Width           =   4815
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   1
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":084E
         TabIndex        =   76
         Top             =   1920
         Visible         =   0   'False
         Width           =   2415
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   2
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":08D4
         TabIndex        =   77
         Top             =   1440
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   3
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":0940
         TabIndex        =   78
         Top             =   720
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   4
         Left            =   1560
         OleObjectBlob   =   "FrmFotoCli.frx":09B2
         TabIndex        =   79
         Top             =   1440
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   5
         Left            =   2640
         OleObjectBlob   =   "FrmFotoCli.frx":0A28
         TabIndex        =   80
         Top             =   2040
         Visible         =   0   'False
         Width           =   1935
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   6
         Left            =   2640
         OleObjectBlob   =   "FrmFotoCli.frx":0AB2
         TabIndex        =   81
         Top             =   2280
         Visible         =   0   'False
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   7
         Left            =   3960
         OleObjectBlob   =   "FrmFotoCli.frx":0B26
         TabIndex        =   82
         Top             =   2280
         Visible         =   0   'False
         Width           =   975
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   9
         Left            =   5400
         OleObjectBlob   =   "FrmFotoCli.frx":0B9A
         TabIndex        =   84
         Top             =   2280
         Visible         =   0   'False
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   10
         Left            =   1560
         OleObjectBlob   =   "FrmFotoCli.frx":0C10
         TabIndex        =   85
         Top             =   3360
         Visible         =   0   'False
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
         Height          =   255
         Index           =   11
         Left            =   2880
         OleObjectBlob   =   "FrmFotoCli.frx":0C82
         TabIndex        =   86
         Top             =   1440
         Visible         =   0   'False
         Width           =   975
      End
   End
   Begin VB.ComboBox CmdSede 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   360
      Left            =   4440
      Style           =   2  'Dropdown List
      TabIndex        =   58
      Top             =   240
      Width           =   2415
   End
   Begin VB.CommandButton CmdMostrar 
      Caption         =   "Buscar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   810
      Left            =   5400
      Picture         =   "FrmFotoCli.frx":0CF4
      Style           =   1  'Graphical
      TabIndex        =   57
      Top             =   720
      Width           =   1455
   End
   Begin VB.Frame FraFV 
      Caption         =   "Frec-Vis"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Index           =   0
      Left            =   120
      TabIndex        =   51
      Top             =   120
      Width           =   975
      Begin VB.CheckBox CheIFV 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   240
         TabIndex        =   56
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox CheIFV 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   2
         Left            =   240
         TabIndex        =   55
         Top             =   480
         Width           =   615
      End
      Begin VB.CheckBox CheIFV 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   240
         TabIndex        =   54
         Top             =   720
         Width           =   615
      End
      Begin VB.CheckBox CheIFV 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   240
         TabIndex        =   53
         Top             =   960
         Width           =   615
      End
      Begin VB.CheckBox CheIFV 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   5
         Left            =   240
         TabIndex        =   52
         Top             =   1200
         Width           =   615
      End
   End
   Begin VB.Frame FraFV 
      Caption         =   "D-Morsid."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Index           =   1
      Left            =   1200
      TabIndex        =   45
      Top             =   120
      Width           =   975
      Begin VB.CheckBox CheIEM 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   5
         Left            =   240
         TabIndex        =   50
         Top             =   1200
         Width           =   615
      End
      Begin VB.CheckBox CheIEM 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   240
         TabIndex        =   49
         Top             =   960
         Width           =   615
      End
      Begin VB.CheckBox CheIEM 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   240
         TabIndex        =   48
         Top             =   720
         Width           =   615
      End
      Begin VB.CheckBox CheIEM 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   2
         Left            =   240
         TabIndex        =   47
         Top             =   480
         Width           =   615
      End
      Begin VB.CheckBox CheIEM 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   240
         TabIndex        =   46
         Top             =   240
         Width           =   615
      End
   End
   Begin VB.Frame FraFV 
      Caption         =   "%Ut.Brut."
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Index           =   2
      Left            =   2280
      TabIndex        =   39
      Top             =   120
      Width           =   975
      Begin VB.CheckBox CheIUB 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   240
         TabIndex        =   44
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox CheIUB 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   2
         Left            =   240
         TabIndex        =   43
         Top             =   480
         Width           =   615
      End
      Begin VB.CheckBox CheIUB 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   240
         TabIndex        =   42
         Top             =   720
         Width           =   615
      End
      Begin VB.CheckBox CheIUB 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   240
         TabIndex        =   41
         Top             =   960
         Width           =   615
      End
      Begin VB.CheckBox CheIUB 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   5
         Left            =   240
         TabIndex        =   40
         Top             =   1200
         Width           =   615
      End
   End
   Begin VB.Frame FraFV 
      Caption         =   "Pareto"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1575
      Index           =   3
      Left            =   3360
      TabIndex        =   33
      Top             =   120
      Width           =   975
      Begin VB.CheckBox CheIPS 
         Caption         =   "1"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   1
         Left            =   240
         TabIndex        =   38
         Top             =   240
         Width           =   615
      End
      Begin VB.CheckBox CheIPS 
         Caption         =   "2"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   2
         Left            =   240
         TabIndex        =   37
         Top             =   480
         Width           =   615
      End
      Begin VB.CheckBox CheIPS 
         Caption         =   "3"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   3
         Left            =   240
         TabIndex        =   36
         Top             =   720
         Width           =   615
      End
      Begin VB.CheckBox CheIPS 
         Caption         =   "4"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   4
         Left            =   240
         TabIndex        =   35
         Top             =   960
         Width           =   615
      End
      Begin VB.CheckBox CheIPS 
         Caption         =   "5"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   240
         Index           =   5
         Left            =   240
         TabIndex        =   34
         Top             =   1200
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdCerrar 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   585
      Left            =   13200
      Picture         =   "FrmFotoCli.frx":1136
      Style           =   1  'Graphical
      TabIndex        =   0
      Top             =   8160
      Width           =   465
   End
   Begin VB.Frame Frame4 
      Height          =   1455
      Left            =   18360
      TabIndex        =   15
      Top             =   8760
      Visible         =   0   'False
      Width           =   4095
      Begin VB.CheckBox CheResumen 
         Caption         =   "R"
         Height          =   195
         Left            =   3240
         TabIndex        =   24
         Top             =   1200
         Width           =   495
      End
      Begin VB.CheckBox CheInd 
         Caption         =   "Mostrar Indcador % Disp."
         Height          =   615
         Left            =   1920
         TabIndex        =   23
         Top             =   480
         Value           =   1  'Checked
         Width           =   975
      End
      Begin VB.CommandButton CmdGrfSede 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   3120
         Picture         =   "FrmFotoCli.frx":1280
         Style           =   1  'Graphical
         TabIndex        =   22
         Top             =   600
         Width           =   585
      End
      Begin VB.CommandButton CmdGRaf2 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   1200
         Picture         =   "FrmFotoCli.frx":16C2
         Style           =   1  'Graphical
         TabIndex        =   19
         Top             =   600
         Width           =   585
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   375
         Left            =   120
         OleObjectBlob   =   "FrmFotoCli.frx":1B04
         TabIndex        =   17
         Top             =   120
         Width           =   855
      End
      Begin VB.CommandButton CmdGRaf 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   585
         Left            =   240
         Picture         =   "FrmFotoCli.frx":1B84
         Style           =   1  'Graphical
         TabIndex        =   16
         Top             =   600
         Width           =   585
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   375
         Left            =   1080
         OleObjectBlob   =   "FrmFotoCli.frx":1FC6
         TabIndex        =   18
         Top             =   120
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   375
         Left            =   2880
         OleObjectBlob   =   "FrmFotoCli.frx":204A
         TabIndex        =   21
         Top             =   120
         Width           =   1095
      End
   End
   Begin ACTIVESKINLibCtl.SkinLabel lmsg 
      Height          =   255
      Left            =   13560
      OleObjectBlob   =   "FrmFotoCli.frx":20D2
      TabIndex        =   14
      Top             =   7800
      Visible         =   0   'False
      Width           =   4095
   End
   Begin VB.Frame Frame1 
      Caption         =   "Indicadores :"
      Height          =   1215
      Left            =   18360
      TabIndex        =   1
      Top             =   7800
      Width           =   18375
      Begin VB.CheckBox CheExc 
         Caption         =   "Mostrar Excel."
         Height          =   255
         Left            =   5280
         TabIndex        =   32
         Top             =   720
         Width           =   1335
      End
      Begin VB.ComboBox CmbMFin 
         Height          =   315
         ItemData        =   "FrmFotoCli.frx":2180
         Left            =   6480
         List            =   "FrmFotoCli.frx":21A2
         TabIndex        =   30
         Text            =   "0.00"
         Top             =   360
         Width           =   1335
      End
      Begin VB.ComboBox CmbMini 
         Height          =   315
         ItemData        =   "FrmFotoCli.frx":220E
         Left            =   5040
         List            =   "FrmFotoCli.frx":2227
         TabIndex        =   28
         Text            =   "0.00"
         Top             =   360
         Width           =   1335
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel19 
         Height          =   255
         Index           =   0
         Left            =   5160
         OleObjectBlob   =   "FrmFotoCli.frx":2270
         TabIndex        =   29
         Top             =   120
         Width           =   1575
      End
      Begin VB.OptionButton OpFil 
         Caption         =   "Mensual"
         Height          =   255
         Index           =   1
         Left            =   3960
         TabIndex        =   27
         Top             =   600
         Value           =   -1  'True
         Width           =   1095
      End
      Begin VB.OptionButton OpFil 
         Caption         =   "Semanal"
         Height          =   255
         Index           =   0
         Left            =   3960
         TabIndex        =   26
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         Caption         =   "Balance D."
         Height          =   735
         Left            =   9600
         TabIndex        =   25
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CheckBox CheExcel 
         Caption         =   "Mostra en Excel"
         Height          =   255
         Left            =   9600
         TabIndex        =   20
         Top             =   360
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton CmdPareto 
         Caption         =   "Pareto 20%"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   9960
         TabIndex        =   13
         Top             =   240
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdParetoNeg 
         Caption         =   "Pareto -1%"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   10200
         TabIndex        =   12
         Top             =   240
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.CommandButton CmdFAcRes 
         Caption         =   "Fac.Res/Abiert."
         Height          =   400
         Left            =   9840
         TabIndex        =   11
         Top             =   120
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdRoc 
         Caption         =   "Riesgo O/C"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   9960
         TabIndex        =   10
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton CmdSV 
         Caption         =   "Sob/ProyxValor"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   9840
         TabIndex        =   9
         Top             =   360
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton CmdQeb 
         Caption         =   "% Pro.Qeb"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   10080
         TabIndex        =   8
         Top             =   720
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton CmdSobreProy 
         Caption         =   "Sob/Proy"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   9840
         TabIndex        =   7
         Top             =   220
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdCrit 
         Caption         =   "Criticos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   9840
         TabIndex        =   6
         Top             =   240
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdQuiebre 
         Caption         =   "Mostar Clie. Quiebre"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   7920
         TabIndex        =   5
         Top             =   360
         Width           =   1695
      End
      Begin VB.CommandButton CmdOCA 
         Caption         =   "Top Clientes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   1440
         TabIndex        =   4
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdAltaRot 
         Caption         =   "Top CA"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   2640
         TabIndex        =   3
         Top             =   360
         Width           =   1095
      End
      Begin VB.CommandButton CmdProyN 
         Caption         =   "Mas de 1 Sede"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   400
         Left            =   120
         TabIndex        =   2
         Top             =   360
         Width           =   1215
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel19 
         Height          =   255
         Index           =   1
         Left            =   3960
         OleObjectBlob   =   "FrmFotoCli.frx":22F4
         TabIndex        =   31
         Top             =   120
         Width           =   855
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   16920
      OleObjectBlob   =   "FrmFotoCli.frx":2368
      Top             =   -120
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel1 
      Height          =   255
      Index           =   12
      Left            =   4560
      OleObjectBlob   =   "FrmFotoCli.frx":259C
      TabIndex        =   59
      Top             =   0
      Width           =   495
   End
   Begin MSFlexGridLib.MSFlexGrid GridCli 
      Height          =   3975
      Left            =   6960
      TabIndex        =   60
      Top             =   240
      Width           =   12735
      _ExtentX        =   22463
      _ExtentY        =   7011
      _Version        =   393216
      Rows            =   3
      Cols            =   3
      FixedCols       =   0
      BackColorFixed  =   4210688
      ForeColorFixed  =   16777215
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
   Begin ACTIVESKINLibCtl.SkinLabel lblper 
      Height          =   270
      Left            =   120
      OleObjectBlob   =   "FrmFotoCli.frx":2604
      TabIndex        =   88
      Top             =   3960
      Width           =   6375
   End
   Begin ACTIVESKINLibCtl.SkinLabel SkinLabel8 
      Height          =   630
      Left            =   240
      OleObjectBlob   =   "FrmFotoCli.frx":2672
      TabIndex        =   90
      Top             =   6000
      Visible         =   0   'False
      Width           =   855
   End
End
Attribute VB_Name = "FrmFotoCliente"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim cade_cia As String
Dim lk_PorSede As String
Dim lk_NroMeses As Integer
Dim loc_lisCat As String
'Dim Loc_TipoAcceso As Integer
Dim Wre_filtro As String
Dim loc_CodCli_SAP  As String
Dim lk_fecha_newper As Date

Private Sub Check1_Click()

End Sub

Private Sub CmbFre_Click()
 Vta_MstDetalleVta loc_CodCli_SAP, Trim(GridD1.TextMatrix(0, GridD1.Col)), Val(Left(CmbFre.Text, 1)), -1
 
End Sub

Private Sub CmbLista_Click()
t_codigo.Text = Trim(Right(CmbLista.Text, 16))
LblNombus.Caption = Trim(Right(CmbLista.Text, 16)) & Chr(13) & Left(CmbLista.Text, 40)
t_codigo_KeyPress 13
CmdActualizar_Click
End Sub

Private Sub CmbSede_LostFocus()
If Left(cmbSede.Text, 3) = "(*)" Then
lk_PorSede = ""
Else
lk_PorSede = Trim(Right(cmbSede.Text, 10))
End If
End Sub

Private Sub CmdActualizar_Click()
On Error GoTo sale
Dim wsVtaCA As Currency
Dim wiPareto As Integer
Dim wPorSem  As Currency
Dim wPorFre  As Currency
Dim wResul  As Currency
Dim wIndSemaf  As Integer
Dim WPORQ As Currency
Dim wstock  As Currency
Dim wstsem  As Currency
Dim i As Integer
Dim iCia  As Integer
Dim codCia As String
Dim LK_CODCIA_ASOC As String
Dim WS_CIAALM As String
Dim WS_CIACONTABLE  As String
Dim wsstock  As Currency
If Trim(t_codigo.Text) = "" Then Exit Sub
loc_CodCli_SAP = Trim(t_codigo.Text)
t_codigo_KeyPress 13
' Tipo de Dato
'1   Stock LO
'2   Stock CO
'3   Smin
'4   Promed
'5   Sema
'6   Proy
'7   Cat
'8   Frec
'9   Semaf
'10  top100
'11  OC
'12  TP
'13  VD
'14  VM
'select sum(x.Monto_vta) from (
' select  sum(doctotal) as Monto_vta from vwu_Abra_VentasAcumuladas
' where sede = '03' and
' (cardcode = 'C10415706397' ) and docdate >= '16/03/2014 '
' Union All
' select  sum(doctotal) as Monto_vta from vwu_Abra_VentasAcumuladas
' where sede = '03' and
' (U_SYP_CODPROFLET = 'C10415706397' ) and docdate >= '16/03/2014 ' ) as x
 
 
'GridCabeD1
' GridCabeD1 ' limpiar
GridD1.Visible = False
DoEvents
Screen.MousePointer = 13
codCia = ""
pb.Visible = True
DoEvents
pb.Min = 0
pb.Max = 25
pb.Value = 0
'GoTo fingrid
For i = 1 To 25
pb.Value = pb.Value + 1
  If Val(GridD1.TextMatrix(i, 0)) = 0 Then GoTo avaotro
  If Val(GridD1.TextMatrix(i, 0)) = -1 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
            codCia = GridD1.TextMatrix(0, iCia)
'            C10415706397
            wsVtaCA = 0
            pub_cadena = "select  sum(doctotal) as Monto_vta from vwu_Abra_VentasAcumuladas where sede = '" & codCia & "' and (U_SYP_CODPROFLET <> cardcode)  AND U_SYP_CODPROFLET = '" & loc_CodCli_SAP & "' and docdate >= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' "
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
               wsVtaCA = Nulo_Valor0(X!Monto_vta)
            End If
            
            pub_cadena = "select  sum(doctotal) as Monto_vta from vwu_Abra_VentasAcumuladas where sede = '" & codCia & "' and cardcode = '" & loc_CodCli_SAP & "' and docdate >= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' "
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
               wsstock = Nulo_Valor0(X!Monto_vta)
               If Val(wsstock) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(wsstock, "###,###.00") Else GridD1.TextMatrix(i, iCia) = "-"
            End If
            pub_cadena = "select  tipoventa ,sum(doctotal) as Monto_vta from vwu_Abra_VentasAcumuladas where sede = '" & codCia & "' and cardcode = '" & loc_CodCli_SAP & "' and docdate >= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' group by tipoventa"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            Do Until X.EOF
                wsstock = Nulo_Valor0(X!Monto_vta)
                If X!tipoventa = "Contado" Then
                   If Val(wsstock) <> 0 Then GridD1.TextMatrix(4, iCia) = Format(wsstock, "###,###.00") Else GridD1.TextMatrix(4, iCia) = "-"
                ElseIf X!tipoventa = "Credito" Then
                   If Val(wsstock) <> 0 Then GridD1.TextMatrix(5, iCia) = Format(wsstock, "###,###.00") Else GridD1.TextMatrix(5, iCia) = "-"
                Else
                   If Val(wsstock) <> 0 Then GridD1.TextMatrix(3, iCia) = Format(wsstock, "###,###.00") Else GridD1.TextMatrix(3, iCia) = "-"
                End If
              X.MoveNext
             Loop
             If Val(wsVtaCA) <> 0 Then GridD1.TextMatrix(6, iCia) = Format(wsVtaCA, "###,###.00") Else GridD1.TextMatrix(6, iCia) = "-"
             
             
             
'GridD1.TextMatrix(11, 1) = "Lim.Credito:"
'GridD1.TextMatrix(11, 0) = 7
'GridD1.TextMatrix(12, 1) = "Condición:"
'GridD1.TextMatrix(12, 0) = 8
'GridD1.TextMatrix(13, 1) = "Deuda :"
'GridD1.TextMatrix(13, 0) = 9
'GridD1.TextMatrix(14, 1) = "Cred. Disponible:"
'GridD1.TextMatrix(14, 0) = 10

            pub_cadena = "Select a.CardCode, a.CardName, [Linea Credito S/] =  A.CreditLine, [Condición Pago] = b.PymntGroup,a.Balance as [Saldo de Cuenta] " & _
            ",'Sede'=(SELECT TOP 1 U_SYP_SEDE FROM OINV WHERE U_SYP_STATUS <> 'A' AND DocDate >= DATEADD(DAY, -120, GETDATE()) AND DocDate <= GETDATE() AND CardCode= a.CardCode ORDER BY DocDate DESC),'Credito Adicional'=case when QryGroup5='Y' then 'SI' else 'NO' END  " & _
            " ,'Tipo de Credito'=case isnull(a.U_SYP_TCREDITO,'')  when  '01' THEN 'Revolvente' when '02' THEN 'No Revolvente' ELSE '' END ,'Garantia'=case isnull(a.U_SYP_GARANTIA,'')  when  '01' THEN 'Real' when '02' THEN 'No Real' ELSE '' END  " & _
            ",'Monto de Garantia'=isnull(a.U_SYP_MGARANTIA,0) ,'Modalidad de Pago'=case isnull(a.U_SYP_MODAPAGO,'')  when  '01' THEN 'Deposito EN Cuenta' when '02' THEN 'Cheque' when '03' THEN 'Descuento de Letra' ELSE '' END  " & _
            " from OCRD a inner join OCTG b on b.GroupNum = a.GroupNum where a.CardType = 'C' and  a.CardCode = '" & loc_CodCli_SAP & "' "
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
             GridD1.TextMatrix(11, iCia) = Format(Val(X(2)), "###,###.00")
             GridD1.TextMatrix(12, iCia) = Trim(X(3))
             GridD1.TextMatrix(13, iCia) = Format(Val(X(4)), "###,###.00")
             GridD1.TextMatrix(14, iCia) = Format(Val(X(2)) - Val(X(4)), "###,###.00")
            End If
  
             
             
             
             
            'GridD1.Col = iCia
            'GridD1.Row = I
            'GridD1.CellFontBold = True
        End If
      Next iCia
  End If
  '
  
'  If Val(GridD1.TextMatrix(I, 0)) = 1 Then ' Facturas de Reserva.
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            pub_cadena = "Select Sum (b.OpenQty) as stock from OINV a INNER JOIN INV1 b ON a.DocEntry=b.DocEntry where " & _
'                        "b.ItemCode = '" & Trim(t_codigo.Text) & "' and LEFT(a.U_SYP_SEDE,2)  = '" & codCia & "'  and a.U_SYP_STATUS = 'V' and  " & _
'                        "a.FolioNum is not null and a.FolioPref is not null AND a.Indicator in ('01','03','12')  " & _
'                         "and a.DocDate between DATEADD(DAY,-90,GETDATE()) AND GETDATE() and a.isIns = 'Y' and a.InvntSttus = 'O' AND b.OpenQty <> 0 "
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              wsstock = Val(Nulo_Valor0(X!STOCK))
'              If Val(wsstock) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(wsstock, "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'            End If
'
'         '   GridD1.Col = iCia
'         '   GridD1.Row = I
'         '   GridD1.CellFontBold = True
'        End If
'      Next iCia
'  End If
'
'
'  If Val(GridD1.TextMatrix(I, 0)) = 2 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            pub_cadena = "select  * from [Abra_Stock_Tipo_Almacen] where ItemCode = '" & Trim(t_codigo.Text) & "' AND Sede = '" & codCia & "' and u_syp_talm = 'CO'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              wsstock = Val(X!STOCK) - Int(Val(X!STOCK))
'              If wsstock <> 0 Then
'                  If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(X!STOCK, "###,###.00") Else GridD1.TextMatrix(I, iCia) = "-"
'              Else
'                   If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(X!STOCK, "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'              End If
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 3 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            GoSub VERCIA
'            pub_cadena = "select  MinStock  from OITW WHERE  ITEMCODE = '" & Trim(t_codigo.Text) & "' AND WhsCode= '" & WS_CIAALM & "' " ' select  * from [Abra_Stock_Tipo_Almacen] where ItemCode = '" & Trim(t_codigo.Text) & "' AND Sede = '" & codCia & "' and u_syp_talm = 'CO'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              If Val(X!MinStock) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(X!MinStock, "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 4 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            GoSub VERCIA
'            pub_cadena = "SELECT  U_Frecuencia, CONVERT(char(20),U_NroVecesVenta) AS NROVF , CONVERT(char(20),U_Promedio) AS PROMD , u_fre_ant, u_dias_ant,U_PROM_ANT FROM  [@SYP_TABCOMPRAS]  WHERE U_CodigoArticulo = '" & Trim(t_codigo.Text) & "' AND U_Almacen = '" & WS_CIACONTABLE & "'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              If (Val(X!PROMD)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(X!PROMD), "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'              ' Muestra Informacion de Frec Quefbrado
'              '======================================
'              ' =(+E4*G3/E3) -100
'              WPORQ = 0
'              If Val(X!U_PROM_ANT) <> 0 Then WPORQ = (Val(X!PROMD) * 100 / Val(X!U_PROM_ANT)) - 100
'              GridD1.TextMatrix(19, iCia) = Format(WPORQ, "0.00")
'              If WPORQ < 0 Then
'                GridD1.Col = iCia
'                GridD1.Row = 19
'                GridD1.CellForeColor = vbRed
'              End If
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 5 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            GoSub VERCIA
'            pub_cadena = "SELECT  U_Frecuencia, CONVERT(char(20),U_NroVecesVenta) AS NROVF , CONVERT(char(20),U_Promedio) AS PROMD FROM  [@SYP_TABCOMPRAS]  WHERE U_CodigoArticulo = '" & Trim(t_codigo.Text) & "' AND U_Almacen = '" & WS_CIACONTABLE & "'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              If (Val(X!PROMD)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(X!PROMD) / 4, "###,##0.00") Else GridD1.TextMatrix(I, iCia) = "-"
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 6 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            'LK_CODCIA_ASOC = codCia
'            'GoSub VERCIA
'
'            wstock = Val(Format(GridD1.TextMatrix(2, iCia), "0.00"))
'            wstsem = Val(Format(GridD1.TextMatrix(8, iCia), "0.00"))
'            If Val(GridD1.TextMatrix(8, iCia)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format((wstock / wstsem), "0.00") Else GridD1.TextMatrix(I, iCia) = "-"
'            GridD1.Col = iCia
'            GridD1.Row = I
'            GridD1.CellFontBold = True
'            If Val(GridD1.TextMatrix(I, iCia)) >= 0 And Val(GridD1.TextMatrix(I, iCia)) <= 2 Then
'              GridD1.Col = iCia
'              GridD1.Row = I
'              GridD1.CellForeColor = vbRed
'            End If
'            'pub_cadena = "SELECT  U_Frecuencia, CONVERT(char(20),U_NroVecesVenta) AS NROVF , CONVERT(char(20),U_Promedio) AS PROMD FROM  [@SYP_TABCOMPRAS]  WHERE U_CodigoArticulo = '" & Trim(t_codigo.Text) & "' AND U_Almacen = '" & WS_CIACONTABLE & "'"
'            'Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            'If Not X.EOF Then
'            '  If (Val(X!PROMD)) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(Val(X!PROMD) / 4, "###,###.#") Else GridD1.TextMatrix(i, iCia) = "-"
'            'End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 7 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            GoSub VERCIA
'            pub_cadena = "SELECT  U_Frecuencia, CONVERT(char(20),U_NroVecesVenta) AS NROVF , CONVERT(char(20),U_Promedio) AS PROMD FROM  [@SYP_TABCOMPRAS]  WHERE U_CodigoArticulo = '" & Trim(t_codigo.Text) & "' AND U_Almacen = '" & WS_CIACONTABLE & "'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              GridD1.TextMatrix(I, iCia) = Trim(X!U_Frecuencia) & " / " & GridD1.TextMatrix(26, iCia) & ""
'              GridD1.Row = I
'              GridD1.Col = iCia
'              GridD1.CellAlignment = 3
'
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 8 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            GoSub VERCIA
'            pub_cadena = "SELECT  CONVERT(char(20),u_moneda) AS iPareto , U_Frecuencia, CONVERT(char(20),U_NroVecesVenta) AS NROVF , CONVERT(char(20),U_Promedio) AS PROMD FROM  [@SYP_TABCOMPRAS]  WHERE U_CodigoArticulo = '" & Trim(t_codigo.Text) & "' AND U_Almacen = '" & WS_CIACONTABLE & "'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              If (Val(X!NROVF)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(X!NROVF), "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'              GridD1.Row = I
'              GridD1.Col = iCia
'              GridD1.CellAlignment = 3
'              GridD1.TextMatrix(23, iCia) = Trim(X!iPareto)
'            End If
'        End If
'      Next iCia
'  End If
'
'  If Val(GridD1.TextMatrix(I, 0)) = 9 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            wstock = Val(Format(GridD1.TextMatrix(2, iCia), "0.00"))
'            wstsem = Val(Format(GridD1.TextMatrix(8, iCia), "0.00"))
'            If Val(GridD1.TextMatrix(8, iCia)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format((wstock / wstsem), "0.00") Else GridD1.TextMatrix(I, iCia) = "-"
'              If Val(GridD1.TextMatrix(I, iCia)) >= 0 And Val(GridD1.TextMatrix(I, iCia)) >= 8 Then
'                GridD1.Col = iCia
'                GridD1.Row = I
'                GridD1.CellForeColor = vbBlue
'              Else
'                GridD1.TextMatrix(I, iCia) = "-"
'              End If
'
'         End If
'      Next iCia
'  End If
'
'  If Val(GridD1.TextMatrix(I, 0)) = 10 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            'GoSub VERCIA
'
'            pub_cadena = "SELECT  SUM(top_cantidad) as CantReq FROM ABRA_TOP100P where top_sede = '" & codCia & "' and top_estado_log = '' AND top_Codigo = '" & Trim(t_codigo.Text) & "'"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              wsstock = Nulo_Valor0(X!CantReq)
'              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(wsstock), "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'              'GridD1.Row = I
'              'GridD1.Col = iCia
'              'GridD1.CellAlignment = 3
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 11 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            'GoSub VERCIA
'            pub_cadena = "select  SUM(cantidad) as cantOC from vwu_Abra_OC_Pendientes where sede = '" & codCia & "' and itemcode = '" & Trim(t_codigo.Text) & "' "
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              wsstock = Nulo_Valor0(X!cantOC)
'              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(wsstock), "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'              'GridD1.Row = I
'              'GridD1.Col = iCia
'              'GridD1.CellAlignment = 3
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 12 Then
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            'GoSub VERCIA
'            pub_cadena = "select  SUM(CANTIDAD) AS CANTTRNS from vwu_Abra_Transf_Pendientes WHERE sede = '" & codCia & "' and itemcode = '" & Trim(t_codigo.Text) & "' "
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              wsstock = Nulo_Valor0(X!CANTTRNS)
'              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(wsstock), "###,###") Else GridD1.TextMatrix(I, iCia) = "-"
'              'GridD1.Row = I
'              'GridD1.Col = iCia
'              'GridD1.CellAlignment = 3
'            End If
'        End If
'      Next iCia
'  End If
'  If Val(GridD1.TextMatrix(I, 0)) = 33 And CheInd.Value = 1 Then
'
'     pb.Max = GridD1.Cols - 1
'     pb.Min = 0
'     pb.Value = 0
'      For iCia = 1 To GridD1.Cols - 1
'      pb.Value = pb.Value + 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
'            codCia = GridD1.TextMatrix(0, iCia)
'            LK_CODCIA_ASOC = codCia
'            'GoSub VERCIA
'         pub_cadena = "select sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) <= 2 THEN 1 else 0 end)  AS Acu_Quiebre ," & _
'        " sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) > 2 THEN 1 else 0 end ) AS Acu_Resto  from [Abra_Stock_Tipo_Almacen]  as st , [@SYP_TABCOMPRAS] as stprom   " & _
'         "  where st.ItemCode = stprom.U_CodigoArticulo    and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & " " & _
'        " and stprom.U_Promedio <> 0 and  st.Sede  = '" & codCia & "' AND    Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0     then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end  >=0"
'            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'            If Not X.EOF Then
'              wsstock = 0
'              If (Nulo_Valor0(X!Acu_Quiebre) + Nulo_Valor0(X!Acu_Resto)) <> 0 Then
'               wsstock = Nulo_Valor0(X!Acu_Resto) * 100 / (Nulo_Valor0(X!Acu_Quiebre) + Nulo_Valor0(X!Acu_Resto))
'              End If
'              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(I, iCia) = Format(Val(wsstock), "###.00") Else GridD1.TextMatrix(I, iCia) = "-"
'              'GridD1.Row = I
'              'GridD1.Col = iCia
'              'GridD1.CellAlignment = 3
'               If Val(wsstock) < 90 Then
'                GridD1.Row = I
'                GridD1.Col = iCia
'                GridD1.CellForeColor = vbRed
'                End If
'            End If
'        End If
'      Next iCia
'  End If
'
'  If Val(GridD1.TextMatrix(I, 0)) = 30 Then  ' semaforizacion
'      For iCia = 1 To GridD1.Cols - 1
'        If Val(GridD1.TextMatrix(0, iCia)) <> 0 And Val(GridD1.TextMatrix(11, iCia)) <> 0 And Val(GridD1.TextMatrix(7, iCia)) <> 0 Then
'        'GridD1.Visible = True
'          wstock = Val(Format(GridD1.TextMatrix(2, iCia), "0.00")) - Val(Format(GridD1.TextMatrix(3, iCia), "0.00")) + Val(Format(GridD1.TextMatrix(4, iCia), "0.00")) + Val(Format(GridD1.TextMatrix(16, iCia), "0.00")) + Val(Format(GridD1.TextMatrix(17, iCia), "0.00"))
'          wstsem = Val(Format(GridD1.TextMatrix(7, iCia), "0.00"))
'          If wstsem <> 0 Then
'            wPorSem = (wstock * 100) / wstsem
'          Else
'            wPorSem = 0
'          End If
'
'          wiPareto = Val(Format(GridD1.TextMatrix(23, iCia), "0"))
'          wPorSem = wPorSem * 3
'          wPorFre = Val(Format(GridD1.TextMatrix(11, iCia), "0.00")) * 1
'
'          wResul = (wPorSem + wPorFre) / 4
'          wIndSemaf = 0
'          If wResul < 0 Then
'            ' critico
'            wIndSemaf = -1
'          End If
'          If wResul >= 0 And wResul <= 44.75 Then
'            ' critico
'            wIndSemaf = 1
'          ElseIf wResul >= 44.76 And wResul <= 77.25 Then
'            ' Risgo
'            wIndSemaf = 2
'          ElseIf wResul >= 77.26 And wResul <= 120 Then
'            ' Aceptable
'            wIndSemaf = 3
'          ElseIf wResul >= 120.01 Then
'            ' Muy Aceptable
'            wIndSemaf = 4
'          End If
'
'          If wiPareto = 20 Then ' variable pareto si rep el 20 de la ganancia
'              If wIndSemaf = 1 Or wIndSemaf = 2 Then
'                  wIndSemaf = 1
'              End If
'          End If
'            codCia = GridD1.TextMatrix(0, iCia)
'            GridD1.Row = I
'            GridD1.Col = iCia
'            GridD1.CellAlignment = 4
'            If wIndSemaf = -1 Then
'              GridD1.Text = wiPareto
'            End If
'            If wIndSemaf = 0 Then
'            Else
'            GridD1.Text = wiPareto
'            End If
'
'            GridD1.CellFontBold = True
'            If wIndSemaf = 1 Then
'              'GridD1.CellForeColor = vbRed '
'              GridD1.CellBackColor = RGB(180, 0, 0) ' vbRed
'              GridD1.CellForeColor = vbWhite
'            ElseIf wIndSemaf = 2 Then
'              'GridD1.CellForeColor = vbYellow
'              GridD1.CellBackColor = vbYellow
'            ElseIf wIndSemaf = 3 Then
'              'GridD1.CellForeColor = vbGreen
'              GridD1.CellBackColor = RGB(0, 200, 0) 'vbGreen
'            ElseIf wIndSemaf = 4 Then
'             'GridD1.CellForeColor = vbBlue
'             GridD1.CellBackColor = RGB(0, 0, 150) ' vbBlue
'             GridD1.CellForeColor = vbWhite
'            ElseIf wIndSemaf = -1 Then
'             'GridD1.CellForeColor = vbBlue
'             GridD1.CellBackColor = RGB(180, 0, 0)
'             GridD1.CellForeColor = vbWhite
'             GridD1.Text = wiPareto & " ???"
'            Else
'
'            End If
'
'        End If
'      Next iCia
'  End If
  
  
avaotro:
Next i
fingrid:
pb.Visible = False
DoEvents
Screen.MousePointer = 0
gridvd.Rows = 2
gridvd.Clear
gridDoc.Rows = 1
gridDoc.Clear
GridProd.Rows = 1
GridProd.Clear


GridD1.Visible = True
GridD1.Row = 1
GridD1.Col = 1
If CmbFre.Tag = "" Then
CmbFre.ListIndex = 2
Else
CmbFre.ListIndex = Val(CmbFre.Tag)
End If
GridD1.SetFocus
DoEvents

Exit Sub
VERCIA:
WS_CIAALM = ""
WS_CIACONTABLE = ""
If LK_CODCIA_ASOC = "01" Then
   If PUB_DSN_LOCAL = "DSN_SAP_SELVA" Then
    WS_CIAALM = "EL01"
    WS_CIACONTABLE = "EC01"
  Else
    WS_CIAALM = "TL01"
    WS_CIACONTABLE = "TC01"
   End If
  
   'WS_CIAALM = "TL01"
   'WS_CIACONTABLE = "TC01"


ElseIf LK_CODCIA_ASOC = "02" Then
WS_CIAALM = "PL02"
WS_CIACONTABLE = "PC02"
ElseIf LK_CODCIA_ASOC = "03" Then
WS_CIAALM = "CL03"
WS_CIACONTABLE = "CC03"
ElseIf LK_CODCIA_ASOC = "04" Then
WS_CIAALM = "JL04"
WS_CIACONTABLE = "JC04"
ElseIf LK_CODCIA_ASOC = "05" Then
WS_CIAALM = "BL05"
WS_CIACONTABLE = "BC05"
ElseIf LK_CODCIA_ASOC = "06" Then
WS_CIAALM = "AL06"
WS_CIACONTABLE = "AC06"
ElseIf LK_CODCIA_ASOC = "07" Then
WS_CIAALM = "HL07"
WS_CIACONTABLE = "HC07"
ElseIf LK_CODCIA_ASOC = "08" Then
WS_CIAALM = "LL01"
WS_CIACONTABLE = "LC01"
ElseIf LK_CODCIA_ASOC = "09" Then
WS_CIAALM = "VL09"
WS_CIACONTABLE = "VC09"
ElseIf LK_CODCIA_ASOC = "10" Then
WS_CIAALM = "LM1L"
WS_CIACONTABLE = "LM1C"
ElseIf LK_CODCIA_ASOC = "11" Then
WS_CIAALM = "LL11"
WS_CIACONTABLE = "LC11"
ElseIf LK_CODCIA_ASOC = "13" Then
WS_CIAALM = "OL13"
WS_CIACONTABLE = "OC13"
ElseIf LK_CODCIA_ASOC = "14" Then
WS_CIAALM = "UL14"
WS_CIACONTABLE = "UC14"
ElseIf LK_CODCIA_ASOC = "90" Then
WS_CIAALM = "QL90"
WS_CIACONTABLE = "QC90"

End If

Return
Exit Sub
sale:
MsgBox Err.Description & " , Intentar Nuevamente."
Screen.MousePointer = 0
Resume Next

End Sub

Private Sub CmdAltaRot_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim wvalor As String

wvalor = InputBox("Lista de Top CA, Ingrese los Top Nro :", "Top de CA ", "20")
If Val(wvalor) = 0 Then Exit Sub
Screen.MousePointer = 13
DoEvents

cade_cia = ""
If lk_PorSede <> "" Then
cade_cia = " and v.sede= '" & lk_PorSede & "'"
End If
t_codigo_KeyPress 27
pub_cadena = "SELECT top " & wvalor & " v.U_SYP_CODPROFLET, c.cardname , SUM(v.doctotal)  from  vwu_Abra_VentasAcumuladas as v, vwu_Abra_MaestroClientes  as c " & _
 "where  (v.U_SYP_CODPROFLET <> v.cardcode)  and v.U_SYP_CODPROFLET = c.cardcode and v.docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' and c.clientevarios  = 'No' " & cade_cia & "group by v.U_SYP_CODPROFLET,c.cardname   order by SUM(v.doctotal) desc  "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!CardName)
    CADEARTI = Trim(X!U_SYP_CODPROFLET)
    CmbLista.AddItem "Top " & Format(X.AbsolutePosition, "00") & " - " & CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Top Clientes  "
Fralista.Visible = True
Fralista.Caption = "CA"
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub



End Sub

Private Sub CmdCB_Click()
Fralista.Visible = False
Fralista.Caption = ""

End Sub

Private Sub cmdCerrar_Click()
End
End Sub

Private Sub CmdCrit_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim psSinOC As rdoResultset
Dim wflog As Integer
Dim wRes
wflog = 0
wRes = MsgBox("Usted, desea considerar las Ordenes de Compras Abiertas.?", vbQuestion + vbYesNo, "Listado Productos Criticos")
If wRes = vbYes Then
wflog = 1
End If

Screen.MousePointer = 13
DoEvents
 
t_codigo_KeyPress 27
If Wre_filtro = "" Then
 pub_cadena = "select distinct st.sede, st.ItemCode ,oitm.ItemName    from [Abra_Stock_Tipo_Almacen]  " & _
    "as st , [@SYP_TABCOMPRAS] as stprom  , oitm where oitm.itemcode  = st.ItemCode " & _
     "and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO' " & _
     "and stprom.U_Promedio <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0 " & _
     " then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0 end  <= " & PUB_IND_QUIEBRE & " and stprom.U_Frecuencia =  'AR' "
Else
pub_cadena = "select distinct st.sede, st.ItemCode ,oitm.ItemName    from [Abra_Stock_Tipo_Almacen]  " & _
    "as st , [@SYP_TABCOMPRAS] as stprom  , oitm where oitm.itemcode  = st.ItemCode " & _
     "and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO' " & _
     "and stprom.U_Promedio <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0 " & _
     " then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0 end  <= " & PUB_IND_QUIEBRE & " and stprom.U_Frecuencia =  'AR' AND U_TOPG = '" & Loc_codcia_asoc & "'"
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
   If wflog = 1 Then
    pub_cadena = "select itemcode  from vwu_Abra_OC_Pendientes where itemcode = '" & X!Itemcode & "' and sede = '" & X!sede & "'"
    Set psSinOC = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If psSinOC.EOF Then
         CADENOMBRE = Trim(X!ItemName)
         CADEARTI = Trim(X!Itemcode)
         CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    End If
   Else
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
   End If
   
   X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdCrit.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

End Sub

Private Sub CmdGraf_Click()
Exit Sub
On Error GoTo sale
If Trim(Loc_codcia_asoc) <> "99" And Trim(Loc_codcia_asoc) <> "" Then
  MsgBox "No Tiene Acceso.", 48, "Mensaje"
  Exit Sub
End If
Load FrmGraficaProy
FrmGraficaProy.Show 1
sale:
End Sub

Private Sub CmdFAcRes_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27

If Trim(Wre_filtro) = "" Then
pub_cadena = " Select distinct b.ItemCode , b.Dscription from OINV a INNER JOIN INV1 b ON a.DocEntry=b.DocEntry where a.U_SYP_STATUS = 'V' and a.FolioNum is not null and a.FolioPref is not null AND a.Indicator in ('01','03','12') " & _
 "and a.DocDate between DATEADD(DAY,-90,GETDATE()) AND GETDATE() and a.isIns = 'Y' and a.InvntSttus = 'O' AND b.OpenQty <> 0 " & Wre_filtro
Else
pub_cadena = " Select distinct b.ItemCode , b.Dscription from OINV a INNER JOIN INV1 b ON a.DocEntry=b.DocEntry where a.U_SYP_STATUS = 'V' and a.FolioNum is not null and a.FolioPref is not null AND a.Indicator in ('01','03','12') " & _
 "and a.DocDate between DATEADD(DAY,-90,GETDATE()) AND GETDATE() and a.isIns = 'Y' and a.InvntSttus = 'O' AND b.OpenQty <> 0 and LEFT(a.U_SYP_SEDE,2)  = '" & Loc_codcia_asoc & "'"
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!Dscription)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdFAcRes.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

End Sub

Private Sub CmdGRaf2_Click()
On Error GoTo sale
If Left(lblTipo.Caption, 2) = "01" Then
Else
  MsgBox "No Tiene Acceso.", 48, "Mensaje"
  Exit Sub
End If
Load FrmMercNoRotaGraf
FrmMercNoRotaGraf.Show 1
sale:

End Sub

Private Sub CmdGrfSede_Click()
On Error GoTo sale
Dim ValorxSem As Currency
Dim wcosuni  As Currency
Dim xl As Object
Dim wsfile1
Dim efil As Integer
Dim wcia As String
If Trim(GridD1.TextMatrix(0, GridD1.Col)) = "" Then
  MsgBox "Selecionar alguna Sede.", 48, "Sede"
  Exit Sub
End If
wcia = Trim(GridD1.TextMatrix(0, GridD1.Col))
DoEvents
Screen.MousePointer = 13
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "\\terminalsap\SAP - 3A\FotoProducto\DispStock.xlsx"
For efil = 4 To 28
xl.Cells(efil, 1) = ""
xl.Cells(efil, 2) = ""
xl.Cells(efil, 3) = ""
xl.Cells(efil, 4) = ""
xl.Cells(efil, 5) = ""
xl.Cells(efil, 6) = ""
xl.Cells(efil, 7) = ""
xl.Cells(efil, 8) = ""
Next efil
xl.Cells(1, 1) = "3A S.A. " & Now
If CheResumen.Value = 1 Then
xl.Cells(2, 1) = "TODOS LAS SEDES - CATEG: " & loc_lisCat
Else
xl.Cells(2, 1) = UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
End If
If CheResumen.Value = 1 Then
pub_cadena = "select  rtrim(clas.name) + ' (' + SUBSTRING(oslp.SlpName,13,8) + ')'  as LineaResp, clas.name, " & _
"sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) <= " & PUB_IND_QUIEBRE & " THEN 1 else 0 end) AS Acu_Quiebre , " & _
"sum(CASE WHEN  ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) > " & PUB_IND_QUIEBRE & "  THEN 1 else 0 end) AS Acu_Resto , " & _
" sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) >= 8 THEN st.StockNeto else 0 end) as StockLinea, " & _
" isnull( avg(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) >= 8 THEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio) /4)))  else NULL end),0) as ProSemVtaLinea , isnull(avg(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) >= 8 THEN (convert( numeric(18,2),st.AvgPrice)) else NULL end),0) as CostoPromLinea " & _
"from [Abra_Stock_Tipo_Almacen]  as st ,   [@SYP_TABCOMPRAS] as stprom  ,   oitm, [@SYP_SUBDIVI] clas , oslp , ABRA_SEDES where     (ABRA_SEDES.Code = st.Sede) and " & _
"    (clas.code = oitm.U_SYP_SUBDIVI )  and     oitm.ItemCode = st.ItemCode     and st.ItemCode = stprom.U_CodigoArticulo     and (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla)) " & _
"     and st.Sede = stprom.U_topg and    st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & "    and stprom.U_Promedio <> 0 and  st.Sede  IN ('06','04','03','05','07','08','10','99','90','02','01') AND        Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0 then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0  end " & _
" >=0  group by oslp.SlpName, clas.name order by oslp.SlpName, clas.name "

Else
pub_cadena = "select  rtrim(clas.name) + ' (' + SUBSTRING(oslp.SlpName,13,8) + ')'  as LineaResp, ABRA_SEDES.Name , clas.name, " & _
"sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) <= " & PUB_IND_QUIEBRE & " THEN 1 else 0 end) AS Acu_Quiebre , " & _
"sum(CASE WHEN  ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) > " & PUB_IND_QUIEBRE & "  THEN 1 else 0 end) AS Acu_Resto , " & _
" sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) >= 8 THEN st.StockNeto else 0 end) as StockLinea, " & _
" isnull( avg(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) >= 8 THEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio) /4)))  else NULL end),0) as ProSemVtaLinea , isnull(avg(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) >= 8 THEN (convert( numeric(18,2),st.AvgPrice)) else NULL end),0) as CostoPromLinea " & _
"from [Abra_Stock_Tipo_Almacen]  as st ,   [@SYP_TABCOMPRAS] as stprom  ,   oitm, [@SYP_SUBDIVI] clas , oslp , ABRA_SEDES where     (ABRA_SEDES.Code = st.Sede) and " & _
"    (clas.code = oitm.U_SYP_SUBDIVI )  and     oitm.ItemCode = st.ItemCode     and st.ItemCode = stprom.U_CodigoArticulo     and (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla)) " & _
"     and st.Sede = stprom.U_topg and    st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & "    and stprom.U_Promedio <> 0 and  st.Sede  = '" & wcia & "' AND        Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0 then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0  end " & _
" >=0  group by oslp.SlpName, ABRA_SEDES.Name, clas.name order by oslp.SlpName, ABRA_SEDES.Name, clas.name "
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
efil = 3
Do Until X.EOF
 efil = efil + 1
 If X.AbsolutePosition > 28 Then Exit Do
 xl.Cells(efil, 1) = X(0)
 If CheResumen.Value = 1 Then
  xl.Cells(efil, 2) = ""
  xl.Cells(efil, 3) = X(1)
  xl.Cells(efil, 4) = X(2)
  xl.Cells(efil, 5) = X(3)
  xl.Cells(efil, 6) = X(4)
  xl.Cells(efil, 7) = Val(X(5))
  xl.Cells(efil, 8) = Val(X(6))
  
  
 Else
  xl.Cells(efil, 2) = X(1)
  xl.Cells(efil, 3) = X(2)
  xl.Cells(efil, 4) = X(3)
  xl.Cells(efil, 5) = X(4)
  xl.Cells(efil, 6) = Val(X(5))
  xl.Cells(efil, 7) = Val(X(6))
  xl.Cells(efil, 8) = X(7)
 End If
 X.MoveNext
Loop


xl.DisplayAlerts = False
xl.Application.Visible = True
Set xl = Nothing
Screen.MousePointer = 0
DoEvents
Exit Sub
sale:
MsgBox Err.Description
Resume Next
End Sub

Private Sub CmdMostrar_Click()
On Error GoTo cod30006
Dim i As Integer
Dim wtextInd1 As String
Dim wtextInd2 As String
Dim wvalor  As String
Dim wcodigoSN  As String
'MstDetalleVta t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col)), Val(cdias.Text)
CadeGrid
If CheSNF.Value = 1 Then
    wvalor = InputBox("Ingresar Codigo del Socio de Negocio :", "Top de Clientes Vta. Corporativos", "")
    If Trim(wvalor) = "" Then Exit Sub
    wcodigoSN = wvalor
'    CmdSede.ListIndex = 0
'    For i = 1 To 5
'      CheIFV(i).Value = 0
'      CheIEM(i).Value = 0
'      CheIUB(i).Value = 0
'      CheIPS(i).Value = 0
'    Next i
    
    wtextCIA = " and fc_codcli = '" & wcodigoSN & "' "
GoTo pasadirecto
End If

'select id_fc,FC_Sede, FC_CodCli,FC_CodCli_N, FC_Ind_DM , FC_Ind_DM_V, FC_Ind_PU, FC_Ind_PU_V, FC_Ind_FR,  FC_Ind_FR_V,
'FC_Ind_FR_V_Ult, FC_Ind_PT, FC_Ind_PT_V, FC_Ind_AA, FC_Ind_AA_V, CardCode ,CardName from bdatos.dbo.t_FrecNRCLI fc ,  ocrd sc where
'convert(Char(20), fc.fc_codcli) = convert(Char(20), sc.CardCode)
'where   FC_Sede = '01'
If Trim(Right(CmdSede.Text, 10)) = "-1" Then
  wtextCIA = ""
Else
  wtextCIA = " and FC_Sede = '" & Trim(Right(CmdSede.Text, 10)) & "' "
End If

wtextInd1 = ""
wtextInd2 = ""
wtextInd3 = ""
wtextInd4 = ""
For i = 1 To 5
  If CheIFV(i).Value = 1 Then wtextInd1 = wtextInd1 + "" & i & ","
  If CheIEM(i).Value = 1 Then wtextInd2 = wtextInd2 + "" & i & ","
  If CheIUB(i).Value = 1 Then wtextInd3 = wtextInd3 + "" & i & ","
  If CheIPS(i).Value = 1 Then wtextInd4 = wtextInd4 + "" & i & ","
Next i
If Trim(wtextInd1) <> "" Then wtextInd1 = " AND FC_Ind_FR IN (" & Left(wtextInd1, Len(wtextInd1) - 1) & ")"
If Trim(wtextInd2) <> "" Then wtextInd2 = " AND FC_Ind_DM IN (" & Left(wtextInd2, Len(wtextInd2) - 1) & ")"
If Trim(wtextInd3) <> "" Then wtextInd3 = " AND FC_Ind_PU IN (" & Left(wtextInd3, Len(wtextInd3) - 1) & ")"
If Trim(wtextInd4) <> "" Then wtextInd4 = " AND FC_Ind_PT IN (" & Left(wtextInd4, Len(wtextInd4) - 1) & ")"

pasadirecto:
pb.Min = 0
pb.Value = 0
pb.Visible = True
GridCli.Visible = False
DoEvents
pub_cadena = "select id_fc,FC_Sede,  sd.name , FC_CodCli,FC_CodCli_N, FC_Ind_DM , FC_Ind_DM_V, FC_Ind_PU, FC_Ind_PU_V, FC_Ind_FR,  FC_Ind_FR_V, " & _
" FC_Ind_FR_V_Ult, FC_Ind_PT, FC_Ind_PT_V, FC_Ind_AA, FC_Ind_AA_V, CardCode ,CardName from bdatos.t_FrecNRCLI fc ,  ocrd sc  , ABRA_SEDES as sd where (sd.code = fc.FC_Sede) and " & _
" convert(Char(20), fc.fc_codcli) = convert(Char(20), sc.CardCode) " & wtextCIA & wtextInd1 & wtextInd2 & wtextInd3 & wtextInd4
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
pb.Min = 0
pb.Value = 0
pb.Max = X.RowCount
End If

Do Until X.EOF
    pb.Value = pb.Value + 1
    DoEvents
    GridCli.Rows = GridCli.Rows + 1
    GridCli.TextMatrix(GridCli.Rows - 1, 0) = Trim(X!Name)
    GridCli.TextMatrix(GridCli.Rows - 1, 1) = Trim(X!fc_codcli)
    GridCli.TextMatrix(GridCli.Rows - 1, 2) = Trim(X!CardName)
    GridCli.TextMatrix(GridCli.Rows - 1, 5) = Trim(X!FC_Ind_FR)
    GridCli.TextMatrix(GridCli.Rows - 1, 6) = Format(X!FC_Ind_FR_V, "0")
    GridCli.TextMatrix(GridCli.Rows - 1, 7) = Trim(X!FC_Ind_PT)
    GridCli.TextMatrix(GridCli.Rows - 1, 8) = Trim(X!FC_Ind_PT_V)
    GridCli.TextMatrix(GridCli.Rows - 1, 9) = Trim(X!FC_Ind_PU)
    GridCli.TextMatrix(GridCli.Rows - 1, 10) = Trim(X!FC_Ind_PU_V)
    GridCli.TextMatrix(GridCli.Rows - 1, 11) = Trim(X!FC_Ind_DM)
    GridCli.TextMatrix(GridCli.Rows - 1, 12) = Format(X!FC_Ind_DM_V, "0")
    GridCli.TextMatrix(GridCli.Rows - 1, 13) = Trim(X!FC_Ind_AA)
    GridCli.TextMatrix(GridCli.Rows - 1, 14) = Trim(X!FC_Ind_AA_V)
    
X.MoveNext
Loop
findemst:
pb.Visible = False
GridCli.Visible = True
DoEvents


Exit Sub
cod30006:
If Err.Number = 30006 Then
  MsgBox "Supero el Maximo de Filas en la consulta, usar mas filtro de informacion.", vbInformation, "Info."

Else
  MsgBox Err.Description, vbInformation, "Info."

End If
  GoTo findemst


End Sub

Private Sub CmdOCA_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim wvalor As String


wvalor = InputBox("Lista de Top Clientes Ventas Corporativas, Ingrese los Top Nro :", "Top de Clientes Vta. Corporativos", "20")
If Val(wvalor) = 0 Then Exit Sub
Screen.MousePointer = 13
DoEvents
cade_cia = ""
If lk_PorSede <> "" Then
cade_cia = " and v.sede= '" & lk_PorSede & "'"
End If

t_codigo_KeyPress 27


Dim xl  As Object
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
If CheExc.Value = 1 Then
 xl.Workbooks.Open "\\SERVIDORSAP\SAP - 3A\FotoProducto\LISTAcli.xlsx"
 xl.Cells(2, 1) = "TOP DE LOS CLIENTES - " & Trim(Left(cmbSede.Text, 20)) & " 3A S.A. " & Now
 xl.Cells(3, 1) = Trim(Left(cmbSede.Text, 20)) & ""
 xl.Cells(4, 2) = ""
 xl.Cells(4, 3) = "TOP"
 fila = 4
 xl.Cells(1, 1) = lblper.Caption  '"LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - " & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
End If


LblProducto.Caption = "Procesando..."
DoEvents
pub_cadena = "SELECT top " & wvalor & " v.cardcode, c.cardname , SUM(v.doctotal)  from  vwu_Abra_VentasAcumuladas as v, vwu_Abra_MaestroClientes  as c " & _
 "where  v.cardcode = c.cardcode and v.docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' and c.clientevarios  = 'No' " & cade_cia & " group by v.cardcode,c.cardname   order by SUM(v.doctotal) desc  "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
LblProducto.Visible = True
DoEvents
Do Until X.EOF
    LblProducto.Caption = "Procesando..." & X.AbsolutePosition & " / " & X.RowCount
    DoEvents

    CADENOMBRE = Trim(X!CardName)
    CADEARTI = Trim(X!cardcode)
    If CheExc.Value = 1 Then
      fila = fila + 1
      pub_cadena = "SELECT CardCode,MAX(DocDate) Fecha   FROM oinv WHERE DocDate >= DATEADD(DAY,-180, GETDATE()) AND u_syp_status <> 'A' " & _
       " AND CardCode = '" & Trim(X!cardcode) & "' GROUP BY CardCode  ORDER BY CardCode"
      Set psclifc = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
      xl.Cells(fila, 1) = Trim(X!cardcode) & " " & Trim(CADENOMBRE)
      If psclifc.EOF Then
      Else
      xl.Cells(fila, 2) = psclifc!Fecha
      End If
      xl.Cells(fila, 3) = Format(X.AbsolutePosition, "00")
    Else
      CmbLista.AddItem "Top " & Format(X.AbsolutePosition, "00") & " - " & CADENOMBRE & String(2, " ") & CADEARTI
    End If
    X.MoveNext
Loop
If CheExc.Value = 1 Then
    
    xl.DisplayAlerts = False
    xl.Application.Visible = True
    Set xl = Nothing
    DoEvents
    Screen.MousePointer = 0
    DoEvents
Else

LblDescrip.Caption = "Top Clientes  "
Fralista.Caption = ""
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
End If
LblProducto.Caption = ""
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub

Private Sub CmdPareto_Click()
Screen.MousePointer = 13
DoEvents
t_codigo_KeyPress 27
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
If Wre_filtro = "" Then
pub_cadena = "SELECT   distinct U_CodigoArticulo, U_Descripcion FROM  [@SYP_TABCOMPRAS]  where CONVERT(char(20),U_moneda) = '20'"
Else
pub_cadena = "SELECT   distinct U_CodigoArticulo, U_Descripcion FROM  [@SYP_TABCOMPRAS]  where CONVERT(char(20),U_moneda) = '20' AND U_TOPG = '" & Loc_codcia_asoc & "'"
End If

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!U_Descripcion)
    CADEARTI = Trim(X!U_CodigoArticulo)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdPareto.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

End Sub

Private Sub CmdParetoNeg_Click()
Screen.MousePointer = 13
DoEvents
t_codigo_KeyPress 27
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
If Wre_filtro = "" Then
pub_cadena = "SELECT   distinct U_CodigoArticulo, U_Descripcion FROM  [@SYP_TABCOMPRAS]  where CONVERT(char(20),U_moneda) = '-1'"
Else
pub_cadena = "SELECT   distinct U_CodigoArticulo, U_Descripcion FROM  [@SYP_TABCOMPRAS]  where CONVERT(char(20),U_moneda) = '-1' AND U_TOPG = '" & Loc_codcia_asoc & "'"
End If

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!U_Descripcion)
    CADEARTI = Trim(X!U_CodigoArticulo)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdPareto.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub

Private Sub CmdProyN_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim wvalor As String
wvalor = InputBox("Muestra: Lista de Clientes que compran en Varias Sedes, Nro de sedes mayor que: ", "Filtro de Clientes Corporativos", "2")
If Val(wvalor) = 0 Then Exit Sub
If Val(wvalor) = 1 Then
  MsgBox "Debe indicar Mayor a 1 Sede."
  Exit Sub
End If

Screen.MousePointer = 13
DoEvents


Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27
pub_cadena = "select distinct v.cardcode , c.cardname, count(distinct v.sede)  from vwu_Abra_VentasAcumuladas as v, vwu_Abra_MaestroClientes as c " & _
" where  v.cardcode = c.cardcode and   v.docdate>= '25/01/2014' group by v.cardcode ,c.cardname  having  count(distinct v.sede)  >= " & Val(wvalor)
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!CardName)
    CADEARTI = Trim(X!cardcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Clientes C/Vtas mayor a " & wvalor & " Sedes"
Fralista.Visible = True
Fralista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

    
End Sub


Private Sub CmdQeb_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim wcondi  As String
Dim wvalos As String
t_codigo_KeyPress 27
wvalos = InputBox("Muestra: Lista de Producto con Porcentaje Quebrado del Promedio con respecto al Periodo Anterior, según el el Procentaje a : ", "Filtro de Valor de Inventario", "-60")
If wvalos = "" Then Exit Sub

If Val(wvalos) < 0 Then
wcondi = " <=  " & Val(wvalos) & " "
ElseIf Val(wvalos) > 0 Then
wcondi = " >=  " & Val(wvalos) & " "
Else
wcondi = " >=  " & Val(wvalos) & " "
End If

If Wre_filtro = "" Then
pub_cadena = "select distinct U_CodigoArticulo, U_Descripcion " & _
" from  [@SYP_TABCOMPRAS] where  (case when (U_PROM_ANT - 100) > 0  then " & _
"((convert(numeric(13,2),U_Promedio) * 100) / U_PROM_ANT - 100)  else 0  end ) <> 0  and case when (U_PROM_ANT - 100) > 0  then " & _
"((convert(numeric(13,2),U_Promedio) * 100) / U_PROM_ANT - 100)  else 0  end  " & wcondi & " "
Else
pub_cadena = "select distinct U_CodigoArticulo, U_Descripcion " & _
" from  [@SYP_TABCOMPRAS] where  (case when (U_PROM_ANT - 100) > 0  then " & _
"((convert(numeric(13,2),U_Promedio) * 100) / U_PROM_ANT - 100)  else 0  end ) <> 0  and case when (U_PROM_ANT - 100) > 0  then " & _
"((convert(numeric(13,2),U_Promedio) * 100) / U_PROM_ANT - 100)  else 0  end  " & wcondi & " AND U_TOPG = '" & Loc_codcia_asoc & "'"
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!U_Descripcion)
    CADEARTI = Trim(X!U_CodigoArticulo)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdQeb.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Exit Sub


End Sub

Private Sub CmdQuiebre_Click()
Dim pscli As rdoResultset
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim wvalor As String
Dim psclifc As rdoResultset
If Val(CmbMini.Text) = 0 Then
    MsgBox "Debe indicar un Valor Minimo", 48, "Repo"
    Exit Sub
End If
If Val(CmbMFin.Text) = 0 Then
    MsgBox "Debe indicar un Valor Maximo", 48, "Repo"
    Exit Sub
End If


If Val(Right(cmbSede.Text, 10)) = 0 Then
  MsgBox "Debe especificar una Sede para esta consulta.", 48, "Reporte"
  Exit Sub
End If

If Val(Format(CmbMini.Text, "0.00")) > Format(CmbMFin.Text, "0.00") Then
   MsgBox "Monto inicial no puede ser Mayor que el Final .", 48, "Reporte"
  Exit Sub
End If
Screen.MousePointer = 13
DoEvents
cade_cia = ""

If lk_PorSede <> "" Then
cade_cia = " and v.sede= '" & lk_PorSede & "'"
End If

t_codigo_KeyPress 27

Dim xl  As Object
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
If CheExc.Value = 1 Then
 xl.Workbooks.Open "\\SERVIDORSAP\SAP - 3A\FotoProducto\LISTAcli.xlsx"
 xl.Cells(2, 1) = "CLIENTES CON QUIERE - " & Trim(Left(cmbSede.Text, 20)) & " 3A S.A. " & Now
 xl.Cells(3, 1) = Trim(Left(cmbSede.Text, 20)) & ""
 fila = 4
 xl.Cells(1, 1) = lblper.Caption  '"LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - " & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
End If



pub_cadena = "SELECT temp.sede,temp.cardcode,temp.Importe, temp.ImporteP,(temp.Importe/5) Prom FROM ( " & _
" SELECT T1.sede,T1.cardcode,sum(doctotal) as Importe, ImporteP = ISNULL(( " & _
 "SELECT sum(doctotal) as ImporteP " & _
 "from vwu_Abra_VentasAcumuladas T2 WHERE T2.sede = '" & lk_PorSede & "' AND docdate > convert(nvarchar(100),dateadd(ms,-3,DATEADD(mm, DATEDIFF(mm,0,getdate()  ), 0)),103)  AND docdate<= convert(nvarchar(100),getdate() ,103) " & _
 " AND T2.sede = T1.Sede AND T2.cardcode=T1.CardCode),0) " & _
"from vwu_Abra_VentasAcumuladas T1 " & _
"where T1.sede = '" & lk_PorSede & "' AND docdate>= convert(nvarchar(100),DATEADD(MM, -6,GETDATE()),103)  AND docdate<= convert(nvarchar(100),dateadd(ms,-3,DATEADD(mm, DATEDIFF(mm,0,getdate()  ), 0)),103) " & _
"GROUP BY T1.sede,T1.cardcode ) temp Where ( (temp.Importe / 5) >= " & Format(CmbMini.Text, "0.00") & " and (temp.Importe / 5) <= " & Format(CmbMFin.Text, "0.00") & " ) and (temp.Importep < (temp.Importe / 5))   ORDER BY temp.sede, temp.Importe desc , temp.cardcode"

''SELECT top " & wvalor & " v.cardcode, c.cardname , SUM(v.doctotal)  from  vwu_Abra_VentasAcumuladas as v, vwu_Abra_MaestroClientes  as c " & _
' "where  v.cardcode = c.cardcode and v.docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' and c.clientevarios  = 'No' " & cade_cia & " group by v.cardcode,c.cardname   order by SUM(v.doctotal) desc  "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
fila = 4
Do Until X.EOF
    LblProducto.Caption = "Procesando..." & X.AbsolutePosition & " / " & X.RowCount
    DoEvents
    pub_cadena = "SELECT * FROM ocrd WHERE CardType='C' AND CardCode='" & Trim(X!cardcode) & "' "
    Set pscli = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If pscli.EOF Then
    CADENOMBRE = ""
    Else
      CADENOMBRE = Trim(pscli!CardName)
    End If
    CADEARTI = Trim(X!cardcode)
    If CheExc.Value = 1 Then
      fila = fila + 1
      
      pub_cadena = "SELECT CardCode,MAX(DocDate) Fecha   FROM oinv WHERE DocDate >= DATEADD(DAY,-180, GETDATE()) AND u_syp_status <> 'A' " & _
       " AND CardCode = '" & Trim(X!cardcode) & "' GROUP BY CardCode  ORDER BY CardCode"
      Set psclifc = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
      
      xl.Cells(fila, 1) = Trim(X!cardcode) & " " & Trim(CADENOMBRE)
      If psclifc.EOF Then
      Else
      xl.Cells(fila, 2) = psclifc!Fecha
      End If
      xl.Cells(fila, 3) = Trim(Format(X!prom, "#,##0.00"))
    Else
      CmbLista.AddItem "Prom:(" & Format(X!prom, "#,##0.00") & ")" & " - " & CADENOMBRE & String(2, " ") & CADEARTI
    End If
    X.MoveNext
Loop
 LblProducto.Caption = ""
LblDescrip.Caption = "Top Clientes  "
If CheExc.Value = 1 Then
    
    xl.DisplayAlerts = False
    xl.Application.Visible = True
    Set xl = Nothing
    DoEvents
    Screen.MousePointer = 0
    DoEvents
Else

    Fralista.Caption = ""
    Fralista.Visible = True
    CmbLista.Visible = True
    CmbLista.SetFocus
    DoEvents
    Screen.MousePointer = 0
    DoEvents
End If

Exit Sub



End Sub

Private Sub CmdRoc_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27
If Wre_filtro = "" Then
pub_cadena = "select distinct st.ItemCode ,oitm.ItemName    from [Abra_Stock_Tipo_Almacen]   as st , [@SYP_TABCOMPRAS] as stprom  , oitm , vwu_Abra_OC_Pendientes as splistaoc where oitm.itemcode  = st.ItemCode   and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO' and convert( numeric(18,2),stprom.U_Promedio) <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0  then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio) /4)) else 0 end  >= 8 " & _
" and  (st.ItemCode = splistaoc.itemcode) and (st.sede= splistaoc.sede) "
Else
pub_cadena = "select distinct st.ItemCode ,oitm.ItemName    from [Abra_Stock_Tipo_Almacen]   as st , [@SYP_TABCOMPRAS] as stprom  , oitm , vwu_Abra_OC_Pendientes as splistaoc where oitm.itemcode  = st.ItemCode   and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO' and convert( numeric(18,2),stprom.U_Promedio) <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0  then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio) /4)) else 0 end  >= 8 " & _
" and  (st.ItemCode = splistaoc.itemcode) and (st.sede= splistaoc.sede) AND U_TOPG = '" & Loc_codcia_asoc & "'"

End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdRoc.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

End Sub


Private Sub CmdSobreProy_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents
If CheExcel.Value = 1 Then
  ListaExcel "2"
Exit Sub
End If

t_codigo_KeyPress 27
pub_cadena = "select distinct st.ItemCode ,oitm.ItemName    from [Abra_Stock_Tipo_Almacen]   as st , [@SYP_TABCOMPRAS] as stprom  , oitm " & _
"where oitm.itemcode  = st.ItemCode   and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO' " & _
"and convert( numeric(18,2),stprom.U_Promedio) <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0  then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio) /4)) else 0 end  >= 8 " & Wre_filtro & " AND st.U_Columna " & loc_lisCat
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdSobreProy.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

End Sub

Private Sub CmdSV_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim wvalos As String

t_codigo_KeyPress 27
wvalos = InputBox("Muestra: Lista de Producto con Proyeccion de la Semana Sobreante (>= 8 Sememas) con un Stock en Valor de Inventario de S/. mayor a : ", "Filtro de Valor de Inventario", "30000")
If wvalos = "" Then Exit Sub
Screen.MousePointer = 13
DoEvents

pub_cadena = "select distinct st.ItemCode ,oitm.ItemName    " & _
"from [Abra_Stock_Tipo_Almacen]   as st , [@SYP_TABCOMPRAS] as stprom  , oitm where " & _
"oitm.itemcode  = st.ItemCode   and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO' " & _
" and convert( numeric(18,2),stprom.U_Promedio) <> 0 and  (st.Stock * st.avgprice) >= " & Val(wvalos) & "  and " & _
"case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0  then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio) /4)) else 0 end  >= 8  " & Wre_filtro
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdSV.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub

End Sub







Private Sub CSede_GotFocus()
If Loc_TipoAcceso = 1 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ""Code"" not in ('99','11') "
ElseIf Loc_TipoAcceso = 2 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ""Code"" in ('" & Loc_codcia_asoc & "') "
ElseIf Loc_TipoAcceso = 3 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'N' "
ElseIf Loc_TipoAcceso = 4 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'S' "
Else
  MsgBox "Verificar Acceso, Ingrese su Codigo de Autorizacion.", vbInformation, "Codigo"
  Exit Sub
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
i = 1
CSede.Clear
Do Until X.EOF
CSede.AddItem Trim(X!Code) & " " & Trim(X!Name)
X.MoveNext
Loop

End Sub


Private Sub Form_Load()
Aplicar_skin Me
CenterMe Me
cmbSede.Clear
CmdSede.Clear

CadeGrid

If Loc_TipoAcceso = 2 Then
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code In  ('" & Loc_codcia_asoc & "')  order by orden"
ElseIf Loc_TipoAcceso = 3 Then
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'N' order by orden"
ElseIf Loc_TipoAcceso = 4 Then
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'S' order by orden"
Else
pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code In ('06','05','04','03','01','02','09','10', '13') order by orden"
cmbSede.AddItem "(Todos)" & String(80, " ") & -1
CmdSede.AddItem "(Todos)" & String(80, " ") & -1
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
   cmbSede.AddItem UCase(X!Name) & String(80, " ") & X!Code
   CmdSede.AddItem UCase(X!Name) & String(80, " ") & X!Code
   'CmdSede.AddItem UCase(X!Name) & String(80, " ") & X!CODE
   
X.MoveNext
Loop
If cmbSede.ListCount <= 1 Then
  cmbSede.ListIndex = 0
  CmdSede.ListIndex = 0
Else
cmbSede.ListIndex = 1
CmdSede.ListIndex = 1
End If




tcoda.Text = "01" ' FrmFotoProd.tcoda.Text
tcoda_KeyPress 13
Loc_TipoAcceso = 0
Loc_codcia_asoc = ""
Loc_TipoAcceso = 0
Loc_codcia_asoc = ""
If Trim(tcoda.Text) = "" Then Exit Sub
pub_cadena = "select  * from B1H_CSPS.ABRA_USEROSB where codautoriza= '" & Trim(tcoda.Text) & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  MsgBox "Codigo de Autorizacion No Existe, Verificar", vbInformation, "Codigo"
  Azul tcoda, tcoda
  lblUsuario.Caption = ""
  lblTipo.Caption = ""
  Exit Sub
End If

'lblUsuario.Caption = Trim(X!nameOSB)
If Trim(X!ciaasoc) = "99" Then
'  lblTipo.Caption = "01 - LOGISTICA"
  Loc_TipoAcceso = 1
Else
'  lblTipo.Caption = "02 - SEDES"
  Loc_codcia_asoc = Trim(X!ciaasoc)
  Loc_TipoAcceso = 2
End If
If Loc_codcia_asoc = "" Then
  Wre_filtro = ""
Else
  Wre_filtro = "AND SEDE = '" & Loc_codcia_asoc & "'"
End If
GridCabeD1
If t_codigo.Visible Then t_codigo.SetFocus



'CONEXION_GEN
Aplicar_skin Me
CenterMe Me

lk_NroMeses = Val(tPerMes.Text)


'LisCAT.Selected(0) = True
loc_lisCat = " IN ('PR')"




'' MARCA DE TOP_ESTADO_LOG =
' ' '
' A = Atentido
' X =  Rechazado
' P =  Parcialmente Atendito
CmbFre.Tag = ""
ListaPro.Left = 120
ListaPro.Top = 720
pub_cadena = "SELECT TOP 1 * FROM ortt ORDER BY RateDate desc"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  LK_FECHA_DIA = Date
Else
  LK_FECHA_DIA = X!ratedate '- 1
End If
lk_fecha_newper = DateAdd("m", lk_NroMeses * -1, LK_FECHA_DIA)
lblper.Caption = "Periodo Analizado: " & lk_fecha_newper & " a " & LK_FECHA_DIA & " - " & lk_NroMeses & " Meses"
FrmFotoCliente.Caption = "Foto del Cliente   - Hoy : " & LK_FECHA_DIA

lk_PorSede = ""
End Sub

Private Sub Form_Unload(Cancel As Integer)
'End
End Sub


Sub GridCabeD1()
Dim f As Integer
' Tipo de Info
'1   Stock LO
'2   Stock CO
'3   Smin
'4   Promed
'5   Sema
'6   Proy
'7   Cat
'8   Frec
'9   Semaf
'10  top100
'11  OC
'12  TP
'13  VD
'14  VM
GridD1.Visible = False
DoEvents
GridD1.Rows = 2
GridD1.Col = 1
GridD1.Row = 1
GridD1.CellFontBold = True
GridD1.Cols = 15
GridD1.Rows = 27
GridD1.Clear

For f = 0 To GridD1.Rows - 1
 GridD1.RowHeight(f) = 300
 'GridD1.Col = 1
 'GridD1.Row = f
 'GridD1.CellFontBold = True
Next f
'GridD1.RowHeight(2) = 380
'GridD1.RowHeight(9) = 400
'GridD1.RowHeight(9) = 400
'GridD1.RowHeight(18) = 250 ' semaforizacion

GridD1.ColWidth(0) = 0  ' Tipo de informacion
GridD1.ColWidth(1) = 1600 ' Nombre de Informacion
GridD1.ColWidth(2) = 0 ' Sede
GridD1.ColWidth(3) = 0
GridD1.ColWidth(4) = 0
GridD1.ColWidth(5) = 0
GridD1.ColWidth(6) = 0
GridD1.ColWidth(7) = 0
GridD1.ColWidth(8) = 0
GridD1.ColWidth(9) = 0
GridD1.ColWidth(10) = 0

GridD1.ColWidth(11) = 0
GridD1.ColWidth(12) = 0
GridD1.ColWidth(13) = 0
GridD1.ColWidth(14) = 0

'GridD1.RowHeight(5) = 250
'GridD1.RowHeight(13) = 250

'GridD1.RowHeight(15) = 0
'GridD1.RowHeight(24) = 150
'GridD1.RowHeight(26) = 0


'GridD1.TextMatrix(2, 2) = "unir"
'GridD1.TextMatrix(2, 3) = "unir"
'GridD1.MergeCells = flexMergeFree
'GridD1.MergeRow(2) = True
' Muestra Sedes
GridD1.RowHeight(1) = 400
If Loc_TipoAcceso = 1 Then
  If Fralista.Caption = "CA" Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code not in ('99','11') and code in (SELECT DISTINCT SEDE FROM vwu_Abra_VentasAcumuladas WHERE U_SYP_CODPROFLET = '" & Trim(t_codigo.Text) & "' and docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "') "
  Else
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code not in ('99','11') and code in (SELECT DISTINCT SEDE FROM vwu_Abra_VentasAcumuladas WHERE CardCode= '" & Trim(t_codigo.Text) & "' and docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "') "
  End If
ElseIf Loc_TipoAcceso = 2 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in ('" & Loc_codcia_asoc & "') "
ElseIf Loc_TipoAcceso = 3 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'N' "
ElseIf Loc_TipoAcceso = 4 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where zonaventas = 'S' "
Else
MsgBox "Verificar Acceso, Ingrese su Codigo de Autorizacion.", vbInformation, "Codigo"
'tcoda.SetFocus
Exit Sub
End If

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
i = 1
GridD1.ColWidth(1) = 1600
Do Until X.EOF
i = i + 1
GridD1.TextMatrix(0, i) = Trim(X!Code)
GridD1.TextMatrix(1, i) = Trim(X!Name)
GridD1.ColWidth(i) = 1400
GridD1.Col = i
GridD1.Row = 1

GridD1.CellFontBold = True
X.MoveNext
Loop

' Tipo de Dato
'1   Stock LO
'2   Stock CO
'3   Smin
'4   Promed
'5   Sema
'6   Proy
'7   Cat
'8   Frec
'9   Semaf
'10  top100
'11  OC
'12  TP
'13  VD
'14  VM


' Linea de Cabezara de cias
GridD1.RowHeight(0) = 0
GridD1.ColAlignment(1) = 7
GridD1.TextMatrix(0, 1) = "Codigos de Cias:"
GridD1.TextMatrix(1, 1) = "Descripción Sede:"
'***************************************************

GridD1.TextMatrix(2, 1) = "Vta.Acum.:"
GridD1.TextMatrix(2, 0) = -1

GridD1.TextMatrix(3, 1) = "N/Credito Acum.:"
GridD1.TextMatrix(3, 0) = 1
'GridD1.Col = 1
'GridD1.Row = 3
'GridD1.CellForeColor = vbBlue
GridD1.TextMatrix(4, 1) = "Vta.Contado:"
GridD1.TextMatrix(4, 0) = 2
GridD1.TextMatrix(5, 1) = "Vta. Credito:"
GridD1.TextMatrix(5, 0) = 3
GridD1.TextMatrix(6, 1) = "Vta. CA:"
GridD1.TextMatrix(6, 0) = 4

GridD1.TextMatrix(7, 1) = ""
GridD1.TextMatrix(7, 0) = 0

GridD1.TextMatrix(8, 1) = "Vta.Prom. 30(d) :"
GridD1.TextMatrix(8, 0) = 4
GridD1.TextMatrix(9, 1) = "Frec.Compra:"
GridD1.TextMatrix(9, 0) = 5
GridD1.TextMatrix(10, 1) = "Fec.Ulti.Compra:"
GridD1.TextMatrix(10, 0) = 6
GridD1.Col = 1
GridD1.Row = 9
'GridD1.CellForeColor = vbRed

GridD1.TextMatrix(11, 1) = "Lim.Credito:"
GridD1.TextMatrix(11, 0) = 7
GridD1.TextMatrix(12, 1) = "Condición:"
GridD1.TextMatrix(12, 0) = 8
GridD1.TextMatrix(13, 1) = "Deuda :"
GridD1.TextMatrix(13, 0) = 9
GridD1.TextMatrix(14, 1) = "Cred. Disponible:"
GridD1.TextMatrix(14, 0) = 10


GridD1.TextMatrix(16, 1) = "Prom.Dias.Retorno:"
GridD1.TextMatrix(16, 0) = 11

GridD1.TextMatrix(17, 1) = "Prom.Dias.Morosida:"
GridD1.TextMatrix(17, 0) = 12
GridD1.TextMatrix(18, 1) = "Prom.%Margen:"
GridD1.TextMatrix(18, 0) = 30

GridD1.TextMatrix(19, 1) = "Pareto(Vol-Util):"
GridD1.TextMatrix(19, 0) = 13
GridD1.TextMatrix(20, 1) = "%Tipo Atención:"
GridD1.TextMatrix(20, 0) = 14
GridD1.TextMatrix(21, 1) = "Semaforo:"
GridD1.TextMatrix(21, 0) = 15

GridD1.TextMatrix(22, 1) = ""
GridD1.TextMatrix(22, 0) = 16

GridD1.TextMatrix(23, 1) = ""
GridD1.TextMatrix(23, 0) = 31
GridD1.RowHeight(23) = 0

GridD1.TextMatrix(25, 1) = ""
GridD1.TextMatrix(25, 0) = 33


GridD1.Col = 1
GridD1.Row = 22
'GridD1.CellForeColor = vbBlue

If Loc_TipoAcceso = 2 Then
GridD1.RowHeight(20) = 0
GridD1.RowHeight(21) = 0
GridD1.RowHeight(22) = 0
'LValor.Visible = False
Else
GridD1.RowHeight(20) = 300
GridD1.RowHeight(21) = 300
GridD1.RowHeight(22) = 300
'LValor.Visible = True
End If
GridD1.Visible = True
DoEvents


End Sub

Private Sub Frame2_DragDrop(Source As Control, X As Single, Y As Single)

End Sub

Private Sub GridCli_DblClick()
t_codigo.Text = Trim(GridCli.TextMatrix(GridCli.Row, 1))
CmdActualizar_Click

End Sub

Private Sub GridD1_Click()
'MsgBox "Row = " & GridD1.Row & "   Col = " & GridD1.Col
End Sub

Private Sub GridD1_EnterCell()
If GridD1.Visible = False Then Exit Sub
'GridHisto.Cols = 1
'GridHisto.Rows = 1
'GridHisto.Clear
lbldetalle.Caption = ""
'LCant.Caption = ""
'LTN.Caption = ""
'LValor.Caption = ""

If GridD1.Visible = False Then Exit Sub
'GridHisto.Height = 5895
'GridHisto.Top = 1200
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = -1 Or Val(GridD1.TextMatrix(GridD1.Row, 0)) = 4 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
      lbldetalle.Caption = "Detalle "
      VErSede.Caption = Trim(GridD1.TextMatrix(1, GridD1.Col))
      Vta_MstDetalleVta loc_CodCli_SAP, Trim(GridD1.TextMatrix(0, GridD1.Col)), Val(Left(CmbFre.Text, 1)), Val(GridD1.TextMatrix(GridD1.Row, 0))
  End If
End If


'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 10 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Registro Top 100"
'     MstDetalleTop100 t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 11 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Registro O/C Abiertas"
'     MstDetalleOC t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 12 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Registro Tranf.Pendientes"
'     MstDetalleTRANF t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 8 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Registro Historial Ventas"
'     MstDetalleVta t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col)), 90
'     GridHisto.Height = 5295
''     GridHisto.Top = 1800
'     Fravta.Caption = Trim(GridD1.TextMatrix(1, GridD1.Col))
'     cdias.Text = 90
'  End If
'End If
'
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 9 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Registro Historial Compras"
'     MstDetalleCompra t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 13 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Analisis con respecto al periodo Anterior."
'     MstDetallePromQuiebre t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 30 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Indicador de Semaforización."
'     MstDetalleSemaforo t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If
'If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 33 Then
'  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
'     lbldetalle.Caption = "Disp./Clases (" & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & ")"
'     MstDetalleQuiebre t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
'  End If
'End If



End Sub

Private Sub gridDoc_Click()
If gridDoc.TextMatrix(gridDoc.Row, gridDoc.Col) = "" Then Exit Sub
Deta_Productos Val(gridDoc.TextMatrix(gridDoc.Row, 10)), gridDoc.TextMatrix(gridDoc.Row, 9)

Sel_grid1 gridDoc, 2, gridDoc.Row, gridDoc.Col
End Sub

Private Sub GridHisto_DblClick()
On Error GoTo sale
If GridHisto.TextMatrix(GridHisto.Row, 7) = "" Then Exit Sub
If CheInd.Value = 0 Then Exit Sub
wRes = MsgBox("Mostrar detalle en Excel ,desea continuar ?", vbQuestion + vbYesNo, "Listado Productos ")
If wRes = vbYes Then
Else

Exit Sub
End If
   
ListaExcelQuiebre GridHisto.TextMatrix(GridHisto.Row, 7), GridHisto.TextMatrix(GridHisto.Row, 8), GridHisto.TextMatrix(GridHisto.Row, 9)
sale:
End Sub

Private Sub GridProd_EnterCell()
LblNom.Caption = GridProd.TextMatrix(GridProd.Row, 2)
End Sub

Private Sub gridvd_Click()
Dim wfini As Date
Dim wffin As Date
If GridD1.TextMatrix(GridD1.Row, GridD1.Col) = "" Then Exit Sub
Sel_grid1 gridvd, 1, gridvd.Row, gridvd.Col
If Left(CmbFre.Text, 1) = 1 Then
 Deta_Documentos loc_CodCli_SAP, Trim(GridD1.TextMatrix(0, GridD1.Col)), CDate(gridvd.TextMatrix(0, gridvd.Col)), (gridvd.TextMatrix(0, gridvd.Col))
End If
If Left(CmbFre.Text, 1) = 2 Then
 Deta_Documentos loc_CodCli_SAP, Trim(GridD1.TextMatrix(0, GridD1.Col)), CDate(gridvd.TextMatrix(1, gridvd.Col)), (gridvd.TextMatrix(2, gridvd.Col))
End If
If Left(CmbFre.Text, 1) = 3 Then

'Primero = DateSerial(Year(Now), Month(Now) + 0, 1)
'Ultimo = DateSerial(Year(Now), Month(Now) + 1, 0)

 wfini = "01/" & Right(gridvd.TextMatrix(0, gridvd.Col), 2) & "/" & Right(gridvd.TextMatrix(1, gridvd.Col), 4)
 wffin = DateSerial(Year(wfini), Month(wfini) + 1, 0)
 Deta_Documentos loc_CodCli_SAP, Trim(GridD1.TextMatrix(0, GridD1.Col)), wfini, wffin
End If

End Sub

Private Sub LisCAT_LostFocus()
AVANEW:
loc_lisCat = ""
For i = 0 To LisCAT.ListCount - 1
If LisCAT.Selected(i) = True Then
  loc_lisCat = loc_lisCat & "'" & LisCAT.List(i) & "',"
End If
Next i
If loc_lisCat = "" Then
  MsgBox "Se debe marcar por lo menos una Categoria"
  LisCAT.Selected(0) = True
  GoTo AVANEW
  Exit Sub
End If
loc_lisCat = Mid(loc_lisCat, 1, Len(loc_lisCat) - 1)
loc_lisCat = " IN (" & loc_lisCat & ")"

End Sub

Private Sub ListaPro_DblClick()
t_codigo.Text = Trim(Right(ListaPro.Text, 20))
ListaPro.Visible = False
t_codigo_KeyPress 13
t_codigo.SetFocus
End Sub

Private Sub ListaPro_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
  ListaPro.Visible = False
  Azul t_codigo, t_codigo
End If
If KeyAscii = 13 Then
  t_codigo.Text = Trim(Right(ListaPro.Text, 20))
  ListaPro.Visible = False
  t_codigo_KeyPress 13
  t_codigo.SetFocus
End If

End Sub

Private Sub ListaPro_LostFocus()
ListaPro.Visible = False
End Sub



Private Sub t_codigo_KeyPress(KeyAscii As Integer)
Dim CADENOMBRE As String * 50
Dim CADEARTI As String * 15
If KeyAscii = 27 Then
 LblProducto.Caption = ""
 t_codigo.Text = ""
 loc_CodCli_SAP = ""
 ' GridCabeD1 ' limpiar
End If

If KeyAscii = 13 Then

 If Left(t_codigo.Text, 1) = "*" Then
    t_codigo.Text = Mid(t_codigo.Text, 2, Len(t_codigo.Text))
    pub_cadena = "select ItemCode, ItemName , SalUnitMsr  from oitm where ItemName like '%" & t_codigo.Text & "%'  order by ItemName"
    'SELECT  * FROM vwu_Abra_MaestroClientes where lictradnum = '" & t_codigo.Text & "'"
    pub_cadena = "SELECT  cardcode, cardname FROM vwu_Abra_MaestroClientes where cardname like '%" & t_codigo.Text & "%'  order by cardname"
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
    ListaPro.Clear
    Do Until X.EOF
        CADENOMBRE = Trim(X!CardName)
        CADEARTI = Trim(X!cardcode)
        ListaPro.AddItem CADENOMBRE & String(2, " ") & CADEARTI
        X.MoveNext
    Loop
    ListaPro.Visible = True
    ListaPro.SetFocus
    DoEvents
    Exit Sub
 End If
   If Trim(t_codigo.Text) = "" Then Exit Sub
    pub_cadena = "SELECT  * FROM vwu_Abra_MaestroClientes where cardcode = '" & t_codigo.Text & "'"
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
    If X.EOF Then
      MsgBox "Cliente No Existe.", 48, ""
      Azul t_codigo, t_codigo
      Exit Sub
    Else
      LblProducto.Caption = Trim(X!CardName)
      loc_CodCli_SAP = Trim(X!cardcode)
      ' Datos de Cliente :
      tdir.Text = Trim(X!direccion)
      tRuc.Text = Trim(X!lictradnum)
      tCumple.Text = ""
      tWeb.Text = Nulo_Valors(X!Web)
      pub_cadena = "select * from vwu_ContactosSocioNegocios where cardcode = '" & t_codigo.Text & "'"
      Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)
      LisCont.Clear
      Do Until X.EOF
        LisCont.AddItem X!ID
      X.MoveNext
      Loop
      
      
      
      
    End If
    
End If
End Sub
Sub GridCabeDetalle()
GridHisto.Cols = 1
GridHisto.Rows = 1
GridHisto.Clear
End Sub
Sub MstDetalleTop100(wcodart As String, wcodcia As String)
If Val(GridD1.TextMatrix(GridD1.Row, GridD1.Col)) = 0 Then GoTo pasapro
GridHisto.Cols = 5
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1650
GridHisto.ColWidth(1) = 900
GridHisto.ColWidth(2) = 0
GridHisto.ColWidth(3) = 900
GridHisto.ColWidth(4) = 1300
GridHisto.TextMatrix(0, 0) = "Fecha/Hora"
GridHisto.TextMatrix(0, 1) = "Usuario"
GridHisto.TextMatrix(0, 2) = "Nro.Reg."
GridHisto.TextMatrix(0, 3) = "Cantidad Req."
GridHisto.TextMatrix(0, 4) = "Comentario"
GridHisto.RowHeight(0) = 300
pub_cadena = "SELECT  top_fechahora , top_usuario, top_numfac , top_cantidad ,  top_comentario FROM ABRA_TOP100P where top_sede = '" & wcodcia & "' and top_estado_log = '' AND top_Codigo = '" & wcodart & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!top_fechahora
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!top_usuario
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = X!top_numfac
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!top_cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = X!top_comentario
  X.MoveNext
Loop
pasapro:
End Sub
Sub MstDetalleOC(wcodart As String, wcodcia As String)
If Val(GridD1.TextMatrix(GridD1.Row, GridD1.Col)) = 0 Then GoTo pasapro
Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents
GridHisto.Cols = 6
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1000
GridHisto.ColWidth(1) = 1000
GridHisto.ColWidth(2) = 1000
GridHisto.ColWidth(3) = 900
GridHisto.ColWidth(4) = 1000
GridHisto.ColWidth(5) = 1000
GridHisto.TextMatrix(0, 0) = "FechaEmi"
GridHisto.TextMatrix(0, 1) = "FechaEntrega"
GridHisto.TextMatrix(0, 2) = "Doc.Num."
GridHisto.TextMatrix(0, 3) = "Cantidad OC."
GridHisto.TextMatrix(0, 4) = "CodUsuario"
GridHisto.TextMatrix(0, 5) = "Prov."

GridHisto.RowHeight(0) = 300
pub_cadena = "SELECT  docdate, docduedate , docnum, USER_code, cantidad  , cardname FROM vwu_Abra_OC_Pendientes  where sede = '" & wcodcia & "'  AND itemcode = '" & wcodart & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!docduedate
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = X!docnum
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = X!USER_code
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Trim(X!CardName)
  X.MoveNext
Loop
Screen.MousePointer = 0
GridHisto.Visible = True
DoEvents

pasapro:
End Sub
Sub MstDetalleTRANF(wcodart As String, wcodcia As String)
GridHisto.Cols = 5
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1000
GridHisto.ColWidth(1) = 1000
GridHisto.ColWidth(2) = 1000
GridHisto.ColWidth(3) = 900
GridHisto.ColWidth(4) = 1000
GridHisto.TextMatrix(0, 0) = "FechaEmi"
GridHisto.TextMatrix(0, 1) = "SedeOrigen"
GridHisto.TextMatrix(0, 2) = "Doc.Num."
GridHisto.TextMatrix(0, 3) = "Cantidad Tranf."
GridHisto.TextMatrix(0, 4) = "CodUsuario"

GridHisto.RowHeight(0) = 300
pub_cadena = "select docdate, location, docnum, cantidad, user_code from vwu_Abra_Transf_Pendientes  where sede = '" & wcodcia & "'  AND itemcode = '" & wcodart & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!Location
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = X!docnum
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = X!USER_code
  X.MoveNext
Loop

End Sub


Private Sub t_codigo_LostFocus()
If ListaPro.Visible = True Then Exit Sub
If Left(t_codigo.Text, 1) = "*" Then
Else
  t_codigo_KeyPress 13
End If
End Sub
Sub MstDetalleCompra(wcodart As String, wcodcia As String)

Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents

GridHisto.Cols = 7
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1000
GridHisto.ColWidth(1) = 0
GridHisto.ColWidth(2) = 1500
GridHisto.ColWidth(3) = 900
GridHisto.ColWidth(4) = 0
GridHisto.ColWidth(5) = 1800
GridHisto.ColWidth(6) = 1000
GridHisto.TextMatrix(0, 0) = "FechaEmi"
GridHisto.TextMatrix(0, 1) = "FechaEntrega"
GridHisto.TextMatrix(0, 2) = "Doc.Num."
GridHisto.TextMatrix(0, 3) = "Cantidad OC."
GridHisto.TextMatrix(0, 4) = "CodUsuario"
GridHisto.TextMatrix(0, 5) = "Prov."
GridHisto.TextMatrix(0, 6) = "NumDoc."
GridHisto.RowHeight(0) = 300

pub_cadena = "EXECUTE [SYP_LlenarGrillaCompraItem_Temp] '" & Trim(wcodart) & "', '" & wcodcia & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'echaOC                 FechaFact               CompraRef   FacturaRef  Factura/Compra                                                                                          Medida               Cantidad                                Moneda Cambio                                  Dscto                                   Proveedor                                                                                            Sede                                                                                                                                                                                                                                                             IdProd               IDSede

Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!FechaFact
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = ""
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Nulo_Valors(X(4))
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = "" ' X!USER_code
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Trim(X!Proveedor)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = Trim(X!CompraRef)
  X.MoveNext
Loop
Screen.MousePointer = 0
GridHisto.Visible = True
DoEvents

pasapro:
LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")

End Sub

Sub MstDetallePromQuiebre(wcodart As String, wcodcia As String)
GridHisto.Cols = 7
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1500
GridHisto.ColWidth(1) = 1000
GridHisto.ColWidth(2) = 700
GridHisto.ColWidth(3) = 800
GridHisto.ColWidth(4) = 0
GridHisto.ColWidth(5) = 0
GridHisto.ColWidth(6) = 0
GridHisto.TextMatrix(0, 0) = "Periodo"
GridHisto.TextMatrix(0, 1) = "Promd(30)"
GridHisto.TextMatrix(0, 2) = "Frec."
GridHisto.TextMatrix(0, 3) = "Nro Frec."
GridHisto.TextMatrix(0, 4) = ""
GridHisto.TextMatrix(0, 5) = ""
GridHisto.TextMatrix(0, 6) = ""
GridHisto.RowHeight(0) = 300
pub_cadena = "select  U_Frecuencia , convert(numeric(13,2),U_Promedio) as U_Prod, U_NroVecesVenta, u_fre_ant, U_PROM_ANT , u_dias_ant  from  [@SYP_TABCOMPRAS] where U_topg = '" & wcodcia & "' AND u_codigoarticulo  = '" & Trim(wcodart) & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.RowHeight(GridHisto.Rows - 1) = 380
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = "Periodo Anterior:"
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Format(X!U_PROM_ANT, "#,##0")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Trim(X!u_fre_ant)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!u_dias_ant, "0")
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.RowHeight(GridHisto.Rows - 1) = 380
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = "Periodo Actual:"
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Format(X!U_Prod, "#,##0")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Trim(X!U_Frecuencia)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!U_NroVecesVenta, "0")
    
End If
LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")

End Sub


Sub MstDetalleVta(wcodart As String, wcodcia As String, wValdias As Integer)
Dim sumdifere  As Currency
Dim wdias As String
wdias = Format(wValdias, "0")
Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents
GridHisto.Cols = 6
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1100
GridHisto.ColWidth(1) = 800
GridHisto.ColWidth(2) = 500
GridHisto.ColWidth(3) = 500
GridHisto.ColWidth(4) = 600
GridHisto.ColWidth(5) = 1000
GridHisto.TextMatrix(0, 0) = "FechaVta"
GridHisto.TextMatrix(0, 1) = "Cantidad"
GridHisto.TextMatrix(0, 2) = "Cant.Trans."
GridHisto.TextMatrix(0, 3) = "Cant.Clien."
GridHisto.TextMatrix(0, 4) = "%Utl"
GridHisto.TextMatrix(0, 5) = "S/.Utl"

GridHisto.RowHeight(0) = 300
pub_cadena = "SELECT DocDate,SUM(CASE WHEN U_BPP_MDTD='07' THEN Quantity * -1 ELSE Quantity END ) AS 'Quantity', " & _
"count (DISTINCT NumAtCard) as nrodoc, count (DISTINCT CardCode) as DisCli, case when sum(LogOperaciones.LineTotal) <> 0 then " & _
" (100- (sum(StockPrice * Quantity  )  * 100) / sum(LogOperaciones.LineTotal)) else  0 end as Porc , sum(StockPrice * Quantity ) as Vcosto ,  sum(LogOperaciones.LineTotal) as VPrecio   FROM LogOperaciones WHERE DocDate BETWEEN DATEADD(DAY,-" & wdias & ",GETDATE()) AND GETDATE() AND " & _
"ItemCode= '" & wcodart & "' AND Sede= '" & wcodcia & "' GROUP BY  DocDate  "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
sumdifere = 0
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.RowHeight(GridHisto.Rows - 1) = 285
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Format(X!Quantity, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = X!nrodoc
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = X!DisCli
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = Format(X!Porc, "0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Format(Val(X!VPrecio) - Val(X!Vcosto), "0.00")
    sumdifere = sumdifere + (Val(X!VPrecio) - Val(X!Vcosto))
  X.MoveNext
Loop
GridHisto.Rows = GridHisto.Rows + 1
GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = "S/. = "
GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Format(sumdifere, "0.00")

LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")
Screen.MousePointer = 0
GridHisto.Visible = True
DoEvents

End Sub

Private Sub tcoda_KeyPress(KeyAscii As Integer)
If KeyAscii = 13 Then
  
End If

End Sub

Sub MstDetalleReserva(wcodart As String, wcodcia As String)
If Val(GridD1.TextMatrix(GridD1.Row, GridD1.Col)) = 0 Then GoTo pasapro
Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents
GridHisto.Cols = 7
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1000
GridHisto.ColWidth(1) = 0
GridHisto.ColWidth(2) = 1500
GridHisto.ColWidth(3) = 800
GridHisto.ColWidth(4) = 1000
GridHisto.ColWidth(5) = 1800
GridHisto.ColWidth(6) = 1000
GridHisto.TextMatrix(0, 0) = "FechaEmi"
GridHisto.TextMatrix(0, 1) = ""
GridHisto.TextMatrix(0, 2) = "Doc.Num."
GridHisto.TextMatrix(0, 3) = "Cantidad Vta."
GridHisto.TextMatrix(0, 4) = "Total S/."
GridHisto.TextMatrix(0, 5) = "Cliente."
GridHisto.TextMatrix(0, 6) = "NumDoc."
GridHisto.RowHeight(0) = 300

pub_cadena = "Select LEFT(a.U_SYP_SEDE,2) AS Sede,a.DocNum,a.DocDate,a.Cardname,a.NumatCard,b.ItemCode,b.OpenQty,a.DocTotal " & _
"from OINV a INNER JOIN INV1 b ON a.DocEntry=b.DocEntry where  b.ItemCode = '" & wcodart & "' and LEFT(a.U_SYP_SEDE,2)  = '" & wcodcia & "'  and " & _
"a.U_SYP_STATUS = 'V' and a.FolioNum is not null and a.FolioPref is not null  AND a.Indicator in ('01','03','12') " & _
 "and a.DocDate between DATEADD(DAY,-90,GETDATE()) AND GETDATE() and a.isIns = 'Y' and a.InvntSttus = 'O' AND b.OpenQty <> 0 "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'echaOC                 FechaFact               CompraRef   FacturaRef  Factura/Compra                                                                                          Medida               Cantidad                                Moneda Cambio                                  Dscto                                   Proveedor                                                                                            Sede                                                                                                                                                                                                                                                             IdProd               IDSede

Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = ""
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = X!numatcard
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!OpenQty, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = Format(X!doctotal, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Trim(X!CardName)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = Trim(X!docnum)
  X.MoveNext
Loop
Screen.MousePointer = 0
GridHisto.Visible = True
pasapro:

LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")

End Sub

Sub MstDetalleSemaforo(wcodart As String, wcodcia As String)
GridHisto.Cols = 7
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1500
GridHisto.ColWidth(1) = 1000
GridHisto.ColWidth(2) = 700
GridHisto.ColWidth(3) = 800
GridHisto.ColWidth(4) = 0
GridHisto.ColWidth(5) = 0
GridHisto.ColWidth(6) = 0
GridHisto.TextMatrix(0, 0) = "Indicador"
GridHisto.TextMatrix(0, 1) = "Valor"
GridHisto.TextMatrix(0, 2) = ""
GridHisto.TextMatrix(0, 3) = ""
GridHisto.TextMatrix(0, 4) = ""
GridHisto.TextMatrix(0, 5) = ""
GridHisto.TextMatrix(0, 6) = ""
GridHisto.RowHeight(0) = 300
pub_cadena = "select  U_Frecuencia , CONVERT(char(20),U_moneda) as tPareto, U_NroVecesVenta   from  [@SYP_TABCOMPRAS] where U_topg = '" & wcodcia & "' AND u_codigoarticulo  = '" & Trim(wcodart) & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.RowHeight(GridHisto.Rows - 1) = 380
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = "Pareto:"
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Format(X!tPareto, "0")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = ""
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = ""

End If
LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")


End Sub



Public Sub ListaExcel(Cade As String)
Dim WVALST As Currency
Dim fila As Integer
Dim xl  As Object
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents

If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "\\terminalsap\SAP - 3A\FotoProducto\LISTAFOTO.xlsx"
xl.Cells(2, 1) = "3A S.A. " & Now
fila = 4

If Cade = "1" Then
xl.Cells(1, 1) = "MERCADERIA CON QUIEBRE DE STOCK "
pub_cadena = "select distinct desse.Name, st.ItemCode ,oitm.ItemName,  (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4))  as quiebre   from [Abra_Stock_Tipo_Almacen]  " & _
     "as st , [@SYP_TABCOMPRAS] as stprom  , oitm , ABRA_SEDES as desse   where (desse.Code =  st.Sede) and  oitm.itemcode  = st.ItemCode  " & _
     "AND stprom.U_Promedio > 0 and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO'  " & _
     "and stprom.U_Promedio <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0  " & _
     "then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0 end  <= " & PUB_IND_QUIEBRE & " " & Wre_filtro & " AND st.U_Columna " & loc_lisCat & "  ORDER BY  (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4)) DESC "
ElseIf Cade = "2" Then
xl.Cells(1, 1) = "MERCADERIA CON SOBRE STOCK - TODAS LAS SEDES PRODUCTOS CON CATEGORIA " & loc_lisCat
pub_cadena = "select distinct desse.Name, st.ItemCode ,oitm.ItemName,  (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4))  as quiebre  , st.Stock, st.AvgPrice , st.BWeight1  from [Abra_Stock_Tipo_Almacen]  " & _
     "as st , [@SYP_TABCOMPRAS] as stprom  , oitm , ABRA_SEDES as desse   where (desse.Code =  st.Sede) and  oitm.itemcode  = st.ItemCode  " & _
     "and st.ItemCode = stprom.U_CodigoArticulo and st.Sede = stprom.U_topg and st.U_SYP_TALM = 'LO'  " & _
     "and stprom.U_Promedio <> 0 and   case when ((convert( numeric(18,2),stprom.U_Promedio) /4)) > 0  " & _
     "then (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0 end  >= 8 " & Wre_filtro & " AND st.U_Columna " & loc_lisCat & "  ORDER BY  (st.Stock /(convert( numeric(18,2),stprom.U_Promedio)  /4)) DESC "
 xl.Cells(4, 4) = "Sem. Vta"
 xl.Cells(4, 5) = "Stock Actual"
 xl.Cells(4, 6) = "Sobre Stock"
 xl.Cells(4, 7) = "En Valor"
 xl.Cells(4, 8) = "En TN"

ElseIf Cade = "3" Then
 xl.Cells(1, 1) = "MERCADERIA ALTA ROTACION "
 xl.Cells(4, 4) = "TIPO"
 xl.Cells(4, 5) = "N. VECES"
 xl.Cells(4, 6) = "PARETO"
 
 pub_cadena = "SELECT    SEDE.Name  , LISTA.U_CodigoArticulo, LISTA.U_Descripcion, LISTA.U_Frecuencia , LISTA.U_NroVecesVenta , LISTA.U_Moneda  FROM   [@SYP_TABCOMPRAS] AS LISTA , ABRA_SEDES AS SEDE where  SEDE.Code =  LISTA.U_topg AND LISTA.U_Frecuencia = 'AR' ORDER BY SEDE.Name, LISTA.U_NroVecesVenta"
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    fila = fila + 1
    If Cade = "3" Then
        xl.Cells(fila, 1) = X!Name
        xl.Cells(fila, 2) = Trim(X!U_CodigoArticulo)
        xl.Cells(fila, 3) = Trim(X!U_Descripcion)
        xl.Cells(fila, 4) = Trim(X!U_Frecuencia)
        xl.Cells(fila, 5) = "'" & Trim(X!U_NroVecesVenta)
        xl.Cells(fila, 6) = "'" & Trim(X!U_Moneda)
    ElseIf Cade = "2" Then
        CADENOMBRE = Trim(X!ItemName)
        CADEARTI = Trim(X!Itemcode)
        xl.Cells(fila, 1) = X!Name
        xl.Cells(fila, 2) = Trim(X!Itemcode)
        xl.Cells(fila, 3) = Trim(X!ItemName)
        xl.Cells(fila, 4) = "'" & Format((X!quiebre), "0")
        xl.Cells(fila, 5) = Val(X!STOCK)
        If Val(X!quiebre) = 0 Then
        WVALST = 0
        Else
        WVALST = (Val(X!STOCK) / Val(X!quiebre)) * (Val(X!quiebre) - 8)
        End If
        xl.Cells(fila, 6) = Val(WVALST)
        xl.Cells(fila, 7) = Format(Val(WVALST) * Val(X!AVGPRICE), "#,##0.00")
        xl.Cells(fila, 8) = Format((Val(WVALST) * Val(X!BWeight1) / 1000), "#,##0.00")
        
    Else
        CADENOMBRE = Trim(X!ItemName)
        CADEARTI = Trim(X!Itemcode)
        xl.Cells(fila, 1) = X!Name
        xl.Cells(fila, 2) = Trim(X!Itemcode)
        xl.Cells(fila, 3) = Trim(X!ItemName)
        xl.Cells(fila, 4) = Trim(X!quiebre)
        
    End If
    X.MoveNext
Loop

xl.DisplayAlerts = False
xl.Worksheets(1).Protect ""
xl.Application.Visible = True
Set xl = Nothing
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub
Sub MstDetalleQuiebre(wcodart As String, wcodcia As String)
Dim cqui  As String
'On Error GoTo sigue
If GridD1.Visible = False Then Exit Sub

GridHisto.Cols = 10
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.Visible = False
DoEvents
GridHisto.ColWidth(0) = 800
GridHisto.ColWidth(1) = 1500
GridHisto.ColWidth(2) = 400
GridHisto.ColWidth(3) = 400
GridHisto.ColWidth(4) = 600
GridHisto.ColWidth(5) = 0
GridHisto.ColWidth(6) = 0
GridHisto.ColWidth(7) = 0
GridHisto.ColWidth(8) = 0
GridHisto.ColWidth(9) = 0

GridHisto.TextMatrix(0, 0) = "Usuario"
GridHisto.TextMatrix(0, 1) = "Lineas"
GridHisto.TextMatrix(0, 2) = "C/Quiebre"
GridHisto.TextMatrix(0, 3) = "S/Quiebre"
GridHisto.TextMatrix(0, 4) = "%Disponib."
GridHisto.TextMatrix(0, 5) = "" '
GridHisto.TextMatrix(0, 6) = "" '
GridHisto.TextMatrix(0, 7) = "" ' cia
GridHisto.TextMatrix(0, 8) = "" ' clase
GridHisto.TextMatrix(0, 9) = "" ' empleado

GridHisto.RowHeight(0) = 300
pub_cadena = "select  oslp.SlpName, clas.name, sum(CASE WHEN ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) <= " & PUB_IND_QUIEBRE & " " & _
"THEN 1 else 0 end)  AS Acu_Quiebre , sum(CASE WHEN  ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) > " & PUB_IND_QUIEBRE & "  THEN 1 else 0 end ) AS Acu_Resto  from [Abra_Stock_Tipo_Almacen]  as st , " & _
"  [@SYP_TABCOMPRAS] as stprom  ,  oitm, [@SYP_SUBDIVI] clas , oslp where   (clas.code = oitm.U_SYP_SUBDIVI )  and     oitm.ItemCode = st.ItemCode " & _
"   and st.ItemCode = stprom.U_CodigoArticulo   and (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla))  and st.Sede = stprom.U_topg and    st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & "  and stprom.U_Promedio <> 0 and " & _
    " st.Sede  = '" & wcodcia & "' AND     Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0       then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end        >=0  group by oslp.SlpName, clas.name order by oslp.SlpName, clas.name"

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
cqui = Trim(X!SlpName)
End If
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    If Trim(cqui) <> Trim(X!SlpName) Then
    cqui = Trim(X!SlpName)
      GridHisto.Rows = GridHisto.Rows + 1
    End If
    GridHisto.RowHeight(GridHisto.Rows - 1) = 300
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = Mid(Trim(X!SlpName), Len(Left(Trim(X!SlpName), 12)), Len(Trim(X!SlpName)))
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Trim(X!Name)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Nulo_Valor0(X!Acu_Quiebre)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Nulo_Valor0(X!Acu_Resto)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = Format((Val(GridHisto.TextMatrix(GridHisto.Rows - 1, 3)) * 100) / (Val(GridHisto.TextMatrix(GridHisto.Rows - 1, 2)) + Val(GridHisto.TextMatrix(GridHisto.Rows - 1, 3))), "0.00")
    
    GridHisto.TextMatrix(GridHisto.Rows - 1, 7) = wcodcia
    GridHisto.TextMatrix(GridHisto.Rows - 1, 8) = Trim(X!Name)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 9) = Trim(X!SlpName)
    If Val(GridHisto.TextMatrix(GridHisto.Rows - 1, 4)) < 90 Then
        GridHisto.Col = 4
        GridHisto.Row = GridHisto.Rows - 1
        GridHisto.CellForeColor = vbRed
    End If
    X.MoveNext
Loop


LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")
GridHisto.Visible = True
DoEvents

Exit Sub
sigue:
End Sub

Public Sub ListaExcelQuiebre(wcia As String, wClase As String, wusu As String)
Dim fila As Integer
Dim xl  As Object
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim WVALPROY As Currency
Dim WACUMUN As Currency
Screen.MousePointer = 13
DoEvents

If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "\\terminalsap\SAP - 3A\FotoProducto\LISTAq.xlsx"
xl.Cells(2, 1) = "3A S.A. " & Now
fila = 4
xl.Cells(1, 1) = "LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - " & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
pub_cadena = "select  oslp.SlpName, " & _
"clas.Name, st.ItemCode , stprom.U_Descripcion , clas.Code, (Convert(Char(10), oslp.U_SYP_VCOD)) " & _
",((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) as proy , st.StockNeto , st.AvgPrice , stprom.U_Frecuencia  from [Abra_Stock_Tipo_Almacen]  as st , " & _
"  [@SYP_TABCOMPRAS] as stprom  ,  oitm, [@SYP_SUBDIVI] clas , oslp where " & _
  " (clas.Code = oitm.U_SYP_SUBDIVI )  and  (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla)) and " & _
     "oitm.ItemCode = st.ItemCode    and st.ItemCode = stprom.U_CodigoArticulo    and st.Sede = stprom.U_topg and " & _
   " st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & "  and stprom.U_Promedio <> 0 and   convert(char(40),oslp.SlpName) = '" & wusu & "' and clas.name = '" & wClase & "' and st.Sede  = '" & wcia & "'  AND " & _
    "Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0       then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end " & _
    "   >=0  order by Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0       then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
WACUMUN = 0
Do Until X.EOF
    fila = fila + 1
'    CADENOMBRE = Trim(X!ItemName)
 '   CADEARTI = Trim(X!ItemCode)
    xl.Cells(fila, 1) = Trim(X!SlpName)
    xl.Cells(fila, 2) = Trim(X!Name)
    xl.Cells(fila, 3) = Trim(X!Itemcode)
    xl.Cells(fila, 4) = Trim(X!U_Descripcion)
    WVALPROY = Val(Nulo_Valor0(X!proy))
    If WVALPROY < PUB_IND_QUIEBRE Then
    WVALPROY = WVALPROY * -1
    End If
    xl.Cells(fila, 5) = WVALPROY
    xl.Cells(fila, 6) = Val(X!STOCKNETO)
    xl.Cells(fila, 7) = Format(Val(X!AVGPRICE) * Val(X!STOCKNETO), "0.00")
    xl.Cells(fila, 8) = Trim(X!U_Frecuencia)
    If Val(xl.Cells(fila, 5)) > 8 Then
    xl.Cells(fila, 9) = Val(xl.Cells(fila, 6)) / Val(xl.Cells(fila, 5))
    xl.Cells(fila, 10) = Val(xl.Cells(fila, 7)) / Val(xl.Cells(fila, 6))
    xl.Cells(fila, 11) = Val(xl.Cells(fila, 5)) - 8
    xl.Cells(fila, 12) = Val(xl.Cells(fila, 9)) * Val(xl.Cells(fila, 11))
    xl.Cells(fila, 13) = Val(xl.Cells(fila, 10)) * Val(xl.Cells(fila, 12))
    WACUMUN = WACUMUN + Val(xl.Cells(fila, 13))
    xl.Cells(fila, 14) = Val(xl.Cells(fila, 12)) * 100 / Val(xl.Cells(fila, 6))
    End If
    
    X.MoveNext
Loop
fila = fila + 1
xl.Cells(fila, 8) = "S/. = "
xl.Cells(fila, 13) = Val(WACUMUN)

xl.DisplayAlerts = False
xl.Worksheets(1).Protect ""
xl.Application.Visible = True
Set xl = Nothing
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub


Sub Vta_MstDetalleVta(wcodClie As String, wcodcia As String, TipoFre As Integer, IndCA As Integer)
Dim wcol As Integer
Dim wultimafec As Date
Dim wdsemult As Integer
'If Val(GridD1.TextMatrix(GridD1.Row, GridD1.Col)) = 0 Then GoTo pasapro

Screen.MousePointer = 13
gridvd.Visible = False
DoEvents
If TipoFre = 1 Then
    gridvd.Cols = 1
    gridvd.Rows = 4
    gridvd.Clear
    gridvd.RowHeight(3) = 300
    If IndCA = 4 Then
    pub_cadena = "select  docdate ,sum(doctotal) as Montovta from vwu_Abra_VentasAcumuladas where  sede = '" & wcodcia & "' and (U_SYP_CODPROFLET <> cardcode) AND U_SYP_CODPROFLET = '" & wcodClie & "' and docdate >= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' group by docdate order by docdate desc"
    Else
    pub_cadena = "select  docdate ,sum(doctotal) as Montovta from vwu_Abra_VentasAcumuladas where  sede = '" & wcodcia & "' and cardcode = '" & wcodClie & "' and docdate >= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' group by docdate order by docdate desc"
    End If
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    wcol = 0
    gridvd.Cols = 1
    Do Until X.EOF
     gridvd.TextMatrix(0, wcol) = Format(X!DOCDATE, "dd/mm/yyyy")
     gridvd.TextMatrix(1, wcol) = UCase(Format(X!DOCDATE, "dddd"))
     gridvd.ColWidth(wcol) = 950
     If wcol = 0 Then
      wdiat = LK_FECHA_DIA - X!DOCDATE
     Else
       wdiat = wultimafec - X!DOCDATE
     End If
     gridvd.TextMatrix(2, wcol) = wdiat
     gridvd.TextMatrix(3, wcol) = Format(Nulo_Valor0(X!Montovta), "##,###.00")
     gridvd.Col = wcol
     gridvd.Row = 3
     gridvd.CellFontSize = 8
     wultimafec = Format(X!DOCDATE, "dd/mm/yyyy")
     wcol = wcol + 1
    X.MoveNext
    If Not X.EOF Then gridvd.Cols = gridvd.Cols + 1
    Loop
ElseIf TipoFre = 2 Then
    gridvd.Cols = 1
    gridvd.Rows = 5
    gridvd.Clear
    gridvd.RowHeight(4) = 300
    pub_cadena = "SELECT t1.NroSemana,B1H_CSPS.fn_ObtenerCadenaPeriodoSemana (t1.anio,t1.NroSemana) AS Periodo " & _
    " ,t1.Importe From (select DATEPART ( isowk , docdate  ) AS NroSemana ,DATEPART(YEAR,DocDate) AS Anio ,sum(doctotal) as Importe from vwu_Abra_VentasAcumuladas where " & _
    "sede = '" & wcodcia & "' and cardcode = '" & wcodClie & "' and docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "'  group by DATEPART ( isowk , docdate  ),DATEPART(YEAR,DocDate) ) t1 ORDER BY t1.Anio desc ,t1.NroSemana desc "
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    wcol = 0
    gridvd.Cols = 1
    Do Until X.EOF
     gridvd.TextMatrix(0, wcol) = "Sem: " & Format(X!NroSemana, "0") ' Format(X!docdate, "dd/mm/yyyy")
     gridvd.TextMatrix(1, wcol) = Left(X!Periodo, 10) '  UCase(Format(X!docdate, "dddd"))
     gridvd.TextMatrix(2, wcol) = Mid(X!Periodo, 14, 10) '  UCase(Format(X!docdate, "dddd"))
     gridvd.ColWidth(wcol) = 950
     If wcol = 0 Then
       wdiat = Val(Format(LK_FECHA_DIA, "ww")) - X!NroSemana
     Else
       wdiat = wdsemult - X!NroSemana
     End If
     If wdiat < 0 Then
      'Print Format("31/12/2013", "ww")
      wdiat = wdsemult + (Val(Format("31/12/" & Format(Mid(X!Periodo, 14, 10), "yyyy"), "ww")) - X!NroSemana)
     End If
     gridvd.TextMatrix(3, wcol) = wdiat
     
     gridvd.TextMatrix(4, wcol) = Format(Nulo_Valor0(X!Importe), "##,###.00")
     gridvd.Col = wcol
     gridvd.Row = 3
     gridvd.CellFontSize = 8
     wdsemult = X!NroSemana
     wcol = wcol + 1
    X.MoveNext
    If Not X.EOF Then gridvd.Cols = gridvd.Cols + 1
    Loop
    
ElseIf TipoFre = 3 Then
    gridvd.Cols = 1
    gridvd.Rows = 5
    gridvd.Clear
    gridvd.RowHeight(3) = 300
    pub_cadena = " SELECT DATEPART(MONTH,docdate) as Mes ,DATEPART(YEAR,docdate) as Ano ,sum(doctotal) as Importe " & _
    " from vwu_Abra_VentasAcumuladas where sede = '" & wcodcia & "' and cardcode = '" & wcodClie & "' and docdate>= '" & Format(lk_fecha_newper, "dd/mm/yyyy ") & "' " & _
    " GROUP BY DATEPART(YEAR,docdate),DATEPART(MONTH,docdate) ORDER BY DATEPART(YEAR,docdate) desc ,DATEPART(MONTH,docdate) desc"
    
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    wcol = 0
    gridvd.Cols = 1
    Do Until X.EOF
     gridvd.TextMatrix(0, wcol) = "Mes: " & Format(X!mes, "00") ' Format(X!docdate, "dd/mm/yyyy")
     gridvd.TextMatrix(1, wcol) = "Año: " & Format(X!ano, "0") ' Format(X!docdate, "dd/mm/yyyy")
     'gridvd.TextMatrix(1, wcol) = ""
     'gridvd.TextMatrix(2, wcol) = ""
     gridvd.ColWidth(wcol) = 950
     If wcol = 0 Then
       wdiat = Val(Format(LK_FECHA_DIA, "mm")) - X!mes
     Else
       wdiat = wdsemult - X!mes
     End If
     If wdiat < 0 Then
      
      wdiat = wdsemult + (12 - X!mes)
     End If
     gridvd.TextMatrix(2, wcol) = wdiat
     gridvd.TextMatrix(3, wcol) = Format(Nulo_Valor0(X!Importe), "##,###.00")
     gridvd.Col = wcol
     gridvd.Row = 3
     gridvd.CellFontSize = 8
     wdsemult = X!mes
     wcol = wcol + 1
    X.MoveNext
    If Not X.EOF Then gridvd.Cols = gridvd.Cols + 1
    Loop
    

End If


Screen.MousePointer = 0
gridvd.Visible = True
gridDoc.Visible = True
gridDoc.Rows = 1
gridDoc.Clear
GridProd.Rows = 1
GridProd.Clear
CmbFre.Tag = CmbFre.ListIndex
pasapro:

'LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
'LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
'LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")

End Sub


Sub Deta_Documentos(wcodClie As String, wcodcia As String, wFechaIni As Date, wFechaFin As Date)
Dim wfil As Integer
    gridDoc.Visible = False
    DoEvents
    gridDoc.Cols = 11
    gridDoc.Rows = 1
    gridDoc.RowHeight(0) = 300
    gridDoc.Clear
    LblNom.Caption = ""
    'gridDoc.RowHeight(3) = 300
    gridDoc.TextMatrix(0, 0) = "Item"
    gridDoc.ColWidth(0) = 250
    gridDoc.TextMatrix(0, 1) = "Fec.Emis"
    gridDoc.ColWidth(1) = 950
    gridDoc.TextMatrix(0, 2) = "Nro.Docum"
    gridDoc.ColWidth(2) = 1400
    gridDoc.TextMatrix(0, 3) = "Mon"
    gridDoc.ColWidth(3) = 300
    gridDoc.TextMatrix(0, 4) = "Vta.Orig."
    gridDoc.ColWidth(4) = 850
    gridDoc.TextMatrix(0, 5) = "Vta.Soles"
    gridDoc.ColWidth(5) = 900
    gridDoc.TextMatrix(0, 6) = "TipoVta"
    gridDoc.ColWidth(6) = 600
    gridDoc.TextMatrix(0, 7) = "Usuario"
    gridDoc.ColWidth(7) = 700
    gridDoc.TextMatrix(0, 8) = ""
    gridDoc.ColWidth(8) = 0
    gridDoc.TextMatrix(0, 9) = "Indicador"
    gridDoc.ColWidth(9) = 0
    gridDoc.TextMatrix(0, 10) = "DocEntry"
    gridDoc.ColWidth(10) = 0
    If Fralista.Caption = "CA" Then
        pub_cadena = "select * from vwu_Abra_VentasAcumuladas where sede = '" & wcodcia & "' and  docdate>= '" & Format(wFechaIni, "dd/mm/yyyy ") & "' and docdate <= '" & Format(wFechaFin, "dd/mm/yyyy ") & "' and U_SYP_CODPROFLET  = '" & wcodClie & "'"
    Else
        pub_cadena = "select * from vwu_Abra_VentasAcumuladas where sede = '" & wcodcia & "' and  docdate>= '" & Format(wFechaIni, "dd/mm/yyyy ") & "' and docdate <= '" & Format(wFechaFin, "dd/mm/yyyy ") & "' and cardcode = '" & wcodClie & "'"
    End If
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    wfil = 0
    gridDoc.Rows = 1
    Do Until X.EOF
     wfil = wfil + 1
     gridDoc.Rows = gridDoc.Rows + 1
     gridDoc.RowHeight(gridDoc.Rows - 1) = 300
     gridDoc.TextMatrix(wfil, 0) = Format(wfil, "0")
     gridDoc.TextMatrix(wfil, 1) = Format(X!DOCDATE, "dd/mm/yyyy")
     gridDoc.TextMatrix(wfil, 2) = Trim(X!numatcard)
     gridDoc.TextMatrix(wfil, 3) = Trim(X!doccur)
     gridDoc.TextMatrix(wfil, 4) = Format(X!imporiginal, "##,##0.00")
     gridDoc.TextMatrix(wfil, 5) = Format(X!doctotal, "##,##0.00")
     gridDoc.TextMatrix(wfil, 6) = Trim(X!tipoventa)
     gridDoc.TextMatrix(wfil, 7) = Trim(X!SlpName)
     
     gridDoc.TextMatrix(wfil, 9) = Trim(X!Indicator)
     gridDoc.TextMatrix(wfil, 10) = Trim(X!docentry)
     
     
     X.MoveNext
     
    Loop
    
gridDoc.Visible = True
GridProd.Rows = 1
GridProd.Clear
    DoEvents
End Sub
Sub Deta_Productos(wDocEntry As Currency, Indicator As String)
Dim wfil As Integer
    LblNom.Caption = ""
    GridProd.Visible = False
    DoEvents
    GridProd.Cols = 11
    GridProd.Rows = 1
    GridProd.Clear
    
    GridProd.TextMatrix(0, 0) = "Item"
    GridProd.ColWidth(0) = 200
    GridProd.TextMatrix(0, 1) = "Codigo"
    GridProd.ColWidth(1) = 630
    GridProd.TextMatrix(0, 2) = "Descripcion"
    GridProd.ColWidth(2) = 2850
    GridProd.TextMatrix(0, 3) = "Unidad"
    GridProd.ColWidth(3) = 0
    GridProd.TextMatrix(0, 4) = "Cantid"
    GridProd.ColWidth(4) = 600
    GridProd.TextMatrix(0, 5) = "Precio"
    GridProd.ColWidth(5) = 650
    GridProd.TextMatrix(0, 6) = "%Desc"
    GridProd.ColWidth(6) = 450
    GridProd.TextMatrix(0, 7) = "SubTotal"
    GridProd.ColWidth(7) = 700
    GridProd.TextMatrix(0, 8) = ""
    GridProd.ColWidth(8) = 0
    GridProd.TextMatrix(0, 9) = ""
    GridProd.ColWidth(9) = 0
    GridProd.TextMatrix(0, 10) = ""
    GridProd.ColWidth(10) = 0
    GridProd.RowHeight(0) = 320
    For i = 0 To GridProd.Cols - 1
    GridProd.Row = 0
    GridProd.Col = i
    GridProd.CellFontSize = 8
    Next i
    pub_cadena = "select * from vwu_Abra_DetalleVentasAcumuladas where DOCENTRY = " & wDocEntry & " AND INDICATOR = '" & Indicator & "' "
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    wfil = 0
    GridProd.Rows = 1
    Do Until X.EOF
     wfil = wfil + 1
     
     GridProd.Rows = GridProd.Rows + 1
     GridProd.RowHeight(GridProd.Rows - 1) = 300
     GridProd.TextMatrix(wfil, 0) = Format(wfil, "0")
     GridProd.TextMatrix(wfil, 1) = Format(X!Itemcode, "dd/mm/yyyy")
     GridProd.TextMatrix(wfil, 2) = Trim(Nulo_Valors(X!Dscription))
     GridProd.TextMatrix(wfil, 3) = "--"
     GridProd.TextMatrix(wfil, 4) = Format(X!Quantity, "##,##0.0#")
     GridProd.TextMatrix(wfil, 5) = Format(X!Preciosigv, "##,##0.00")
     GridProd.TextMatrix(wfil, 6) = Format(X!discprcnt, "0.00")
     GridProd.TextMatrix(wfil, 7) = Format(X!Linetotal, "##,##0.00")
     
     GridProd.TextMatrix(wfil, 9) = ""
     GridProd.TextMatrix(wfil, 10) = ""
     
     
     X.MoveNext
     
    Loop
    
GridProd.Visible = True
    DoEvents
End Sub

Sub Sel_grid1(wgrid As MSFlexGrid, wtip As Integer, wrow As Integer, wcol As Integer)
If wtip = 1 Then
    For i = 0 To wgrid.Cols - 1
      wgrid.Col = i
      wgrid.Row = wrow
      wgrid.CellBackColor = QBColor(15)
    Next i
    wgrid.Col = wcol
    wgrid.Row = wrow
    wgrid.CellBackColor = QBColor(14)
End If
If wtip = 2 Then
    For i = 0 To wgrid.Cols - 1
      For j = 1 To wgrid.Rows - 1
        wgrid.Col = i
        wgrid.Row = j
        wgrid.CellBackColor = QBColor(15)
      Next j
    Next i

    For i = 0 To wgrid.Cols - 1
      wgrid.Col = i
      wgrid.Row = wrow
      wgrid.CellBackColor = QBColor(14)
    Next i
    wgrid.Col = wcol
    wgrid.Row = wrow
End If

End Sub

Private Sub tPerMes_Change()
If Val(tPerMes.Text) > 0 And Val(tPerMes.Text) <= 12 Then
lk_NroMeses = Val(tPerMes.Text)
Else
lk_NroMeses = 10
tPerMes.Text = 10
End If
lk_fecha_newper = DateAdd("m", lk_NroMeses * -1, LK_FECHA_DIA)
lblper.Caption = "Periodo Analizado: " & lk_fecha_newper & " a " & LK_FECHA_DIA & " - " & lk_NroMeses & " Meses"
End Sub


Public Sub repoex()
Dim ps_penme As rdoResultset
Dim fila As Integer

Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim WVALPROY As Currency
Dim WACUMUN As Currency

Screen.MousePointer = 13
DoEvents

Dim xl  As Object
If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
xl.Workbooks.Open "\\SERVIDORSAP\SAP - 3A\FotoProducto\LISTAq.xlsx"
xl.Cells(2, 1) = "3A S.A. " & Now
fila = 4
xl.Cells(1, 1) = "LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - " & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
pub_cadena = "select  oslp.SlpName, " & _
"clas.Name, st.ItemCode , stprom.U_Descripcion , clas.Code, (Convert(Char(10), oslp.U_SYP_VCOD)) " & _
",((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) as proy , st.StockNeto , st.AvgPrice , stprom.U_Frecuencia  from [Abra_Stock_Tipo_Almacen]  as st , " & _
"  [@SYP_TABCOMPRAS] as stprom  ,  oitm, [@SYP_SUBDIVI] clas , oslp where " & _
  " (clas.Code = oitm.U_SYP_SUBDIVI )  and  (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla)) and " & _
     "oitm.ItemCode = st.ItemCode    and st.ItemCode = stprom.U_CodigoArticulo    and st.Sede = stprom.U_topg and " & _
   " st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & "  and stprom.U_Promedio <> 0 and   convert(char(40),oslp.SlpName) = '" & wusu & "' and clas.name = '" & wClase & "' and st.Sede  = '" & wcia & "'  AND " & _
    "Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0       then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end " & _
    "   >=0  order by Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0       then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
WACUMUN = 0
Do Until X.EOF
    fila = fila + 1
'    CADENOMBRE = Trim(X!ItemName)
 '   CADEARTI = Trim(X!ItemCode)
    xl.Cells(fila, 1) = Trim(X!SlpName)
    xl.Cells(fila, 2) = Trim(X!Name)
    xl.Cells(fila, 3) = Trim(X!Itemcode)
    xl.Cells(fila, 4) = Trim(X!U_Descripcion)
    WVALPROY = Val(Nulo_Valor0(X!proy))
    If WVALPROY < PUB_IND_QUIEBRE Then
    WVALPROY = WVALPROY * -1
    End If
    xl.Cells(fila, 5) = WVALPROY
    xl.Cells(fila, 6) = Val(X!STOCKNETO)
    xl.Cells(fila, 7) = Format(Val(X!AVGPRICE) * Val(X!STOCKNETO), "0.00")
    xl.Cells(fila, 8) = Trim(X!U_Frecuencia)
    'If WVALPROY <= 0 Then
     pub_cadena = "SELECT  sum(cantidad) as cantiOC FROM vwu_Abra_OC_Pendientes  where sede = '" & wcia & "'  AND itemcode = '" & Trim(X!Itemcode) & "'"
     Set ps_penme = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
     If Not ps_penme.EOF Then
        xl.Cells(fila, 15) = Nulo_Valor0(ps_penme!cantiOC)
     End If
    'End If
    pub_cadena = "select sum(cantidad) as cantiTr from vwu_Abra_Transf_Pendientes  where sede = '" & wcia & "'  AND itemcode = '" & Trim(X!Itemcode) & "'"
    Set ps_penme = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
    If Not ps_penme.EOF Then
        xl.Cells(fila, 16) = Nulo_Valor0(ps_penme!cantiTr)
    End If
    If Val(xl.Cells(fila, 5)) > 8 Then
    xl.Cells(fila, 9) = Val(xl.Cells(fila, 6)) / Val(xl.Cells(fila, 5))
    xl.Cells(fila, 10) = Val(xl.Cells(fila, 7)) / Val(xl.Cells(fila, 6))
    xl.Cells(fila, 11) = Val(xl.Cells(fila, 5)) - 8
    xl.Cells(fila, 12) = Val(xl.Cells(fila, 9)) * Val(xl.Cells(fila, 11))
    xl.Cells(fila, 13) = Val(xl.Cells(fila, 10)) * Val(xl.Cells(fila, 12))
    WACUMUN = WACUMUN + Val(xl.Cells(fila, 13))
    xl.Cells(fila, 14) = Val(xl.Cells(fila, 12)) * 100 / Val(xl.Cells(fila, 6))
   
    End If
    
    X.MoveNext
Loop
fila = fila + 1
xl.Cells(fila, 8) = "S/. = "
xl.Cells(fila, 13) = Val(WACUMUN)

xl.DisplayAlerts = False
xl.Worksheets(1).Protect ""
xl.Application.Visible = True
Set xl = Nothing
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub


Public Sub CadeGrid()
GridCli.Cols = 15
GridCli.Rows = 1

GridCli.RowHeight(0) = 350
GridCli.ColWidth(0) = 800
GridCli.ColWidth(1) = 1000
GridCli.ColWidth(2) = 2800
GridCli.ColWidth(3) = 0
GridCli.ColWidth(4) = 0
GridCli.ColWidth(5) = 700
GridCli.ColWidth(6) = 700
GridCli.ColWidth(7) = 700
GridCli.ColWidth(8) = 700
GridCli.ColWidth(9) = 700
GridCli.ColWidth(10) = 700
GridCli.ColWidth(11) = 700
GridCli.ColWidth(12) = 700
GridCli.ColWidth(13) = 0
GridCli.ColWidth(14) = 0

GridCli.TextMatrix(0, 0) = "Sede"
GridCli.TextMatrix(0, 1) = "Codigo"
GridCli.TextMatrix(0, 2) = "Nombre/Razón Social"
GridCli.TextMatrix(0, 3) = ""
GridCli.TextMatrix(0, 4) = ""

GridCli.TextMatrix(0, 5) = "FR"
GridCli.TextMatrix(0, 6) = "V-FR"

GridCli.TextMatrix(0, 7) = "PAR"
GridCli.TextMatrix(0, 8) = "V-PAR"

GridCli.TextMatrix(0, 9) = "Ind-UTIL"
GridCli.TextMatrix(0, 10) = "V-UT%"

GridCli.TextMatrix(0, 11) = "D.ATR"
GridCli.TextMatrix(0, 12) = "V-D.ATR"

GridCli.TextMatrix(0, 13) = ""
GridCli.TextMatrix(0, 14) = ""




End Sub
