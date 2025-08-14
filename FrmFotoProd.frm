VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.ocx"
Begin VB.Form FrmFotoProd 
   BackColor       =   &H80000000&
   Caption         =   "Foto del Producto Vr. 2017-(Abr-2017)"
   ClientHeight    =   10320
   ClientLeft      =   165
   ClientTop       =   450
   ClientWidth     =   20160
   BeginProperty Font 
      Name            =   "MS Serif"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmFotoProd.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   10320
   ScaleWidth      =   20160
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdCRM 
      Caption         =   "CRM"
      Height          =   495
      Left            =   19440
      TabIndex        =   100
      Top             =   8160
      Visible         =   0   'False
      Width           =   495
   End
   Begin VB.Frame FraQuiebre 
      BackColor       =   &H000080FF&
      BorderStyle     =   0  'None
      Caption         =   "Frame6"
      Height          =   3495
      Left            =   9960
      TabIndex        =   86
      Top             =   9720
      Visible         =   0   'False
      Width           =   9135
      Begin VB.ComboBox CmbPorc 
         Height          =   315
         ItemData        =   "FrmFotoProd.frx":0442
         Left            =   4560
         List            =   "FrmFotoProd.frx":0455
         Style           =   2  'Dropdown List
         TabIndex        =   95
         Top             =   3120
         Width           =   870
      End
      Begin VB.Timer tHora 
         Interval        =   1000
         Left            =   5520
         Top             =   3360
      End
      Begin VB.CommandButton CmdMsg 
         Caption         =   "Actualizar (1).."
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
         Left            =   6000
         Style           =   1  'Graphical
         TabIndex        =   92
         Top             =   3120
         Width           =   1815
      End
      Begin VB.Timer TimerQ 
         Enabled         =   0   'False
         Interval        =   10000
         Left            =   8760
         Top             =   3120
      End
      Begin VB.CommandButton CmdLin 
         Caption         =   "Lin"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   91
         Top             =   3120
         Width           =   615
      End
      Begin VB.ListBox ListaLinQ 
         Height          =   2760
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   89
         Top             =   240
         Visible         =   0   'False
         Width           =   3255
      End
      Begin VB.CommandButton CmdCierreQ 
         Height          =   375
         Left            =   8040
         Picture         =   "FrmFotoProd.frx":0486
         Style           =   1  'Graphical
         TabIndex        =   87
         Top             =   3050
         Width           =   615
      End
      Begin MSFlexGridLib.MSFlexGrid GridQuiebre 
         Height          =   2775
         Left            =   120
         TabIndex        =   88
         Top             =   240
         Width           =   8895
         _ExtentX        =   15690
         _ExtentY        =   4895
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedCols       =   0
         BackColorFixed  =   4210688
         ForeColorFixed  =   16777215
         BackColorBkg    =   16777215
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
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "%"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   255
         Index           =   1
         Left            =   5520
         TabIndex        =   94
         Top             =   3120
         Width           =   255
      End
      Begin VB.Label Label9 
         BackStyle       =   0  'Transparent
         Caption         =   "Quiebre Mayo al:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   375
         Index           =   0
         Left            =   3840
         TabIndex        =   93
         Top             =   3000
         Width           =   735
      End
      Begin VB.Label LblLineas 
         BackStyle       =   0  'Transparent
         Caption         =   ".. .. ."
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
         Left            =   960
         TabIndex        =   90
         Top             =   3120
         Width           =   3015
      End
   End
   Begin VB.ListBox ListaPro 
      BackColor       =   &H00FFFFFF&
      BeginProperty Font 
         Name            =   "Courier New"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5460
      Left            =   3615
      TabIndex        =   4
      Top             =   960
      Visible         =   0   'False
      Width           =   11895
   End
   Begin VB.Frame framax 
      BackColor       =   &H000080FF&
      BorderStyle     =   0  'None
      ForeColor       =   &H00FFFFFF&
      Height          =   3495
      Left            =   1800
      TabIndex        =   78
      Top             =   6720
      Width           =   8175
      Begin VB.CheckBox CheCompe 
         Appearance      =   0  'Flat
         BackColor       =   &H000080FF&
         Caption         =   "SIEMPRE PRECIO COMPETENCIA."
         BeginProperty Font 
            Name            =   "Arial Narrow"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000008&
         Height          =   375
         Left            =   6120
         TabIndex        =   99
         Top             =   80
         Width           =   1575
      End
      Begin MSFlexGridLib.MSFlexGrid GridHisto 
         Height          =   2895
         Left            =   120
         TabIndex        =   79
         Top             =   480
         Width           =   7935
         _ExtentX        =   13996
         _ExtentY        =   5106
         _Version        =   393216
         Rows            =   3
         Cols            =   3
         FixedCols       =   0
         BackColorFixed  =   4210688
         ForeColorFixed  =   16777215
         BackColorBkg    =   16777215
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
      Begin VB.Label LblSedeDetalle 
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000000FF&
         Height          =   195
         Left            =   150
         TabIndex        =   97
         Top             =   45
         Width           =   3630
      End
      Begin VB.Label Label6 
         BackStyle       =   0  'Transparent
         Caption         =   "CARGANDO ..."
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
         Left            =   2040
         TabIndex        =   81
         Top             =   1080
         Width           =   5895
      End
      Begin VB.Label lblProductoC 
         BackStyle       =   0  'Transparent
         Caption         =   ".."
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
         Left            =   240
         TabIndex        =   80
         Top             =   240
         Width           =   6135
      End
   End
   Begin VB.Frame Frame1 
      BackColor       =   &H80000000&
      Caption         =   "Indicadores :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3495
      Left            =   10200
      TabIndex        =   6
      Top             =   6720
      Width           =   9735
      Begin VB.CommandButton CmdParetos 
         BackColor       =   &H00C0FFFF&
         Caption         =   "Paretos"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   101
         Top             =   240
         Width           =   1335
      End
      Begin VB.CommandButton CmdParam 
         BackColor       =   &H80000000&
         Caption         =   "PARAMETROS"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   6
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   7200
         Picture         =   "FrmFotoProd.frx":0AA5
         Style           =   1  'Graphical
         TabIndex        =   98
         Top             =   1800
         Width           =   855
      End
      Begin VB.Frame Frame5 
         BackColor       =   &H80000000&
         Height          =   3015
         Left            =   2400
         TabIndex        =   83
         Top             =   120
         Width           =   2535
         Begin VB.CommandButton CmdMoni 
            Height          =   615
            Left            =   1080
            Picture         =   "FrmFotoProd.frx":0EE7
            Style           =   1  'Graphical
            TabIndex        =   84
            Top             =   960
            Width           =   615
         End
         Begin VB.Label Label8 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "MONITOREO QUIEBRES"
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
            Left            =   720
            TabIndex        =   85
            Top             =   360
            Width           =   1335
         End
      End
      Begin VB.CommandButton Command2 
         BackColor       =   &H80000000&
         Caption         =   "PRODUCTO"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1365
         Left            =   8280
         Picture         =   "FrmFotoProd.frx":1508
         Style           =   1  'Graphical
         TabIndex        =   77
         Top             =   240
         Width           =   1095
      End
      Begin VB.CommandButton Command1 
         BackColor       =   &H80000000&
         Caption         =   "SALIR"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1365
         Left            =   8280
         Picture         =   "FrmFotoProd.frx":1ECF
         Style           =   1  'Graphical
         TabIndex        =   76
         Top             =   1800
         Width           =   1095
      End
      Begin VB.CommandButton CmdPD 
         BackColor       =   &H80000000&
         Caption         =   "% Desc."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   975
         Left            =   7200
         Style           =   1  'Graphical
         TabIndex        =   60
         Top             =   300
         Width           =   855
      End
      Begin VB.CommandButton DB 
         Caption         =   "DB"
         Height          =   255
         Left            =   5280
         TabIndex        =   59
         Top             =   3000
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdCS 
         BackColor       =   &H80000000&
         Caption         =   "Cuota Sedes"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   57
         Top             =   2280
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdAutogenManual 
         BackColor       =   &H80000000&
         Caption         =   "AutoGen Manual"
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
         HelpContextID   =   435
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   55
         Top             =   1800
         Visible         =   0   'False
         Width           =   1335
      End
      Begin VB.CommandButton CmdControlProm 
         BackColor       =   &H80000000&
         Caption         =   "Control Prom"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   6720
         Style           =   1  'Graphical
         TabIndex        =   50
         Top             =   840
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.ListBox LisCAT 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1635
         ItemData        =   "FrmFotoProd.frx":2A2B
         Left            =   120
         List            =   "FrmFotoProd.frx":2A3B
         Style           =   1  'Checkbox
         TabIndex        =   46
         Top             =   360
         Width           =   735
      End
      Begin VB.Frame Frame3 
         BackColor       =   &H80000000&
         Caption         =   "Semaforo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   3090
         Left            =   5040
         TabIndex        =   30
         Top             =   3360
         Visible         =   0   'False
         Width           =   2160
         Begin VB.CommandButton CmdParetoNeg 
            BackColor       =   &H80000000&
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
            Left            =   240
            Style           =   1  'Graphical
            TabIndex        =   72
            Top             =   1935
            Width           =   1575
         End
         Begin VB.CommandButton CmdPareto 
            BackColor       =   &H80000000&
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
            Left            =   240
            Style           =   1  'Graphical
            TabIndex        =   71
            Top             =   2400
            Width           =   1575
         End
         Begin VB.CommandButton CmdAnal_AR 
            BackColor       =   &H80000000&
            Caption         =   "AR"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   400
            Left            =   240
            Style           =   1  'Graphical
            TabIndex        =   70
            Top             =   1440
            Width           =   1575
         End
         Begin VB.ComboBox CSede 
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   165
            Style           =   2  'Dropdown List
            TabIndex        =   35
            Top             =   225
            Width           =   1740
         End
         Begin VB.CommandButton CmdSe 
            BackColor       =   &H80000000&
            Caption         =   "Az"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   3
            Left            =   1080
            Style           =   1  'Graphical
            TabIndex        =   34
            Top             =   960
            Width           =   735
         End
         Begin VB.CommandButton CmdSe 
            BackColor       =   &H80000000&
            Caption         =   "V"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   2
            Left            =   1080
            Style           =   1  'Graphical
            TabIndex        =   33
            Top             =   615
            Width           =   735
         End
         Begin VB.CommandButton CmdSe 
            BackColor       =   &H80000000&
            Caption         =   "A"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   1
            Left            =   240
            Style           =   1  'Graphical
            TabIndex        =   32
            Top             =   975
            Width           =   735
         End
         Begin VB.CommandButton CmdSe 
            BackColor       =   &H80000000&
            Caption         =   "R"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Index           =   0
            Left            =   240
            Style           =   1  'Graphical
            TabIndex        =   31
            Top             =   615
            Width           =   735
         End
      End
      Begin VB.CommandButton CmdFAcRes 
         BackColor       =   &H80000000&
         Caption         =   "Fac.Res/Abiert."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   960
         Style           =   1  'Graphical
         TabIndex        =   29
         Top             =   2760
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
         Left            =   4800
         TabIndex        =   27
         Top             =   2880
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton CmdSV 
         BackColor       =   &H80000000&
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
         Height          =   435
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   26
         Top             =   780
         Width           =   1335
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
         Left            =   5280
         TabIndex        =   14
         Top             =   2880
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.CommandButton CmdSobreProy 
         BackColor       =   &H80000000&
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
         Height          =   435
         Left            =   960
         Style           =   1  'Graphical
         TabIndex        =   13
         Top             =   1800
         Width           =   1335
      End
      Begin VB.CommandButton CmdCrit 
         BackColor       =   &H80000000&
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
         Height          =   435
         Left            =   5280
         Style           =   1  'Graphical
         TabIndex        =   12
         Top             =   1320
         Width           =   1335
      End
      Begin VB.CommandButton CmdTransfP 
         BackColor       =   &H80000000&
         Caption         =   "Transf Pen"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   960
         Style           =   1  'Graphical
         TabIndex        =   10
         Top             =   2280
         Width           =   1335
      End
      Begin VB.CommandButton CmdOCA 
         BackColor       =   &H80000000&
         Caption         =   "O/C Abiert"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   960
         Style           =   1  'Graphical
         TabIndex        =   9
         Top             =   840
         Width           =   1335
      End
      Begin VB.CommandButton CmdAltaRot 
         BackColor       =   &H80000000&
         Caption         =   "Alta Rot"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   960
         Style           =   1  'Graphical
         TabIndex        =   8
         Top             =   1305
         Width           =   1335
      End
      Begin VB.CommandButton CmdProyN 
         BackColor       =   &H80000000&
         Caption         =   "ProyS-Rojo"
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   960
         Style           =   1  'Graphical
         TabIndex        =   7
         Top             =   345
         Width           =   1335
      End
      Begin VB.CheckBox CheExcel 
         BackColor       =   &H80000000&
         Caption         =   "Carga en Excel"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   675
         Left            =   120
         TabIndex        =   42
         Top             =   2040
         Width           =   855
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         BackColor       =   &H00000000&
         Caption         =   "fotoProducto  - Gestión e Indicadores de Inventarios y Almacenes por Productos - Versión 2018 - TI"
         BeginProperty Font 
            Name            =   "MS Serif"
            Size            =   6.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   195
         Left            =   240
         TabIndex        =   82
         Top             =   3240
         Width           =   7815
      End
   End
   Begin VB.TextBox TAvance 
      BackColor       =   &H0080FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000040&
      Height          =   420
      Left            =   120
      Locked          =   -1  'True
      TabIndex        =   54
      Text            =   "-"
      Top             =   9840
      Visible         =   0   'False
      Width           =   1455
   End
   Begin ACTIVESKINLibCtl.SkinLabel lmsg 
      Height          =   255
      Left            =   8280
      OleObjectBlob   =   "FrmFotoProd.frx":2A4F
      TabIndex        =   36
      Top             =   6240
      Visible         =   0   'False
      Width           =   4095
   End
   Begin VB.Frame FramCabe 
      BackColor       =   &H000080FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1095
      Left            =   3600
      TabIndex        =   1
      Top             =   0
      Visible         =   0   'False
      Width           =   11895
      Begin VB.CommandButton CmdActualizar 
         BackColor       =   &H80000000&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   705
         Left            =   10800
         Picture         =   "FrmFotoProd.frx":2AFD
         Style           =   1  'Graphical
         TabIndex        =   2
         Top             =   240
         Width           =   735
      End
      Begin VB.CommandButton CmdF 
         Caption         =   "F F"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   11040
         TabIndex        =   53
         Top             =   240
         Visible         =   0   'False
         Width           =   495
      End
      Begin VB.CommandButton CmdFCli 
         Caption         =   "F C"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   465
         Left            =   11040
         TabIndex        =   51
         Top             =   200
         Visible         =   0   'False
         Width           =   495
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
         Height          =   405
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label LblProducto 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   "..."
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
         Height          =   615
         Left            =   1800
         TabIndex        =   64
         Top             =   240
         Width           =   8415
      End
      Begin VB.Label Label1 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         BackStyle       =   0  'Transparent
         Caption         =   "Codigo"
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
         Left            =   240
         TabIndex        =   63
         Top             =   120
         Width           =   855
      End
   End
   Begin VB.Frame Fralista 
      BackColor       =   &H000080FF&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   975
      Left            =   3600
      TabIndex        =   15
      Top             =   1080
      Visible         =   0   'False
      Width           =   11895
      Begin VB.ComboBox CmbLista 
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   9
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   345
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   16
         Top             =   360
         Width           =   9135
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel10 
         Height          =   255
         Left            =   5520
         OleObjectBlob   =   "FrmFotoProd.frx":313D
         TabIndex        =   28
         Top             =   120
         Width           =   3855
      End
      Begin ACTIVESKINLibCtl.SkinLabel LblDescrip 
         Height          =   255
         Left            =   240
         OleObjectBlob   =   "FrmFotoProd.frx":31E3
         TabIndex        =   18
         Top             =   120
         Width           =   5175
      End
      Begin VB.CommandButton CmdCB 
         Caption         =   "Cerrar Lista"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   495
         Left            =   9480
         TabIndex        =   17
         Top             =   240
         Width           =   1575
      End
   End
   Begin MSComctlLib.ProgressBar pbh 
      Height          =   150
      Left            =   16440
      TabIndex        =   58
      Top             =   6240
      Visible         =   0   'False
      Width           =   2775
      _ExtentX        =   4895
      _ExtentY        =   265
      _Version        =   393216
      Appearance      =   0
   End
   Begin MSFlexGridLib.MSFlexGrid GridD1 
      Height          =   6615
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   20055
      _ExtentX        =   35375
      _ExtentY        =   11668
      _Version        =   393216
      Rows            =   3
      Cols            =   3
      FixedCols       =   0
      BackColorFixed  =   4210688
      ForeColorFixed  =   16777215
      BackColorBkg    =   16777215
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
      Left            =   18360
      Picture         =   "FrmFotoProd.frx":3247
      Style           =   1  'Graphical
      TabIndex        =   5
      Top             =   8280
      Width           =   585
   End
   Begin VB.CommandButton CmdPromo 
      Caption         =   "Promociones"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   825
      Left            =   17280
      Picture         =   "FrmFotoProd.frx":3391
      Style           =   1  'Graphical
      TabIndex        =   56
      Top             =   6120
      Visible         =   0   'False
      Width           =   1305
   End
   Begin MSComctlLib.ProgressBar pb 
      Height          =   255
      Left            =   2640
      TabIndex        =   11
      Top             =   3720
      Visible         =   0   'False
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   450
      _Version        =   393216
      Appearance      =   0
      Scrolling       =   1
   End
   Begin VB.Frame Fravta 
      BackColor       =   &H80000000&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   3675
      Left            =   0
      TabIndex        =   43
      Top             =   6600
      Width           =   1695
      Begin VB.CheckBox CheTodaSede 
         BackColor       =   &H80000000&
         Caption         =   "Toda Tienda"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00800000&
         Height          =   315
         Left            =   120
         TabIndex        =   96
         Top             =   2640
         Width           =   1575
      End
      Begin VB.CheckBox CheInd 
         BackColor       =   &H80000000&
         Caption         =   "Muestra Indic  % Disp."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   120
         TabIndex        =   62
         Top             =   2040
         Width           =   1575
      End
      Begin VB.CheckBox ChkCQ 
         BackColor       =   &H80000000&
         Caption         =   "Solo Queb."
         Height          =   195
         Left            =   120
         TabIndex        =   61
         Top             =   1440
         Width           =   1335
      End
      Begin VB.ComboBox cdias 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   315
         ItemData        =   "FrmFotoProd.frx":37D3
         Left            =   840
         List            =   "FrmFotoProd.frx":37E6
         TabIndex        =   45
         Text            =   "90"
         Top             =   1005
         Width           =   735
      End
      Begin VB.CommandButton CmdMostrar 
         BackColor       =   &H80000000&
         Caption         =   "Mostrar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         Style           =   1  'Graphical
         TabIndex        =   44
         Top             =   1680
         Width           =   1455
      End
      Begin VB.Image Image1 
         Height          =   405
         Left            =   1200
         Picture         =   "FrmFotoProd.frx":3801
         Stretch         =   -1  'True
         Top             =   120
         Width           =   495
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Hace:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   69
         Top             =   1080
         Width           =   435
      End
      Begin VB.Label LblNroA 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   840
         TabIndex        =   68
         Top             =   720
         Width           =   690
      End
      Begin VB.Label Label3 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Nro.Afec:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   67
         Top             =   720
         Width           =   675
      End
      Begin VB.Label lbldetalle 
         Alignment       =   2  'Center
         BackStyle       =   0  'Transparent
         BorderStyle     =   1  'Fixed Single
         Caption         =   "..."
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   150
         TabIndex        =   66
         Top             =   360
         Width           =   1410
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         BackStyle       =   0  'Transparent
         Caption         =   "Informacion:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   120
         TabIndex        =   65
         Top             =   120
         Width           =   870
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Valorización Actual "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   15120
      TabIndex        =   19
      Top             =   9720
      Visible         =   0   'False
      Width           =   5775
      Begin ACTIVESKINLibCtl.SkinLabel LCant 
         Height          =   255
         Left            =   1200
         OleObjectBlob   =   "FrmFotoProd.frx":43C1
         TabIndex        =   23
         Top             =   240
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel4 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "FrmFotoProd.frx":4427
         TabIndex        =   21
         Top             =   480
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel3 
         Height          =   255
         Left            =   120
         OleObjectBlob   =   "FrmFotoProd.frx":449D
         TabIndex        =   20
         Top             =   240
         Width           =   1095
      End
      Begin ACTIVESKINLibCtl.SkinLabel LTN 
         Height          =   255
         Left            =   1200
         OleObjectBlob   =   "FrmFotoProd.frx":4515
         TabIndex        =   24
         Top             =   480
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel LValor 
         Height          =   255
         Left            =   2400
         OleObjectBlob   =   "FrmFotoProd.frx":457B
         TabIndex        =   25
         Top             =   480
         Width           =   1455
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel5 
         Height          =   255
         Left            =   2520
         OleObjectBlob   =   "FrmFotoProd.frx":45E1
         TabIndex        =   22
         Top             =   240
         Width           =   1215
      End
   End
   Begin VB.Frame Frame4 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   15360
      TabIndex        =   37
      Top             =   9600
      Visible         =   0   'False
      Width           =   5775
      Begin VB.CommandButton CmdCuadreCos 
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
         Left            =   4080
         Picture         =   "FrmFotoProd.frx":4661
         Style           =   1  'Graphical
         TabIndex        =   52
         Top             =   360
         Width           =   585
      End
      Begin VB.CheckBox CheResumen 
         Caption         =   "R"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   3600
         TabIndex        =   49
         Top             =   720
         Width           =   495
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
         Height          =   345
         Left            =   2880
         Picture         =   "FrmFotoProd.frx":4AA3
         Style           =   1  'Graphical
         TabIndex        =   48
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
         Height          =   345
         Left            =   1080
         Picture         =   "FrmFotoProd.frx":4EE5
         Style           =   1  'Graphical
         TabIndex        =   41
         Top             =   600
         Width           =   585
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel11 
         Height          =   375
         Left            =   120
         OleObjectBlob   =   "FrmFotoProd.frx":5327
         TabIndex        =   39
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
         Height          =   345
         Left            =   120
         Picture         =   "FrmFotoProd.frx":53A7
         Style           =   1  'Graphical
         TabIndex        =   38
         Top             =   600
         Width           =   585
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel12 
         Height          =   375
         Left            =   1080
         OleObjectBlob   =   "FrmFotoProd.frx":57E9
         TabIndex        =   40
         Top             =   120
         Width           =   855
      End
      Begin ACTIVESKINLibCtl.SkinLabel SkinLabel14 
         Height          =   375
         Left            =   2640
         OleObjectBlob   =   "FrmFotoProd.frx":586D
         TabIndex        =   47
         Top             =   120
         Width           =   1095
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   19320
      OleObjectBlob   =   "FrmFotoProd.frx":58F5
      Top             =   -120
   End
   Begin VB.Label Label5 
      BackColor       =   &H000000FF&
      Height          =   2295
      Index           =   2
      Left            =   20040
      TabIndex        =   75
      Top             =   2280
      Width           =   135
   End
   Begin VB.Label Label5 
      BackColor       =   &H00000000&
      Height          =   6015
      Index           =   1
      Left            =   20040
      TabIndex        =   74
      Top             =   4200
      Width           =   135
   End
   Begin VB.Label Label5 
      BackColor       =   &H000080FF&
      Height          =   2295
      Index           =   0
      Left            =   20040
      TabIndex        =   73
      Top             =   0
      Width           =   135
   End
End
Attribute VB_Name = "FrmFotoProd"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim MUESTRA_SEDE(100) As String * 2
Dim WESTADO_VENTANA As String * 1
Dim LK_CODCIA As String
Dim loc_lisCat As String
Dim Loc_Filtro_Lin As String
Dim WDirecto As String
Dim wDirectoCOL As Integer
Dim Wre_filtro As String

Dim lValDev As Long

Private Sub CheCompe_Click()
    If CheCompe.Value = 1 Then
        lbldetalle.Caption = "Registro Precio Compentencia"
        MstPrecioCompe Trim(t_codigo.Text), Trim(GridD1.TextMatrix(0, GridD1.Col)), 90
        Fravta.Caption = Trim(GridD1.TextMatrix(1, GridD1.Col))
    Else
        If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
           lbldetalle.Caption = "Registro Historial Ventas"
           MstDetalleVta t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col)), 90
           'GridHisto.Height = 5295
       'GridHisto.Top = 1800
       Fravta.Caption = Trim(GridD1.TextMatrix(1, GridD1.Col))
       cdias.Text = 90
       End If
    End If

End Sub

Private Sub ChkCQ_Click()
'MsgBox ""
If CheInd.Value = 1 And CheResumen.Value = 1 And ChkCQ.Value = 1 Then bloqueo9
End Sub

Private Sub CmbLista_Click()

t_codigo.Text = Trim(Right(CmbLista.Text, 16))
t_codigo_KeyPress 13
CmdActualizar_Click
End Sub

Private Sub CmdActualizar_Click()
WDirecto = ""
GridD1.Tag = "X"
MostrarFiltroFP
GridD1.Tag = ""
End Sub

Private Sub CmdAltaRot_Click()
If CheExcel.Value = 1 Then
  ListaExcel "3"
Exit Sub
End If
Dim wvalos  As String
Screen.MousePointer = 13
DoEvents
t_codigo_KeyPress 27
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
wvalos = InputBox("CATEGORIA : ", "Tipo:", "AR")
If wvalos = "" Then
   WACATE = " "
Else
   WACATE = "  ""U_Frecuencia"" = '" & wvalos & "' "
End If

If wvalos = "" Then
pub_cadena = "SELECT distinct ""U_CodigoArticulo"", IFNULL(TO_VARCHAR(""U_Descripcion""),'') AS ""U_Descripcion"" FROM B1H_CSPS.""@SYP_TABCOMPRAS"" " & WACATE & ""
Else
pub_cadena = "SELECT distinct ""U_CodigoArticulo"", IFNULL(TO_VARCHAR(""U_Descripcion""),'') AS ""U_Descripcion"" FROM B1H_CSPS.""@SYP_TABCOMPRAS"" where " & WACATE & " "
End If

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!U_Descripcion)
    CADEARTI = Trim(X!U_CodigoArticulo)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdAltaRot.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub

Private Sub CmdAnal_AR_Click()
Dim wvalosAlm As String
Dim wvalosFec  As Date

Dim WfechaIPerIni As Date
Dim WfechaFPerIni As Date

Dim WfechaIPerAnt As Date
Dim WfechaFPerAnt As Date
Dim xl  As Object
Dim f As Integer
Dim Nomsede As String

wvalos = InputBox("Codigo de Almacen :", "Codigo:", "01")
If wvalos = "" Then Exit Sub
wvalosAlm = wvalos

wvalos = InputBox("Fecha de Consulta:", "Fecha:", Format(Now, "dd/mm/yyyy"))
If wvalos = "" Then Exit Sub
If IsDate(wvalos) Then
Else
  MsgBox "Fecha Errada, intente de nuevo"
  Exit Sub
End If
wvalosFec = wvalos

WfechaIPerIni = wvalosFec
WfechaFPerIni = wvalosFec - 30

wvalosFec = Format(wvalosFec, "dd/mm") & "/" & Format(wvalosFec, "yyyy")
WfechaIPerAnt = DateAdd("yyyy", -1, wvalosFec)
WfechaFPerAnt = DateAdd("d", -30, WfechaIPerAnt)
'WfechaFPerAnt

If xl Is Nothing Then
   Set xl = CreateObject("Excel.Application")
End If
DoEvents


xl.Workbooks.Open PUB_RUTAFP & "FotoProducto\vtaarti.xls"

Nomsede = ""
pub_cadena = "SELECT * FROM ABRA_SEDES WHERE ""Code""='" & wvalosAlm & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then Nomsede = Nulo_Valors(X!sede)

pub_cadena = "SELECT IFNULL(t1.codcia,0)codcia,IFNULL(t1.itemcode,'')itemcode,IFNULL(t1.""U_Descripcion"",'')U_Descripcion,IFNULL(t1.venta_cant,0)venta_cant,IFNULL(t1.countdias,0)countdias,IFNULL(t2.venta_cant,0) venta_cant_Per_Ant,IFNULL(t2.countdias,0) countdias_perant,IFNULL(t2.PRECIOVTA,0) PRECIOVTA_PER_ANT,IFNULL(t2.COSTOVTA,0) COSTOVTA_PER_ANT,IFNULL(t1.StockPro,0)StockPro " & _
    " From (SELECT  LEFT(U_SYP_SEDE,2) as Codcia, LogOperaciones_3a.""ItemCode"", ""@SYP_TABCOMPRAS"".""U_Descripcion"" , " & _
    " SUM(""Quantity"") As VENTA_CANT , count(distinct ""DocDate"") as CountDias, " & _
    " SUM(LogOperaciones_3a.""LineTotal"") As PRECIOVTA , SUM(""StockPrice"" * ""Quantity"") As COSTOVTA, " & _
    " max(ABRA_STOCK_ARTI.Stock) as StockPro FROM B1H_CSPS.LogOperaciones_3a , B1H_CSPS.ABRA_STOCK_ARTI,B1H_CSPS.""@SYP_TABCOMPRAS"" " & _
    " WHERE  LEFT(U_SYP_SEDE,2) in ('" & wvalosAlm & "') AND  ""DocDate"" >= to_date('" & Format(WfechaFPerIni, "dd/mm/yyyy") & "', 'dd/MM/yyyy')  AND ""DocDate"" <= to_date('" & Format(WfechaIPerIni, "dd/mm/yyyy") & "', 'dd/MM/yyyy') " & _
    " AND U_SYP_MDTD <>'07' and  (LEFT(LogOperaciones_3a.U_SYP_SEDE,2) = ABRA_STOCK_ARTI.sede ) " & _
    " and (LogOperaciones_3a.ItemCode = ABRA_STOCK_ARTI.""ItemCode"") AND (LogOperaciones_3a.""ItemCode""= ""@SYP_TABCOMPRAS"".""U_CodigoArticulo"") AND (LogOperaciones_3a.Sede=""@SYP_TABCOMPRAS"".""U_topg"") AND ""@SYP_TABCOMPRAS"".""U_Frecuencia"" = 'AR' AND ABRA_STOCK_ARTI.U_SYP_TALM NOT IN( 'DF','CO') " & _
    " group by LEFT(U_SYP_SEDE,2), LogOperaciones_3a.""ItemCode"",""@SYP_TABCOMPRAS"".""U_Descripcion"") t1 " & _
    " FULL Join " & _
    " (SELECT  LEFT(U_SYP_SEDE,2) as Codcia, LogOperaciones_3a.""ItemCode"",""@SYP_TABCOMPRAS"".""U_Descripcion"", " & _
    " SUM(""Quantity"") As VENTA_CANT , count(distinct ""DocDate"") as CountDias, " & _
    " SUM(LogOperaciones_3a.""LineTotal"") As PRECIOVTA , SUM(""StockPrice"" *""Quantity"") As COSTOVTA, " & _
    " max(ABRA_STOCK_ARTI.Stock) as StockPro FROM B1H_CSPS.LogOperaciones_3a , B1H_CSPS.ABRA_STOCK_ARTI, B1H_CSPS.""@SYP_TABCOMPRAS"" " & _
    " WHERE  LEFT(U_SYP_SEDE,2) in ('" & wvalosAlm & "')     AND  ""DocDate"" >= to_date('" & Format(WfechaFPerAnt, "dd/mm/yyyy") & "', 'dd/MM/yyyy') AND ""DocDate"" <= to_date('" & Format(WfechaIPerAnt, "dd/mm/yyyy") & "', 'dd/MM/yyyy') " & _
    " AND U_SYP_MDTD <>'07' and  (LEFT(LogOperaciones_3a.U_SYP_SEDE,2) = ABRA_STOCK_ARTI.sede ) " & _
    " and (LogOperaciones_3a.ItemCode = ABRA_STOCK_ARTI.ItemCode) AND (LogOperaciones_3a.ItemCode= ""@SYP_TABCOMPRAS"".U_CodigoArticulo) AND (LogOperaciones_3a.Sede=""@SYP_TABCOMPRAS"".U_topg) AND ""@SYP_TABCOMPRAS"".U_Frecuencia='AR' AND ABRA_STOCK_ARTI.U_SYP_TALM NOT IN( 'DF','CO') " & _
    " group by LEFT(U_SYP_SEDE,2), LogOperaciones_3a.""ItemCode"",""@SYP_TABCOMPRAS"".""U_Descripcion"") t2 ON t1.codcia=t2.codcia AND t1.""ItemCode""=t2.""ItemCode"" "

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

f = 5

xl.Cells(2, 1) = Nomsede
xl.Cells(3, 3) = "Del " & WfechaFPerIni & "  Al  " & WfechaIPerIni
xl.Cells(3, 5) = "Del " & WfechaFPerAnt & "  Al  " & WfechaIPerAnt

If Not X.EOF Then
    pb.Min = 0
    pb.Max = X.RowCount
    pb.Value = 0
    pb.Visible = True
End If


Do Until X.EOF
    DoEvents
    pb.Value = pb.Value + 1
    xl.Cells(f, 1) = X!Itemcode
    xl.Cells(f, 2) = X!U_Descripcion
    xl.Cells(f, 3) = Format(X!venta_cant, "0.00")
    xl.Cells(f, 4) = X!countdias
    xl.Cells(f, 5) = Format(X!venta_cant_Per_Ant, "0.00")
    xl.Cells(f, 6) = X!countdias_perant
    xl.Cells(f, 7) = Nulo_Valor0(X!StockPro)
    If Nulo_Valor0(X!StockPro) <> 0 Then
        xl.Cells(f, 8) = Format(Nulo_Valor0(X!StockPro) / (Val(X!venta_cant) / 4), "0.00")
    Else
        xl.Cells(f, 8) = 0
    End If
    
    X.MoveNext
    f = f + 1
Loop
     
xl.Application.Visible = True
Set xl = Nothing
Screen.MousePointer = 0
pb.Visible = False
     
End Sub

Private Sub CmdAutogenManual_Click()
Dim wvalos As String
''EXEC
wvalos = InputBox("Fecha: ", "Ingresar Fecha para el proceso", Format(Now, "dd/mm/yyyy"))
If wvalos = "" Then Exit Sub
If Not IsDate(wvalos) Then Exit Sub

Screen.MousePointer = 11
pub_cadena = "call B1H_CSPS.sp_Abra_Ventas_TN_Reports (TO_DATE('" & wvalos & "','dd/MM/yyyy'))"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
Screen.MousePointer = 0
  MsgBox "Proceso Termnado OK"
Else
Screen.MousePointer = 0
MsgBox "Error , Informar."
End If

End Sub

Private Sub CmdCB_Click()
Fralista.Visible = False
End Sub

Private Sub cmdCerrar_Click()
End
End Sub

Private Sub CmdCierreQ_Click()
TimerQ.Enabled = False
FraQuiebre.Visible = False
End Sub

Private Sub CmdCompe_Click()

End Sub

Private Sub CmdControlProm_Click()
Dim wfini  As Date
Dim wffin As Date
Dim wfecdia As Date
If Trim(t_codigo.Text) = "" Then
  MsgBox "Ingrese Codigo", 48, ""
  Exit Sub
End If
'On Error GoTo sale
Dim xl As Object

If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
DoEvents
Dim rutaexe As String
rutaexe = "\\192.168.1.6\SAP - Aplica\FotoProducto\Control.xls"
xl.Workbooks.Open rutaexe ' PUB_RUTAFP & "FotoProducto\Control.xlsx"
xl.Cells(1, 3) = PUB_EMPRESAFP & Now
xl.Cells(2, 3) = Trim(t_codigo.Text) & " " & LblProducto.Caption
xl.Cells(3, 3) = LK_CODCIA & " " & Trim(GridD1.TextMatrix(1, GridD1.Col))


pub_cadena = "SELECT TOP 1 * FROM ortt ORDER BY RateDate desc"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  LK_FECHA_DIA = Date
Else
  LK_FECHA_DIA = X!ratedate '- 1
End If


wffin = DateAdd("d", -30, LK_FECHA_DIA)
wfini = DateAdd("d", -90, wffin)
fila = 21
pb.Min = 1
pb.Max = 30
pb.Value = 1
pb.Visible = True
DoEvents
For i = 1 To 30
fila = fila + 1
pb.Value = i
pub_cadena = " SELECT  LEFT(U_SYP_SEDE,2) as Codcia, LogOperaciones_3a.""ItemCode"" , " & _
"SUM(""Quantity"") As VENTA_CANT    FROM B1H_CSPS.LogOperaciones_3a   WHERE " & _
      " U_SYP_MDTD <>'07'   AND   ""DocDate"" >= to_date('" & Format(wfini, "dd/mm/yyyy") & "', 'dd/MM/yyyy') AND ""DocDate"" <= to_date('" & Format(wffin, "dd/mm/yyyy") & "', 'dd/MM/yyyy')  and " & _
 " LogOperaciones_3a.""ItemCode"" = '" & Trim(t_codigo.Text) & "' and LEFT(U_SYP_SEDE,2)  = '" & LK_CODCIA & "'   group by LEFT(U_SYP_SEDE,2), LogOperaciones_3a.""ItemCode"" "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
xl.Cells(fila, 1) = i
xl.Cells(fila, 2) = wffin
xl.Cells(fila, 3) = Format(Nulo_Valor0(X!venta_cant) / 3, "0")
'MsgBox wFini & " - " & wFfin
wffin = DateAdd("d", 1, wffin)
wfini = DateAdd("d", -90, wffin)

Next i
pb.Visible = False
xl.DisplayAlerts = False
xl.Worksheets(1).Protect ""
xl.Application.Visible = True
Set xl = Nothing
sale:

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
 pub_cadena = "select distinct st.sede, st.""ItemCode"", oitm.""ItemName"" from B1H_CSPS.Abra_Stock_Tipo_Almacen " & _
    "as st, B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm where oitm.""ItemCode"" = st.""ItemCode"" " & _
     "and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' " & _
     "and stprom.""U_Promedio"" <> 0 and case when (to_decimal(stprom.""U_Promedio"", 18, 2) / 4) > 0 " & _
     " then st.Stock / (to_decimal(stprom.""U_Promedio"", 18, 2) / 4) else 0 end <= " & PUB_IND_QUIEBRE & " and stprom.""U_Frecuencia"" =  'AR' "
Else
pub_cadena = "select distinct st.sede, st.""ItemCode"", oitm.""ItemName"" from B1H_CSPS.Abra_Stock_Tipo_Almacen " & _
    "as st, B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm where oitm.""ItemCode"" = st.""ItemCode"" " & _
     "and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' " & _
     "and stprom.""U_Promedio"" <> 0 and case when (to_decimal(stprom.""U_Promedio"", 18, 2) / 4) > 0 " & _
     " then (st.Stock / (to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) else 0 end <= " & PUB_IND_QUIEBRE & " and stprom.""U_Frecuencia"" =  'AR' AND ""U_topg"" = '" & Loc_codcia_asoc & "'"
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
   If wflog = 1 Then
    pub_cadena = "select ""ItemCode""  from B1H_CSPS.vwu_Abra_OC_Pendientes where ""ItemCode"" = '" & X!Itemcode & "' and sede = '" & X!sede & "'"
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


Private Sub cmdCRM_Click()
Load FrmFotoCliente
FrmFotoCliente.Show
End Sub

Private Sub CmdCS_Click()
Load FrmAddP
FrmAddP.Show 1
End Sub

Private Sub CmdCuadreCos_Click()
  
  
'Load FrmControlCosto
'FrmControlCosto.Show
End Sub
Private Sub CmdDB_Click()
If Loc_TipoAcceso = 1 Then

ElseIf Loc_TipoAcceso = 2 Then

ElseIf Loc_TipoAcceso = 3 Then

ElseIf Loc_TipoAcceso = 4 Then

Else
  MsgBox "Verificar Acceso, Ingrese su Codigo de Autorizacion.", vbInformation, "Codigo"
  tcoda.SetFocus
  Exit Sub
End If



'If Loc_TipoAcceso <> 1 Then
'   MsgBox "Verificar Acceso, Solo Usuarios Logisticos.", vbInformation, "Codigo"
'   Exit Sub
'End If

Load Frmdoubleblack
Frmdoubleblack.Show

End Sub

Private Sub CmdF_Click()
Load FrmFinazas
FrmFinazas.Show 1
End Sub

Private Sub CmdFCli_Click()
Load FrmFotoCliente
FrmFotoCliente.Show 1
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
'pub_cadena = " Select distinct b.""ItemCode"", b.""Dscription"" from B1H_CSPS.OINV a INNER JOIN B1H_CSPS.INV1 b ON a.""DocEntry"" = b.""DocEntry"" where a.U_SYP_STATUS = 'V' and a.""FolioNum"" is not null and a.""FolioPref"" is not null AND a.""Indicator"" in ('01','03','12') " & _
 "and a.""DocDate"" between ADD_DAYS(CURRENT_DATE, -90) AND CURRENT_DATE and a.""isIns"" = 'Y' and a.""InvntSttus"" = 'O' AND b.""OpenQty"" <> 0 " & Wre_filtro
pub_cadena = " Select distinct b.""ItemCode"", b.""Dscription"" from B1H_CSPS.OINV a INNER JOIN B1H_CSPS.INV1 b ON a.""DocEntry"" = b.""DocEntry"" where a.U_SYP_STATUS = 'V' and IFNULL(a.U_SYP_MDSD, '') <> '' and IFNULL(a.U_SYP_MDCD, '') <> '' AND a.U_SYP_MDTD in ('01','03','12') " & _
 "and a.""DocDate"" between ADD_DAYS(CURRENT_DATE, -90) AND CURRENT_DATE and a.""isIns"" = 'Y' and a.""InvntSttus"" = 'O' AND b.""OpenQty"" <> 0 " & Wre_filtro
Else
'pub_cadena = " Select distinct b.""ItemCode"", b.""Dscription"" from B1H_CSPS.OINV a INNER JOIN B1H_CSPS.INV1 b ON a.""DocEntry"" = b.""DocEntry"" where a.U_SYP_STATUS = 'V' and a.""FolioNum"" is not null and a.""FolioPref"" is not null AND a.""Indicator"" in ('01','03','12') " & _
 "and a.""DocDate"" between ADD_DAYS(CURRENT_DATE, -90) AND CURRENT_DATE and a.""isIns"" = 'Y' and a.""InvntSttus"" = 'O' AND b.""OpenQty"" <> 0 and LEFT(a.U_SYP_SEDE,2)  = '" & Loc_codcia_asoc & "'"
pub_cadena = " Select distinct b.""ItemCode"", b.""Dscription"" from B1H_CSPS.OINV a INNER JOIN B1H_CSPS.INV1 b ON a.""DocEntry"" = b.""DocEntry"" where a.U_SYP_STATUS = 'V' and IFNULL(a.U_SYP_MDSD, '') <> '' and IFNULL(a.U_SYP_MDCD, '') <> '' AND a.U_SYP_MDTD in ('01','03','12') " & _
 "and a.""DocDate"" between ADD_DAYS(CURRENT_DATE, -90) AND CURRENT_DATE and a.""isIns"" = 'Y' and a.""InvntSttus"" = 'O' AND b.""OpenQty"" <> 0 and LEFT(a.U_SYP_SEDE,2)  = '" & Loc_codcia_asoc & "'"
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
xl.Workbooks.Open PUB_RUTAFP & "FotoProducto\DispStock.xlsx"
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
xl.Cells(1, 1) = PUB_EMPRESAFP & Now
If CheResumen.Value = 1 Then
xl.Cells(2, 1) = "TODOS LAS SEDES - CATEG: " & loc_lisCat
Else
xl.Cells(2, 1) = UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
End If
If CheResumen.Value = 1 Then
pub_cadena = "select  rtrim(clas.""Name"") + ' (' + SUBSTRING(oslp.""SlpName"",13,8) + ')'  as LineaResp, clas.""Name"", " & _
"sum(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4))) <= " & PUB_IND_QUIEBRE & " THEN 1 else 0 end) AS Acu_Quiebre , " & _
"sum(CASE WHEN  ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4))) > " & PUB_IND_QUIEBRE & "  THEN 1 else 0 end) AS Acu_Resto , " & _
" sum(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4))) >=  8 THEN st.StockNeto else 0 end) as StockLinea, " & _
" IFNULL(avg(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2)  /4))) >= 8 THEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4)))  else NULL end),0) as ProSemVtaLinea , IFNULL(avg(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4))) >= 8 THEN (to_decimal(st.""AvgPrice"" 18, 2)) else NULL end),0) as CostoPromLinea " & _
"from B1H_CSPS.""Abra_Stock_Tipo_Almacen"" as st , B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm, B1H_CSPS.""@SYP_SUBDIVI"" clas , B1H_CSPS.oslp , ABRA_SEDES where otie (OTIE.""Code"" = st.Sede) and " & _
"    (clas.code = oitm.U_SYP_SUBDIVI )  and     oitm.""ItemCode"" = st.""ItemCode"" and st.ItemCode = stprom.U_CodigoArticulo     and (to_varchar(oslp.U_SYP_VCOD) = to_varchar(st.""U_Casilla"")) " & _
"     and st.Sede = stprom.""U_topg"" and    st.U_SYP_TALM = 'LO'  and st.""U_Columna"" " & loc_lisCat & "    and stprom.""U_Promedio"" <> 0 and  st.Sede  IN ('06','04','03','05','07','08','10','99','90','02','01') AND        Case when((to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) > 0 then (st.StockNeto /(to_decimal(stprom.""U_Promedio"") / 4, 18, 2)) else 0  end " & _
" >=0  group by oslp.""SlpName"", clas.""Name"" order by oslp.""SlpName"", clas.""Name"" "

Else
pub_cadena = "select  rtrim(clas.""Name"") + ' (' + SUBSTRING(oslp.""SlpName"",13,8) + ')'  as LineaResp, OTIE.""Name"", clas.""Name"", " & _
"sum(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) /4))) <= " & PUB_IND_QUIEBRE & " THEN 1 else 0 end) AS Acu_Quiebre , " & _
"sum(CASE WHEN  ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) /4))) > " & PUB_IND_QUIEBRE & "  THEN 1 else 0 end) AS Acu_Resto , " & _
" sum(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"") / 4, 18, 2))) >= 8 THEN st.StockNeto else 0 end) as StockLinea, " & _
" IFNULL( avg(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2)  /4))) >= 8 THEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) /4)))  else NULL end),0) as ProSemVtaLinea , IFNULL(avg(CASE WHEN ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2)  /4))) >= 8 THEN (to_decimal(st.""AvgPrice"", 18, 2)) else NULL end),0) as CostoPromLinea " & _
"from B1H_CSPS.""Abra_Stock_Tipo_Almacen"" as st , B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm, B1H_CSPS.""@SYP_SUBDIVI"" clas , B1H_CSPS.oslp , ABRA_SEDES otie where (OTIE.""Code"" = st.Sede) and " & _
"    (clas.""Code"" = oitm.U_SYP_SUBDIVI )  and     oitm.""ItemCode"" = st.""ItemCode"" and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and (to_varchar(oslp.U_SYP_VCOD) = to_varchar(st.""U_Casilla"")) " & _
"     and st.Sede = stprom.""U_topg"" and    st.U_SYP_TALM = 'LO'  and st.""U_Columna"" " & loc_lisCat & "    and stprom.""U_Promedio"" <> 0 and  st.Sede  = '" & wcia & "' AND        Case when((to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) > 0 then (st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) else 0  end " & _
" >=0  group by oslp.""SlpName"", OTIE.""Name"", clas.""Name"" order by oslp.""SlpName"", OTIE.""Name"", clas.""Name"" "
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

Private Sub CmdLin_Click()
If ListaLinQ.Visible Then
   Loc_Filtro_Lin = ""
   For i = 0 To ListaLinQ.ListCount - 1
      If ListaLinQ.Selected(i) Then
        Loc_Filtro_Lin = Loc_Filtro_Lin & "*" & Format(Val(Right(ListaLinQ.List(i), 80)), "000") & "*"
      End If
   Next i
   LblLineas.Caption = Loc_Filtro_Lin
   ListaLinQ.Visible = False
Else

   ListaLinQ.Visible = True
   LblLineas.Caption = Loc_Filtro_Lin
End If

End Sub

Private Sub CmdMoni_Click()
'Load FrmMoni
'FrmMoni.Show
'Exit Sub
If Loc_TipoAcceso <> 1 Then
  MsgBox "Sin Acceso.", 48, "Acceso"
  Exit Sub
End If
TimerQ.Enabled = True
cadeQuiebre
FraQuiebre.Visible = True
End Sub
Private Sub cadeQuiebre()
GridQuiebre.Rows = 1
GridQuiebre.Cols = 17
GridQuiebre.ColWidth(0) = 0  ' fecha
GridQuiebre.TextMatrix(0, 0) = "Fecha"
GridQuiebre.ColWidth(1) = 1800  ' Personal
GridQuiebre.TextMatrix(0, 1) = "Personal"
GridQuiebre.ColWidth(2) = 1000  ' Linea
GridQuiebre.TextMatrix(0, 2) = "Linea"
GridQuiebre.ColWidth(3) = 1000  ' Tienda Nombre
GridQuiebre.TextMatrix(0, 3) = "Sede"
GridQuiebre.ColWidth(4) = 800  ' CodItem
GridQuiebre.TextMatrix(0, 4) = "Codigo"
GridQuiebre.ColWidth(5) = 2300 ' itemName
GridQuiebre.TextMatrix(0, 5) = "Producto"
GridQuiebre.ColWidth(6) = 700  ' Nro de Semanas
GridQuiebre.TextMatrix(0, 6) = "Nro.Semanas"
GridQuiebre.ColWidth(7) = 500  ' Frecuencia
GridQuiebre.TextMatrix(0, 7) = "Frec"
GridQuiebre.ColWidth(8) = 500    ' Indicador
GridQuiebre.TextMatrix(0, 8) = "Ind"

GridQuiebre.ColWidth(9) = 0  '
GridQuiebre.ColWidth(10) = 0  '
GridQuiebre.ColWidth(11) = 0  '
GridQuiebre.ColWidth(12) = 0  '
GridQuiebre.ColWidth(13) = 0  '
GridQuiebre.ColWidth(14) = 0  '

GridQuiebre.ColWidth(15) = 0  ' CodSede
GridQuiebre.ColWidth(16) = 0  ' Item




End Sub

Private Sub CmdMostrar_Click()
MstDetalleVta t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col)), Val(cdias.Text)
End Sub

Private Sub CmdOCA_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27
pub_cadena = "select distinct oitm.""ItemCode"", oitm.""ItemName"" from B1H_CSPS.vwu_Abra_OC_Pendientes as splistaoc, B1H_CSPS.oitm where (splistaoc.""ItemCode"" =  oitm.""ItemCode"") " & Wre_filtro
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdOCA.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
DoEvents
Screen.MousePointer = 0
DoEvents

Exit Sub


End Sub

Private Sub CmdParam_Click()
Exit Sub
Load FrmParam
FrmParam.Show 1
End Sub

Private Sub CmdPareto_Click()
Screen.MousePointer = 13
DoEvents
t_codigo_KeyPress 27
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
If Wre_filtro = "" Then
pub_cadena = "SELECT   distinct ""U_CodigoArticulo"", IFNULL(to_varchar(""U_Descripcion""),'')  as U_Descripcion FROM  B1H_CSPS.""@SYP_TABCOMPRAS"" where TO_VARCHAR(""U_Moneda"") = '20'"
Else
pub_cadena = "SELECT   distinct ""U_CodigoArticulo"", IFNULL(to_varchar(""U_Descripcion""),'') as U_Descripcion FROM  B1H_CSPS.""@SYP_TABCOMPRAS"" where TO_VARCHAR(""U_Moneda"") = '20' AND ""U_topg"" = '" & Loc_codcia_asoc & "'"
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
pub_cadena = "SELECT distinct ""U_CodigoArticulo"", IFNULL(to_varchar(""U_Descripcion""),'') AS U_Descripcion FROM B1H_CSPS.""@SYP_TABCOMPRAS"" where TO_VARCHAR(""U_Moneda"") = '-1'"
Else
pub_cadena = "SELECT distinct ""U_CodigoArticulo"", IFNULL(to_varchar(""U_Descripcion""),'') AS U_Descripcion FROM B1H_CSPS.""@SYP_TABCOMPRAS""  where to_varchar(""U_Moneda"") = '-1' AND ""U_topg"" = '" & Loc_codcia_asoc & "'"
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

Private Sub CmdPD_Click()
Load FrmDescSL
FrmDescSL.Show 1
End Sub

Private Sub CmdPromo_Click()
If Loc_TipoAcceso = 1 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code not in ('99','08','08') "
  MsgBox "Solo Usuarios de Sedes.", 48
  'Azul tcoda, tcoda
  Exit Sub
ElseIf Loc_TipoAcceso = 2 Then
  If Loc_codcia_asoc = "10" Or Loc_codcia_asoc = "17" Or Loc_codcia_asoc = "23" Or Loc_codcia_asoc = "28" Then
    pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in ('10','17','23','28') "
  Else
    pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in ('" & Loc_codcia_asoc & "') "
  End If
ElseIf Loc_TipoAcceso = 3 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in (select ""Code"" from B1H_CSPS.ABRA_SEDES WHERE ZonaVentas = 'N') "
ElseIf Loc_TipoAcceso = 4 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in (select ""Code"" from B1H_CSPS.ABRA_SEDES WHERE ZonaVentas = 'S') "
ElseIf Loc_TipoAcceso = 5 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in ('10','17','23','28') "
Else
   MsgBox "Verificar Acceso, Ingrese su Codigo de Autorizacion.", vbInformation, "Codigo"
   'Azul tcoda, tcoda
   Exit Sub
End If



Load FrmPromos
FrmPromos.Show 1

End Sub

Private Sub CmdProyN_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
If CheExcel.Value = 1 Then
  ListaExcel "1"
Exit Sub
End If
Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27
pub_cadena = "select distinct st.""ItemCode"", oitm.""ItemName"" from B1H_CSPS.Abra_Stock_Tipo_Almacen " & _
     "as st, B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm where oitm.""ItemCode"" = st.""ItemCode"" " & _
     "and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' " & _
     "AND stprom.""U_Promedio"" > 0 and stprom.""U_Promedio"" <> 0 and case when ((TO_DECIMAL(stprom.""U_Promedio"", 18, 2) / 4)) > 0 " & _
     "then (st.Stock / (TO_DECIMAL(stprom.""U_Promedio"", 18, 2) / 4)) else 0 end  <= " & PUB_IND_QUIEBRE & " " & Wre_filtro & " AND st.""U_Columna"" " & loc_lisCat
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdProyN.Caption)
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
pub_cadena = "select distinct ""U_CodigoArticulo"", ""U_Descripcion"" " & _
" from B1H_CSPS.""@SYP_TABCOMPRAS"" where  (case when (U_PROM_ANT - 100) > 0  then " & _
"((to_decimal(""U_Promedio"",13,2) * 100) / U_PROM_ANT - 100)  else 0  end ) <> 0  and case when (U_PROM_ANT - 100) > 0  then " & _
"((to_decimal(""U_Promedio"",13,2) * 100) / U_PROM_ANT - 100)  else 0  end  " & wcondi & " "
Else
pub_cadena = "select distinct U_CodigoArticulo, U_Descripcion " & _
" from B1H_CSPS.""@SYP_TABCOMPRAS"" where  (case when (U_PROM_ANT - 100) > 0  then " & _
"((to_decimal(""U_Promedio"",13,2) * 100) / U_PROM_ANT - 100)  else 0  end ) <> 0  and case when (U_PROM_ANT - 100) > 0  then " & _
"((to_decimal(""U_Promedio"",13,2) * 100) / U_PROM_ANT - 100)  else 0  end  " & wcondi & " AND U_topg = '" & Loc_codcia_asoc & "'"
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

Private Sub CmdRoc_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27
If Wre_filtro = "" Then
pub_cadena = "select distinct st.ItemCode ,oitm.ItemName    from B1H_CSPS.Abra_Stock_Tipo_Almacen as st , B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom  , B1H_CSPS.oitm , B1H_CSPS.vwu_Abra_OC_Pendientes as splistaoc where oitm.itemcode  = st.ItemCode   and st.ItemCode = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' and to_decimal(stprom.""U_Promedio"",18,2) <> 0 and   case when ((to_decimal(stprom.""U_Promedio"",18,2) /4)) > 0  then (st.Stock /(to_decimal( stprom.""U_Promedio"",18,2) /4)) else 0 end  >= 8 " & _
" and  (st.""ItemCode"" = splistaoc.""ItemCode"") and (st.""Sede""= splistaoc.sede) "
Else
pub_cadena = "select distinct st.ItemCode ,oitm.ItemName    from B1H_CSPS.Abra_Stock_Tipo_Almacen   as st , B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom  , B1H_CSPS.oitm , B1H_CSPS.vwu_Abra_OC_Pendientes as splistaoc where oitm.""ItemCode"" = st.""ItemCode"" and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.""Sede"" = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' and to_decimal(stprom.""U_Promedio"", 18, 2) <> 0 and   case when ((to_decimal( stprom.""U_Promedio"", 18,2) /4)) > 0  then (st.Stock /(to_decimal(stprom.""U_Promedio"") /4)) else 0 end  >= 8 " & _
" and  (st.""ItemCode"" = splistaoc.""ItemCode"") and (st.""Sede""= splistaoc.sede) AND ""U_topg"" = '" & Loc_codcia_asoc & "'"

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

Private Sub CmdSe_Click(Index As Integer)
If Index = 0 Then
End If
DoEvents
t_codigo_KeyPress 27

If Trim(Left(CSede.Text, 2)) = "" Then
 MsgBox "Selecionar una Sede."
  Exit Sub
End If
lmsg.Visible = True
Screen.MousePointer = 13
DoEvents

Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
pub_cadena = "SELECT ""U_CodigoArticulo"", ""U_Descripcion"" FROM (SELECT t2.U_SYP_SEDE,t1.""U_CodigoArticulo"",t1.""U_Descripcion"", B1H_CSPS.ufn_GetEscalaProducto(t1.U_CodigoArticulo,t2.U_SYP_SEDE) AS 'Escala' " & _
 "FROM B1H_CSPS.""@SYP_TABCOMPRAS"" t1, B1H_CSPS.OWHS t2  WHERE t1.""U_Almacen"" = t2.""WhsCode"" AND TO_INTEGER(t1.""U_NroVecesVenta"") <> 0  AND t2.U_SYP_SEDE='" & Left(CSede.Text, 2) & "') t1 Where t1.Escala = " & Index + 1 & ""
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!U_Descripcion)
    CADEARTI = Trim(X!U_CodigoArticulo)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop

LblDescrip.Caption = "Lista Producto : " & Trim(Left(CSede.Text, 20)) & " Semaforo en : " & CmdSe(Index).Caption
Fralista.Visible = True
CmbLista.Visible = True
lmsg.Visible = False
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
pub_cadena = "select distinct st.""ItemCode"", oitm.""ItemName"" from B1H_CSPS.Abra_Stock_Tipo_Almacen as st, B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm " & _
"where oitm.""ItemCode"" = st.""ItemCode"" and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' " & _
"and to_decimal(stprom.""U_Promedio"", 18, 2) <> 0 and case when((to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) > 0 then (st.Stock /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) else 0 end >= 8 " & Wre_filtro & " AND st.""U_Columna"" " & loc_lisCat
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

pub_cadena = "select distinct st.""ItemCode"",oitm.""ItemName"" " & _
"from B1H_CSPS.Abra_Stock_Tipo_Almacen as st, B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm where " & _
"oitm.""ItemCode"" = st.""ItemCode"" and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' " & _
" and to_decimal(stprom.""U_Promedio"", 18, 2) <> 0 and (st.Stock * st.""AvgPrice"") >= " & Val(wvalos) & " and " & _
"case when (to_decimal(stprom.""U_Promedio"" / 4, 18, 2)) > 0 then st.Stock / (to_decimal(stprom.""U_Promedio"" / 4, 18, 2)) else 0 end >= 8 " & Wre_filtro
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

Private Sub CmdTransfP_Click()
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Screen.MousePointer = 13
DoEvents

t_codigo_KeyPress 27
pub_cadena = "select distinct oitm.""ItemCode"", oitm.""ItemName"" from B1H_CSPS.vwu_Abra_Transf_Pendientes as splistaoc, B1H_CSPS.oitm where (splistaoc.""ItemCode"" = oitm.""ItemCode"") " & Wre_filtro
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
CmbLista.Clear
Do Until X.EOF
    CADENOMBRE = Trim(X!ItemName)
    CADEARTI = Trim(X!Itemcode)
    CmbLista.AddItem CADENOMBRE & String(2, " ") & CADEARTI
    X.MoveNext
Loop
LblDescrip.Caption = "Lista de Producto: " & Trim(CmdTransfP.Caption)
Fralista.Visible = True
CmbLista.Visible = True
CmbLista.SetFocus
Screen.MousePointer = 0
DoEvents

DoEvents
Exit Sub
End Sub

Private Sub Command1_Click()
End
End Sub

Private Sub Command2_Click()
FramCabe.Visible = True
 Azul t_codigo, t_codigo
End Sub

Private Sub CSede_GotFocus()
If Loc_TipoAcceso = 1 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code not in ('99','11') "
ElseIf Loc_TipoAcceso = 2 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where Code in ('" & Loc_codcia_asoc & "') "
ElseIf Loc_TipoAcceso = 3 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ZonaVentas = 'N' "
ElseIf Loc_TipoAcceso = 4 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ZonaVentas = 'S' "
Else
  MsgBox "Verificar Acceso, Ingrese su Codigo de Autorizacion.", vbInformation, "Codigo"
  Exit Sub
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
i = 1
CSede.Clear
Do Until X.EOF
CSede.AddItem Trim(X!Codigo) & " " & Trim(X!Name)
X.MoveNext
Loop

End Sub

Private Sub Form_DblClick()
'Exit Sub
Load FrmProcesos
FrmProcesos.Show 1
End Sub

Private Sub Form_GotFocus()
'MsgBox "activo"

End Sub

Private Sub Form_KeyUp(KeyCode As Integer, Shift As Integer)
If KeyCode = 112 Then
 FramCabe.Visible = True
 Azul t_codigo, t_codigo
End If

End Sub

Private Sub Form_Load()
'FrmFotoProd.BackColor = QBColor("&H80000005&")
If Trim(PUB_DSN_LOCAL) <> "DSN_SAP" Then
  GridD1.BackColor = RGB(255, 255, 192)
End If
CenterMe Me
GridCabeD1
CmbPorc.ListIndex = 0
Loc_Filtro_Lin = ""
WESTADO_VENTANA = "0"
If t_codigo.Visible Then t_codigo.SetFocus
 
TimerQ.Tag = (Val(TimerQ.Interval) / 1000) + 1
LisCAT.Selected(0) = True
loc_lisCat = " IN ('PR')"


pub_cadena = "SELECT TOP 1 * FROM B1H_CSPS.ortt ORDER BY ""RateDate"" desc"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
  LK_FECHA_DIA = Date
Else
  LK_FECHA_DIA = X!ratedate '- 1
End If


'' MARCA DE TOP_ESTADO_LOG =
' ' '
' A = Atentido
' X =  Rechazado
' P =  Parcialmente Atendito

PUB_IND_QUIEBRE = 1.5
If PUB_EXT_CODIGO <> "" Then
'    tcoda.Text = "159357"

 '   t_codigo.Text = PUB_EXT_CODIGO
 '   t_codigo_KeyPress 13
 '   Me.Show
 '   CmdActualizar_Click
End If
pub_cadena = "select * from B1H_CSPS.""@SYP_SUBDIVI"""
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
ListaLinQ.Clear
Do Until X.EOF
  ListaLinQ.AddItem X!Name & String(80, " ") & X!Code
X.MoveNext
Loop
If Loc_TipoAcceso = 1 Then
  CmdAutogenManual.Visible = True
  CmdCS.Visible = True
End If
CheCompe.Enabled = False
CheTodaSede.Enabled = False
If Loc_TipoAcceso = 1 Then
  CheCompe.Enabled = True
  CheTodaSede.Enabled = True
End If


End Sub

Private Sub Form_Unload(Cancel As Integer)
End
End Sub

Sub GridCabeD1()
Dim j As Integer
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
' GridD1.Cols = 16
GridD1.Cols = 45
GridD1.Rows = 29
GridD1.Clear

For f = 0 To GridD1.Rows - 1
 GridD1.RowHeight(f) = 300
 'GridD1.Col = 1
 'GridD1.Row = f
 'GridD1.CellFontBold = True
Next f
GridD1.RowHeight(2) = 380
'GridD1.RowHeight(9) = 400
GridD1.RowHeight(9) = 400
GridD1.RowHeight(18) = 250 ' semaforizacion

GridD1.ColWidth(0) = 0  ' Tipo de informacion
GridD1.ColWidth(1) = 1350 ' Nombre de Informacion
GridD1.ColWidth(2) = 860 ' Sede
GridD1.ColWidth(3) = 860
GridD1.ColWidth(4) = 860
GridD1.ColWidth(5) = 860
GridD1.ColWidth(6) = 860
GridD1.ColWidth(7) = 860
GridD1.ColWidth(8) = 860
GridD1.ColWidth(9) = 860
GridD1.ColWidth(10) = 860
GridD1.ColWidth(11) = 860
GridD1.ColWidth(12) = 860
GridD1.ColWidth(13) = 860
GridD1.ColWidth(14) = 860
GridD1.ColWidth(15) = 860
GridD1.ColWidth(16) = 860
GridD1.ColWidth(17) = 860
GridD1.ColWidth(18) = 860
GridD1.ColWidth(19) = 860
GridD1.ColWidth(20) = 860
GridD1.ColWidth(21) = 860
GridD1.ColWidth(22) = 860
GridD1.ColWidth(23) = 860
GridD1.ColWidth(24) = 860
GridD1.ColWidth(25) = 860
GridD1.ColWidth(26) = 860
GridD1.ColWidth(27) = 860
GridD1.ColWidth(28) = 860
GridD1.ColWidth(29) = 860
GridD1.ColWidth(30) = 860
GridD1.ColWidth(31) = 860
GridD1.ColWidth(32) = 860
GridD1.ColWidth(33) = 860
GridD1.ColWidth(34) = 860
GridD1.ColWidth(35) = 860
GridD1.ColWidth(36) = 860
GridD1.ColWidth(37) = 860
GridD1.ColWidth(38) = 860
GridD1.ColWidth(39) = 860
GridD1.ColWidth(40) = 860
GridD1.ColWidth(41) = 860
GridD1.ColWidth(42) = 860
GridD1.ColWidth(43) = 860
GridD1.ColWidth(44) = 860

GridD1.RowHeight(5) = 50
GridD1.RowHeight(13) = 50

GridD1.RowHeight(15) = 0
GridD1.RowHeight(24) = 50
'GridD1.RowHeight(26) = 0
'GridD1.RowHeight(27) = 250


'GridD1.TextMatrix(2, 2) = "unir"
'GridD1.TextMatrix(2, 3) = "unir"
'GridD1.MergeCells = flexMergeFree
'GridD1.MergeRow(2) = True
' Muestra Sedes
GridD1.RowHeight(1) = 400
If Loc_TipoAcceso = 1 Then
  'pub_cadena = "select  * from dbo.ABRA_SEDES where Code not in ('99','90','08','12','98') order by code "
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ""Code"" not in ('99','08','12', '00') ORDER BY CASE WHEN ""Code"" ='90' THEN 0 ELSE 1 END, ""Code"""
ElseIf Loc_TipoAcceso = 2 Then
  If Loc_codcia_asoc = "10" Or Loc_codcia_asoc = "17" Or Loc_codcia_asoc = "23" Or Loc_codcia_asoc = "28" Then
    pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ""Code"" in ('10','17','23','28') ORDER BY ""Code"" "
  Else
    pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ""Code"" in ('" & Loc_codcia_asoc & "') ORDER BY ""Code"" "
  End If
ElseIf Loc_TipoAcceso = 3 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ZonaVentas IN ('N', 'S') ORDER BY ""Code"" "
ElseIf Loc_TipoAcceso = 4 Then
  pub_cadena = "select  * from B1H_CSPS.ABRA_SEDES where ZonaVentas in ('S', 'N') ORDER BY ""Code"" "
Else
MsgBox "Verificar Acceso, Ingrese su Codigo de Autorizacion.", vbInformation, "Codigo"
  'tcoda.SetFocus
   Exit Sub
End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
i = 1
Do Until X.EOF
i = i + 1
'If Trim(X!Codigo) = "14" Then Stop

If Trim(X!Code) = "16.5" Then
    GridD1.TextMatrix(0, i) = "27"
Else
    GridD1.TextMatrix(0, i) = Trim(X!Code)
End If

GridD1.TextMatrix(1, i) = Trim(X!Name)
GridD1.TextMatrix(1, i) = Trim(X!Name)
GridD1.Col = i
GridD1.Row = 1
GridD1.CellFontBold = True
GridD1.CellForeColor = vbWhite
GridD1.CellBackColor = 1
GridD1.CellAlignment = flexAlignLeftCenter
GridD1.Row = 0
GridD1.CellAlignment = 4
If Trim(X!Code) = "08" Or Trim(X!Code) = "12" Or Trim(X!Code) = "13" Or Trim(X!Code) = "14" Or Trim(X!Code) = "15" Or Trim(X!Code) = "90" Then
  MUESTRA_SEDE(Val(GridD1.TextMatrix(0, i))) = "0"
  For j = 2 To GridD1.Rows - 1
           GridD1.Row = j
           GridD1.CellBackColor = RGB(200, 200, 200) 'RGB(70, 70, 10)
           GridD1.CellForeColor = vbBlack
   Next j
Else
  MUESTRA_SEDE(Val(GridD1.TextMatrix(0, i))) = "1"
End If

X.MoveNext
Loop
'GridD1.Visible = True
'Exit Sub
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
GridD1.TextMatrix(0, 1) = "Codigo Sede:"
GridD1.TextMatrix(1, 1) = "Nombre Sede:"

GridD1.TextMatrix(2, 1) = "Stock Logist:"
GridD1.TextMatrix(2, 0) = -1

GridD1.TextMatrix(3, 1) = "Fact.Reserva:"
GridD1.TextMatrix(3, 0) = 1
GridD1.Col = 1
GridD1.Row = 3
GridD1.CellForeColor = vbBlue
GridD1.TextMatrix(4, 1) = "Stock Contab:"
GridD1.TextMatrix(4, 0) = 2

GridD1.TextMatrix(5, 1) = ""
GridD1.TextMatrix(6, 1) = "Stock Neto:"
GridD1.TextMatrix(6, 0) = 3
GridD1.TextMatrix(7, 1) = "Promed 30(d):"
GridD1.TextMatrix(7, 0) = 4
GridD1.TextMatrix(8, 1) = "Promed SemVta:"
GridD1.TextMatrix(8, 0) = 5
GridD1.TextMatrix(9, 1) = "Proyec. SemV:"
GridD1.Col = 1
GridD1.Row = 9
GridD1.CellForeColor = vbRed

GridD1.TextMatrix(9, 0) = 6
GridD1.TextMatrix(10, 1) = "Tipo Frec :"
GridD1.TextMatrix(10, 0) = 7
GridD1.TextMatrix(11, 1) = "N.Frec/P.Cmpe:"
GridD1.TextMatrix(11, 0) = 8
GridD1.TextMatrix(12, 1) = "Procedencia:"
GridD1.Col = 1
GridD1.Row = 12
GridD1.CellForeColor = vbBlue

GridD1.TextMatrix(12, 0) = 9
GridD1.TextMatrix(13, 1) = ""

GridD1.Col = 1
GridD1.Row = 14
GridD1.CellForeColor = RGB(180, 0, 0) ' vbRed
GridD1.TextMatrix(14, 1) = "Trsf.S/Confr:"

GridD1.TextMatrix(14, 0) = 10
GridD1.TextMatrix(15, 1) = ""
GridD1.TextMatrix(16, 1) = "O/C.Abier:"
GridD1.TextMatrix(16, 0) = 11
GridD1.TextMatrix(17, 1) = "Trsf.Confirmado:"
GridD1.TextMatrix(17, 0) = 12
GridD1.TextMatrix(18, 1) = "Semaf(Utl/TN):"
GridD1.TextMatrix(18, 0) = 30

GridD1.TextMatrix(19, 1) = "%Variac.PromVta:"
GridD1.TextMatrix(19, 0) = 13

GridD1.TextMatrix(20, 1) = " - - - "
GridD1.TextMatrix(20, 0) = 14

GridD1.TextMatrix(21, 1) = "Costo Unit:"
GridD1.TextMatrix(21, 0) = 15

GridD1.TextMatrix(22, 1) = "Peso Unit:"
GridD1.TextMatrix(22, 0) = 16

GridD1.TextMatrix(23, 1) = "Pareto:"
GridD1.TextMatrix(23, 0) = 31
GridD1.RowHeight(23) = 0



GridD1.TextMatrix(25, 1) = "%DispSede(PR)"
GridD1.TextMatrix(25, 0) = 33

GridD1.TextMatrix(27, 1) = "Gen.O/C="
GridD1.TextMatrix(27, 0) = 34


GridD1.Col = 1
GridD1.Row = 22
GridD1.CellForeColor = vbBlue
GridD1.Visible = True
If Loc_TipoAcceso <> 1 Then
    If Loc_TipoAcceso = 3 Then
        GridD1.RowHeight(20) = 0
        GridD1.RowHeight(21) = 300
        GridD1.RowHeight(22) = 0
        LValor.Visible = False
    Else
        If Loc_TipoAcceso = 4 Then
            GridD1.RowHeight(20) = 0
            GridD1.RowHeight(21) = 300
            GridD1.RowHeight(22) = 0
            LValor.Visible = False
        Else
            GridD1.RowHeight(20) = 0
            GridD1.RowHeight(21) = 0
            GridD1.RowHeight(22) = 0
            LValor.Visible = False
        End If
    End If
Else
    If Loc_GrupoUser = 1 Then
        GridD1.RowHeight(20) = 0
        GridD1.RowHeight(21) = 0
        GridD1.RowHeight(22) = 300
        LValor.Visible = False
    Else
        GridD1.RowHeight(20) = 200
        GridD1.RowHeight(21) = 300
        GridD1.RowHeight(22) = 300
        LValor.Visible = True
    End If
End If
GridD1.Visible = True
DoEvents
GridD1.RowHeight(0) = 200
GridD1.RowHeight(1) = 300


End Sub

Private Sub GridD1_Click()
'MsgBox GridD1.Row
End Sub

Private Sub GridD1_DblClick()
If GridD1.Row = 1 Then
  If GridD1.Col <= 1 Then Exit Sub
'    MsgBox GridD1.TextMatrix(0, GridD1.Col)
    GridD1.Tag = "X"
    
    If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, GridD1.Col)))) = "1" Then
       MUESTRA_SEDE(Val(GridD1.TextMatrix(0, GridD1.Col))) = "0"
       For i = 2 To GridD1.Rows - 1
           GridD1.Row = i
           GridD1.TextMatrix(i, GridD1.Col) = ""
           GridD1.CellBackColor = RGB(200, 200, 200) 'RGB(70, 70, 10)
           GridD1.CellForeColor = vbBlack
           
       Next i
       'Stop
    Else
       MUESTRA_SEDE(Val(GridD1.TextMatrix(0, GridD1.Col))) = "1"
       For i = 2 To GridD1.Rows - 1
           GridD1.Row = i
           GridD1.CellBackColor = vbWhite
           GridD1.CellForeColor = 1
           GridD1.TextMatrix(i, GridD1.Col) = ""
       Next i
        WDirecto = "D"
        wDirectoCOL = GridD1.Col
        MostrarFiltroFP
      '  Stop
    End If
    GridD1.Tag = ""
    Exit Sub
End If
If GridD1.Row = 27 Then
  If Trim(t_codigo.Text) = "" Then Exit Sub
    Load FrmClave
    FrmClave.Show 1
    If Trim(FrmClave.TClave) = "hars2014" Then
      If Trim((GridD1.TextMatrix(GridD1.Row, GridD1.Col))) = "Bloq/OC" Then
        GridD1.TextMatrix(GridD1.Row, GridD1.Col) = "Libre"
        GridD1.CellBackColor = RGB(0, 0, 0)
        GridD1.CellForeColor = vbBlack
        pub_cadena = "update ""@SYP_TABCOMPRAS"" set ""U_Transportista"" = ' ' where ""U_CodigoArticulo"" = '" & Trim(t_codigo.Text) & "' and ""U_topg"" = '" & GridD1.TextMatrix(0, GridD1.Col) & "'"
        CN.Execute pub_cadena
      Else
        GridD1.TextMatrix(GridD1.Row, GridD1.Col) = "Bloq/OC"
        GridD1.CellBackColor = RGB(180, 0, 0)
        GridD1.CellForeColor = vbWhite
        pub_cadena = "update ""@SYP_TABCOMPRAS"" set ""U_Transportista"" = '1' where ""U_CodigoArticulo"" = '" & Trim(t_codigo.Text) & "' and ""U_topg"" = '" & GridD1.TextMatrix(0, GridD1.Col) & "'"
        CN.Execute pub_cadena
      End If
    Else
    MsgBox "Clave Incorrecta, Intente nuevamente", 48, Pub_Titulo
    End If
    Unload FrmClave
End If
 


End Sub

Private Sub GridD1_EnterCell()
If GridD1.Tag = "X" Then Exit Sub
If GridD1.Visible = False Then Exit Sub
GridHisto.Cols = 1
GridHisto.Rows = 1
GridHisto.Clear
lbldetalle.Caption = ""
LCant.Caption = ""
LTN.Caption = ""
LValor.Caption = ""
CheCompe.Visible = False
LK_CODCIA = Trim(GridD1.TextMatrix(0, GridD1.Col))

If GridD1.Visible = False Then Exit Sub
'GridHisto.Height = 5895
'GridHisto.Top = 1200
LblSedeDetalle.Caption = "    " & UCase(GridD1.TextMatrix(1, GridD1.Col)) & " "
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 1 Then

  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Mercaderia Pendiente por Entregar (RESERVA)"
     MstDetalleReserva t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If


If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 10 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
      '  lbldetalle.Caption = "Registro Top 100"
     '    MstDetalleTop100 t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
         lbldetalle.Caption = "Tranf.Pendientes Sin/Confirmar"
         MstDetalleTRANF t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
     
  End If
End If
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 11 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Registro O/C Abiertas"
     MstDetalleOC t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 12 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Tranf. Confirmadas Pendientes"
     MstDetalleTRANF t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 14 Then
 ' If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "REFERENCIA !!!!Distribución!!!!"
     MstDetalleDistrib t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
 ' End If
End If

If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 8 Then
   CheCompe.Visible = True
    If CheCompe.Value = 1 Then
        lbldetalle.Caption = "Registro Precio Compentencia"
        MstPrecioCompe Trim(t_codigo.Text), Trim(GridD1.TextMatrix(0, GridD1.Col)), 90
        Fravta.Caption = Trim(GridD1.TextMatrix(1, GridD1.Col))
    Else
        If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
           lbldetalle.Caption = "Registro Historial Ventas"
           MstDetalleVta t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col)), 90
           'GridHisto.Height = 5295
       'GridHisto.Top = 1800
       Fravta.Caption = Trim(GridD1.TextMatrix(1, GridD1.Col))
       cdias.Text = 90
    End If
    
    
  End If
  
End If



If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 9 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Registro Historial Compras"
     MstDetalleCompra t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 13 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Analisis con respecto al periodo Anterior."
     MstDetallePromQuiebre t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 30 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Indicador de Semaforización."
     MstDetalleSemaforo t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If
If Val(GridD1.TextMatrix(GridD1.Row, 0)) = 33 Then
  If GridD1.TextMatrix(0, GridD1.Col) <> "" Then
     lbldetalle.Caption = "Disp./Clases (" & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & ")"
     MstDetalleQuiebre t_codigo, Trim(GridD1.TextMatrix(0, GridD1.Col))
  End If
End If



End Sub

Private Sub GridD1_MouseMove(Button As Integer, Shift As Integer, X As Single, Y As Single)
On Error GoTo NOARCHI
Dim WLINEA

Open "D:\CODIGO.TXT" For Input As #1
Do While Not EOF(1)
    Line Input #1, WLINEA
Loop
Close #1

If PUB_EXT_CODIGO <> Trim(WLINEA) Then
    'PUB_EXT_CODIGO = "" ' Trim(WLINEA)
    't_codigo.Text = PUB_EXT_CODIGO
    't_codigo_KeyPress 13
    'Me.Show
    'CmdActualizar_Click

End If
NOARCHI:
End Sub

Private Sub GridHisto_DblClick()
On Error GoTo sale
If GridHisto.TextMatrix(GridHisto.Row, 7) = "" Then Exit Sub
If CheInd.Value = 0 Then Exit Sub

wRes = MsgBox("Si Desea Mostrar Detalle SEGUN LA LINEA , Selecione (Si) , Desea Todas las Lineas de la sede Selecionar (No), de lo contratio Cancelar ", vbQuestion + vbYesNoCancel, "Listado Productos ")
If wRes = vbYes Then
ListaExcelQuiebre GridHisto.TextMatrix(GridHisto.Row, 7), GridHisto.TextMatrix(GridHisto.Row, 8), GridHisto.TextMatrix(GridHisto.Row, 9), 1, Val(ChkCQ.Value), CheTodaSede.Value
ElseIf wRes = vbNo Then
ListaExcelQuiebre GridHisto.TextMatrix(GridHisto.Row, 7), GridHisto.TextMatrix(GridHisto.Row, 8), GridHisto.TextMatrix(GridHisto.Row, 9), 0, Val(ChkCQ.Value), CheTodaSede.Value
Else

Exit Sub
End If





sale:
End Sub

Private Sub GridHisto_GotFocus()
'    GridHisto.Width = 8175
'    GridHisto.Left = 11040
'    GridHisto.Top = 1680

End Sub

Private Sub GridHisto_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
  MaxiVentana "MIN"
  WESTADO_VENTANA = "0"
 '  GridHisto.Width = 5775
 '   GridHisto.Left = 13440
 '   GridHisto.Top = 1680
 '  GridD1.SetFocus
'GridHisto.Left = 12000
'GridHisto.Top = 1680
'GridHisto.Width = 4575
End If



End Sub

Private Sub GridHisto_LostFocus()
    'GridHisto.Width = 5775
    'GridHisto.Left = 13440
    'GridHisto.Top = 1680

'GridHisto.Left = 12000
'GridHisto.Top = 1680
'GridHisto.Width = 4575
End Sub

Private Sub GridQuiebre_DblClick()
Dim wcodeitem As String
'wcodeitem =
If GridQuiebre.Col <> 4 Then Exit Sub
t_codigo.Text = GridQuiebre.TextMatrix(GridQuiebre.Row, GridQuiebre.Col)
pub_cadena = "select ""ItemCode"", ""ItemName"", ""SalUnitMsr"" from oitm where ""ItemCode"" = '" & t_codigo.Text & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
If Not X.EOF Then
      LblProducto.Caption = Trim(X!ItemName) & " (" & Trim(X!SalUnitMsr) & ")"
      FrmFotoProd.Caption = UCase(Trim(t_codigo.Text)) & "  -  " & UCase(Trim(X!ItemName))
      lblProductoC.Caption = UCase(Trim(t_codigo.Text)) & "  -  " & UCase(Trim(X!ItemName))
End If
    
MostrarFiltroFP

End Sub

Private Sub Image1_Click()
If WESTADO_VENTANA = "0" Then
    MaxiVentana "MAX"
    WESTADO_VENTANA = "1"
Else
    MaxiVentana "MIN"
    WESTADO_VENTANA = "0"
End If
End Sub

Private Sub lbldetalle_DblClick()
LimpiaGrid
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
t_codigo.Text = Trim(Right(ListaPro.Text, 16))
ListaPro.Visible = False
t_codigo_KeyPress 13
t_codigo.SetFocus
End Sub

Private Sub ListaPro_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then ListaPro.Visible = False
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
car = Chr$(KeyAscii)
car = UCase$(Chr$(KeyAscii))
KeyAscii = Asc(car)

If KeyAscii = 27 Then
 LblProducto.Caption = ""
 t_codigo.Text = ""
 ' GridCabeD1 ' limpiar
 LimpiaGrid
 FramCabe.Visible = False
End If
If KeyAscii = 13 Then

 If Left(t_codigo.Text, 1) = "*" Then
    t_codigo.Text = Mid(t_codigo.Text, 2, Len(t_codigo.Text))
    pub_cadena = "select ""ItemCode"", ""ItemName"", ""SalUnitMsr"" from B1H_CSPS.oitm where ""ItemName"" like '%" & t_codigo.Text & "%'  order by ""ItemName"""
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
    ListaPro.Clear
    Do Until X.EOF
        CADENOMBRE = Trim(X!ItemName)
        CADEARTI = Trim(X!Itemcode)
        ListaPro.AddItem CADENOMBRE & String(2, " ") & CADEARTI
        X.MoveNext
    Loop
    ListaPro.Visible = True
    ListaPro.SetFocus
    DoEvents
    Exit Sub
 End If
   If Trim(t_codigo.Text) = "" Then Exit Sub
    pub_cadena = "select ""ItemCode"", ""ItemName"", ""SalUnitMsr"" from B1H_CSPS.oitm where ""ItemCode"" = '" & t_codigo.Text & "'"
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) '
    If X.EOF Then
      MsgBox "Producto No Existe.", 48, ""
      Azul t_codigo, t_codigo
      Exit Sub
    Else
      LblProducto.Caption = Trim(X!ItemName) & " (" & Trim(X!SalUnitMsr) & ")"
      FrmFotoProd.Caption = UCase(Trim(t_codigo.Text)) & "  -  " & UCase(Trim(X!ItemName))
      lblProductoC.Caption = UCase(Trim(t_codigo.Text)) & "  -  " & UCase(Trim(X!ItemName))
      'CmdActualizar_Click
    End If
    
End If
If KeyAscii = 13 Then
'CmdActualizar_Click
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
pub_cadena = "SELECT top_fechahora , top_usuario, top_numfac , top_cantidad ,  top_comentario FROM ABRA_TOP100P where top_sede = '" & wcodcia & "' and top_estado_log = '' AND top_Codigo = '" & wcodart & "'"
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
If Loc_TipoAcceso <> 1 Then
    pub_cadena = "SELECT ""DocDate"", ""DocDueDate"", docnum, USER_code, cantidad, ""CardName"", ""ProveedorImp"", ""FechaLlegada"" FROM B1H_CSPS.vwu_Abra_OC_Pendientes  where sede = '" & wcodcia & "'  AND ""ItemCode"" = '" & wcodart & "' and ""CardCode"" <> 'P09915440041' "
Else
    If Loc_GrupoUser = 1 Then
        pub_cadena = "SELECT ""DocDate"", ""DocDueDate"", docnum, USER_code, cantidad, ""CardName"", ""ProveedorImp"", ""FechaLlegada"" FROM B1H_CSPS.vwu_Abra_OC_Pendientes  where sede = '" & wcodcia & "'  AND ""ItemCode"" = '" & wcodart & "' and ""CardCode"" <> 'P09915440041' "
    Else
        pub_cadena = "SELECT ""DocDate"", ""DocDueDate"", docnum, USER_code, cantidad, ""CardName"", ""ProveedorImp"", ""FechaLlegada"" FROM B1H_CSPS.vwu_Abra_OC_Pendientes  where sede = '" & wcodcia & "'  AND ""ItemCode"" = '" & wcodart & "' "
    End If
End If
'pub_cadena = "SELECT  docdate, docduedate , docnum, USER_code, cantidad  , cardname,ProveedorImp,FechaLlegada FROM vwu_Abra_OC_Pendientes  where sede = '" & wcodcia & "'  AND itemcode = '" & wcodart & "' "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    If X!ProveedorImp = "Y" Then
        GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!FechaLlegada
    Else
        GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!docduedate
    End If
    'GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!docduedate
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
Sub MstDetalleDistrib(wcodart As String, wcodcia As String)
'If Val(GridD1.TextMatrix(GridD1.Row, GridD1.Col)) = 0 Then GoTo pasapro
Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents
GridHisto.Cols = 6
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 600
GridHisto.ColWidth(1) = 1000
GridHisto.ColWidth(2) = 900
GridHisto.ColWidth(3) = 800
GridHisto.ColWidth(4) = 900
GridHisto.ColWidth(5) = 1500
GridHisto.TextMatrix(0, 0) = "IdGrupo"
GridHisto.TextMatrix(0, 1) = "Fecha"
GridHisto.TextMatrix(0, 2) = "CantGrobal"
GridHisto.TextMatrix(0, 3) = "SedeAsig."
GridHisto.TextMatrix(0, 4) = "Cant."
GridHisto.TextMatrix(0, 5) = "Usuario"


GridHisto.RowHeight(0) = 300
pub_cadena = "Select c.""DistribId"" , e.""SlpName"", c.""Fecha"", c.""ItemCode"", c.""Cantidad"" as cantdg, d.SedeCode, d.Cantidad " & _
"from B1H_CSPS.Distrib c, B1H_CSPS.DistribDet d, B1H_CSPS.oslp e where c.""EmployCode"" = e.U_SYP_VCOD and c.""DistribId"" = d.""DistribId"" and d.""Cantidad"" <> 0  and " & _
" c.""ItemCode"" =  '" & wcodart & "' and d.""SedeCode"" = '" & wcodcia & "' and c.""Fecha"" >= TO_DATE('" & Format(LK_FECHA_DIA - 30, "dd/mm/yyyy") & "', 'dd/MM/yyyy') order by c.""Fecha"" desc"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DistribId
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!Fecha
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Format(X!cantdg, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = X!SedeCode
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = Format(X!cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Trim(X!SlpName)
  X.MoveNext
Loop
Screen.MousePointer = 0
GridHisto.Visible = True
DoEvents

pasapro:
End Sub


Sub MstDetalleTRANF(wcodart As String, wcodcia As String)
GridHisto.Cols = 6
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1000
GridHisto.ColWidth(1) = 1000
GridHisto.ColWidth(2) = 1000
GridHisto.ColWidth(3) = 900
GridHisto.ColWidth(4) = 1000
GridHisto.ColWidth(5) = 1200
GridHisto.TextMatrix(0, 0) = "FechaEmi"
GridHisto.TextMatrix(0, 1) = "SedeOrigen"
GridHisto.TextMatrix(0, 2) = "Doc.Num."
GridHisto.TextMatrix(0, 3) = "Cantidad Tranf."
GridHisto.TextMatrix(0, 4) = "CodUsuario"
GridHisto.TextMatrix(0, 5) = "Doc Ref."

GridHisto.RowHeight(0) = 300
pub_cadena = "select ""DocDate"", ""Location"", ""DocNum"", cantidad, user_code, TO_VARCHAR(U_SYP_GRASOC) nrog from B1H_CSPS.vwu_Abra_Transf_Pendientes where sede = '" & wcodcia & "' AND ""ItemCode"" = '" & wcodart & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = X!Location
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = X!docnum
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = X!USER_code
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Trim(X!nrog)
    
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

pub_cadena = "CALL B1H_CSPS.SYP_LlenarGrillaCompraItem_Temp ('" & Trim(wcodart) & "', '" & wcodcia & "')"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'echaOC                 FechaFact               CompraRef   FacturaRef  Factura/Compra                                                                                          Medida               Cantidad                                Moneda Cambio                                  Dscto                                   Proveedor                                                                                            Sede                                                                                                                                                                                                                                                             IdProd               IDSede

Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = Nulo_Valors(X!FechaFact)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Nulo_Valors(X!FacturaCompra)
    'GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Nulo_Valors(X!FacturaRef)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(X!cantidad, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = "" ' X!USER_code
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Trim(X!Proveedor)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = Trim(Nulo_Valors(X!CompraRef))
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
GridHisto.ColWidth(0) = 2500
GridHisto.ColWidth(1) = 2000
GridHisto.ColWidth(2) = 1000
GridHisto.ColWidth(3) = 1000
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
pub_cadena = "select TO_VARCHAR(""U_Frecuencia"") U_Frecuencia , TO_DECIMAL(""U_Promedio"", 13, 2) as U_Prod, TO_VARCHAR(""U_NroVecesVenta"") U_NroVecesVenta, TO_VARCHAR(u_fre_ant) u_fre_ant, U_PROM_ANT, u_dias_ant from B1H_CSPS.""@SYP_TABCOMPRAS"" where ""U_topg"" = '" & wcodcia & "' AND ""U_CodigoArticulo"" = '" & Trim(wcodart) & "'"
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
Dim wtoplcs As Currency
Dim sumdifere  As Currency
Dim wdias As String
wdias = Format(wValdias, "0")
Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents
GridHisto.Cols = 9
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 1000
GridHisto.ColWidth(1) = 650
If Loc_TipoAcceso <> 1 Then
    GridHisto.ColWidth(2) = 0
    GridHisto.ColWidth(3) = 0
Else
    If Loc_GrupoUser = 1 Then
        GridHisto.ColWidth(2) = 0
        GridHisto.ColWidth(3) = 0
    Else
        GridHisto.ColWidth(2) = 650
        GridHisto.ColWidth(3) = 650
    End If
End If
'GridHisto.ColWidth(2) = 650
'GridHisto.ColWidth(3) = 650
GridHisto.ColWidth(3) = 650
GridHisto.ColWidth(4) = 650
GridHisto.ColWidth(5) = 650
GridHisto.ColWidth(6) = 1300
GridHisto.ColWidth(7) = 1200
GridHisto.ColWidth(8) = 3000


GridHisto.TextMatrix(0, 0) = "FechaVta"

GridHisto.TextMatrix(0, 1) = "Cantidad"
GridHisto.TextMatrix(0, 2) = "%Utl"
GridHisto.TextMatrix(0, 3) = "S/.Utl"
GridHisto.TextMatrix(0, 4) = "LCS"
GridHisto.TextMatrix(0, 5) = "Dif"
GridHisto.TextMatrix(0, 6) = "Nro.Doc"
GridHisto.TextMatrix(0, 7) = "Ruc"
GridHisto.TextMatrix(0, 8) = "Nom. Cliente"


GridHisto.RowHeight(0) = 300
LblNroA.Caption = ""
wtoplcs = 0
pub_cadena = "select u_flag_fuera, U_PROM_ANT from B1H_CSPS.""@SYP_TABCOMPRAS"" where ""U_CodigoArticulo"" = '" & wcodart & "' and ""U_topg"" = '" & wcodcia & "'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
Else
 If X!U_flag_fuera = 0 Then
  LblNroA.Caption = "--"
 End If
 'Else
  LblNroA.Caption = Format(X!U_flag_fuera, "0")
  wtoplcs = Int(Val(X!U_PROM_ANT) / 1)
 'End If
End If

pub_cadena = "SELECT ""DocDate"", ""NumAtCard"", ""CardCode"", ""CardName"", ""Quantity"", " & _
"case when sum(LogOperaciones_3a.""LineTotal"") <> 0 then  (100- (sum(""StockPrice"" * ""Quantity"") * 100) / sum(LogOperaciones_3a.""LineTotal"")) else 0 end as Porc, " & _
"sum(""StockPrice"" * ""Quantity"") as Vcosto, sum(LogOperaciones_3a.""LineTotal"") As VPrecio " & _
"FROM B1H_CSPS.LogOperaciones_3a WHERE ""DocDate"" BETWEEN ADD_DAYS(CURRENT_DATE, -" & wdias & ") AND CURRENT_DATE AND ""ItemCode"" = '" & wcodart & "' AND ""Sede"" = '" & wcodcia & "' " & _
"GROUP BY ""DocDate"", ""NumAtCard"", ""CardCode"", ""CardName"", ""Quantity"" order by ""DocDate"" desc "

'pub_cadena = "SELECT DocDate,SUM(CASE WHEN U_SYP_MDTD='07' THEN Quantity * -1 ELSE Quantity END ) AS 'Quantity', " & _
'"count (DISTINCT NumAtCard) as nrodoc, count (DISTINCT CardCode) as DisCli, case when sum(LogOperaciones_3a.LineTotal) <> 0 then " & _
'" (100- (sum(StockPrice * Quantity  )  * 100) / sum(LogOperaciones_3a.LineTotal)) else  0 end as Porc , sum(StockPrice * Quantity ) as Vcosto ,  sum(LogOperaciones_3a.LineTotal) as VPrecio   FROM LogOperaciones_3a WHERE DocDate BETWEEN DATEADD(DAY,-" & wdias & ",GETDATE()) AND GETDATE() AND " & _
'"ItemCode= '" & wcodart & "' AND Sede= '" & wcodcia & "' GROUP BY  DocDate  "

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
sumdifere = 0
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.RowHeight(GridHisto.Rows - 1) = 285
    
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!DOCDATE
    
       
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Format(X!Quantity, "###,##0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Format(X!Porc, "0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(Val(X!VPrecio) - Val(X!Vcosto), "0.00")
    
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = Format(wtoplcs, "0")
    If Val(X!Quantity) - wtoplcs > 0 Then
      GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = Format(Val(X!Quantity) - wtoplcs, "0")
      GridHisto.Col = 5
      GridHisto.Row = GridHisto.Rows - 1
      GridHisto.CellForeColor = vbRed
    End If
    GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = X!numatcard
    GridHisto.TextMatrix(GridHisto.Rows - 1, 7) = X!cardcode
    GridHisto.TextMatrix(GridHisto.Rows - 1, 8) = Nulo_Valors(X!CardName)
    
    sumdifere = sumdifere + (Val(X!VPrecio) - Val(X!Vcosto))
  X.MoveNext
Loop
GridHisto.Rows = GridHisto.Rows + 1
GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = "S/. = "
GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = Format(sumdifere, "#,##0.00")

LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")
Screen.MousePointer = 0
GridHisto.Visible = True
DoEvents
If Loc_TipoAcceso <> 1 Then
    GridHisto.ColWidth(2) = 0
    GridHisto.ColWidth(3) = 0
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

pub_cadena = "Select LEFT(a.U_SYP_SEDE,2) AS Sede, a.""DocNum"", a.""DocDate"", a.""CardName"", a.""NumAtCard"", b.""ItemCode"", b.""OpenQty"", a.""DocTotal"" " & _
"from B1H_CSPS.OINV a INNER JOIN B1H_CSPS.INV1 b ON a.""DocEntry"" = b.""DocEntry"" INNER JOIN B1H_CSPS.OWHS al ON b.""WhsCode"" = al.""WhsCode"" where b.""ItemCode"" = '" & wcodart & "' and al.U_SYP_SEDE  = '" & wcodcia & "'  and " & _
"a.U_SYP_STATUS = 'V' and IFNULL(a.U_SYP_MDSD, '') <> '' and IFNULL(a.U_SYP_MDCD, '') <> '' AND a.U_SYP_MDTD in ('01','03','12') " & _
 "and a.""DocDate"" between ADD_DAYS(CURRENT_DATE, -90) AND CURRENT_DATE and a.""isIns"" = 'Y' and a.""InvntSttus"" = 'O' AND b.""OpenQty"" <> 0 "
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
pub_cadena = "select ""U_Frecuencia"", to_varchar(""U_Moneda"") as tPareto, ""U_NroVecesVenta"" from B1H_CSPS.""@SYP_TABCOMPRAS"" where ""U_topg"" = '" & wcodcia & "' AND ""U_CodigoArticulo"" = '" & Trim(wcodart) & "'"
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


xl.Workbooks.Open PUB_RUTAFP & "FotoProducto\LISTAFOTO.xlsx"
xl.Cells(2, 1) = PUB_EMPRESAFP & Now
fila = 4

If Cade = "1" Then
xl.Cells(1, 1) = "MERCADERIA CON QUIEBRE DE STOCK "
pub_cadena = "select distinct desse.""Nombre"", st.""ItemCode"", oitm.""ItemName"", (st.""Stock""/(to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) as quiebre from B1H_CSPS.Abra_Stock_Tipo_Almacen]  " & _
     "as st, B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm, ABRA_SEDES as desse where (desse.""Codigo"" = st.Sede) and oitm.""ItemCode"" = st.""ItemCode"" " & _
     "AND stprom.""U_Promedio"" > 0 and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO' " & _
     "and stprom.""U_Promedio"" <> 0 and case when((to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) > 0  " & _
     "then (st.""Stock"" /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) else 0 end <= " & PUB_IND_QUIEBRE & " " & Wre_filtro & " AND st.""U_Columna"" " & loc_lisCat & " ORDER BY (st.Stock / (to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) DESC "
ElseIf Cade = "2" Then
xl.Cells(1, 1) = "MERCADERIA CON SOBRE STOCK - TODAS LAS SEDES PRODUCTOS CON CATEGORIA " & loc_lisCat
pub_cadena = "select distinct desse.""Name"", st.""ItemCode"",oitm.""ItemName"",  (st.""Stock"" /(to_decimal(stprom.""U_Promedio"", 18,2)  /4))  as quiebre  , st.""Stock"", st.""AvgPrice"", st.""BWeight1"", stprom.""U_Frecuencia"" from B1H_CSPS.Abra_Stock_Tipo_Almacen " & _
     "as st , B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom  , B1H_CSPS.oitm , B1H_CSPS.ABRA_SEDES as desse   where (desse.""Code"" =  st.""Sede"") and  oitm.""ItemCode"" = st.""ItemCode"" " & _
     "and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.""Sede"" = stprom.""U_topg"" and st.U_SYP_TALM = 'LO'  " & _
     "and stprom.""U_Promedio"" <> 0 and case when ((to_decimal(stprom.""U_Promedio"",18,2) /4)) > 0  " & _
     "then (st.Stock /(to_decimal(stprom.""U_Promedio"",18,2)  /4)) else 0 end  >= 8 " & Wre_filtro & " AND st.""U_Columna"" " & loc_lisCat & "  ORDER BY  (st.Stock /(to_decimal( stprom.""U_Promedio"",18,2)  /4)) DESC "
 xl.Cells(4, 4) = "Sem. Vta"
 xl.Cells(4, 5) = "Stock Actual"
 xl.Cells(4, 6) = "Sobre Stock"
 xl.Cells(4, 7) = "En Valor"
 xl.Cells(4, 8) = "En TN"
 xl.Cells(4, 9) = "CATE"

ElseIf Cade = "3" Then
 xl.Cells(1, 1) = "MERCADERIA ALTA ROTACION "
 xl.Cells(4, 4) = "TIPO"
 xl.Cells(4, 5) = "N. VECES"
 xl.Cells(4, 6) = "PARETO"
 
 pub_cadena = "SELECT SEDE.""Name"", LISTA.U_CodigoArticulo, LISTA.""U_Descripcion"", LISTA.""U_Frecuencia"", LISTA.""U_NroVecesVenta"", LISTA.""U_Moneda"" FROM B1H_CSPS.""@SYP_TABCOMPRAS"" AS LISTA , B1H_CSPS.ABRA_SEDES AS SEDE where  SEDE.""Code"" =  LISTA.""U_topg"" ORDER BY SEDE.""Name"", LISTA.""U_NroVecesVenta"""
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
        xl.Cells(fila, 9) = Trim(X!U_Frecuencia)
        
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
pbh.Visible = True
pbh.Min = 0
pbh.Max = 1
pbh.Value = 1

DoEvents
GridHisto.ColWidth(0) = 1900
GridHisto.ColWidth(1) = 2000
GridHisto.ColWidth(2) = 500
GridHisto.ColWidth(3) = 500
GridHisto.ColWidth(4) = 700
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
pub_cadena = "select  oslp.""SlpName"", clas.""Name"", sum(CASE WHEN (st.StockNeto / TO_DECIMAL(stprom.""U_Promedio"" / 4, 18, 2)) >=0  AND ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4))) <=1.5 THEN 1 else 0 end)  AS Acu_Quiebre, sum(CASE WHEN  ((st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4))) > " & PUB_IND_QUIEBRE & "  THEN 1 else 0 end ) AS Acu_Resto from SAP_OWN_ADDONS.Abra_Stock_Tipo_Almacen as st , " & _
"  B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom, B1H_CSPS.oitm, B1H_CSPS.""@SYP_SUBDIVI"" clas, B1H_CSPS.oslp where (clas.""Code"" = oitm.U_SYP_SUBDIVI) and oitm.""ItemCode"" = st.""ItemCode"" " & _
"   and st.""ItemCode"" = stprom.""U_CodigoArticulo"" and (to_varchar(oslp.U_SYP_VCOD) = to_varchar(st.""U_Casilla"")) and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO'  and st.""U_Columna"" " & loc_lisCat & "  and stprom.""U_Promedio"" <> 0 and " & _
    " st.Sede  = '" & wcodcia & "' AND Case when((to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) > 0 then (st.StockNeto /(to_decimal(stprom.""U_Promedio"", 18, 2) / 4)) else 0 end >=0 AND oslp.U_SYP_SEDE = '99' group by oslp.""SlpName"", clas.""Name"" order by oslp.""SlpName"", clas.""Name"" "

Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If Not X.EOF Then
cqui = Trim(X!SlpName)
pbh.Min = 0
pbh.Max = X.RowCount
pbh.Value = 0

End If

Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    pbh.Value = pbh.Value + 1
    DoEvents
    
    If Trim(cqui) <> Trim(X!SlpName) Then
      cqui = Trim(X!SlpName)
      GridHisto.RowHeight(GridHisto.Rows - 1) = 150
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

pbh.Visible = False
LCant.Caption = Format(GridD1.TextMatrix(2, GridD1.Col), "#,##0.00")
LTN.Caption = Format((Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(22, GridD1.Col), "0.00"))) / 1000, "#,##0.00")
LValor.Caption = Format(Val(Format(GridD1.TextMatrix(2, GridD1.Col), "0.00")) * Val(Format(GridD1.TextMatrix(21, GridD1.Col), "0.00")), "#,##0.00")
GridHisto.Visible = True
DoEvents

Exit Sub
sigue:
End Sub

Public Sub ListaExcelQuiebre(wcia As String, wClase As String, wusu As String, wtodo As Integer, flaqconQ As Integer, todaCia As String)
Dim ps_penme As rdoResultset
Dim fila As Integer
Dim xl  As Object
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim WVALPROY As Currency
Dim WACUMUN As Currency
Screen.MousePointer = 13
DoEvents
If flaqconQ = 1 Then
   MsgBox "!!! ESTA MARCADO LA OPCION CHECK DE SOLO QUEBRADOS!!!", 48
End If

If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
If wtodo = 1 Then
    ws_whereclase = "  convert(char(40),oslp.SlpName) = '" & wusu & "' and clas.name = '" & wClase & "' and "
Else
    ws_whereclase = ""
End If
DoEvents
xl.Workbooks.Open PUB_RUTAFP & "FotoProducto\LISTAq.xlsx"
xl.Cells(2, 1) = PUB_EMPRESAFP & Now

fila = 4

If todaCia = "1" Then
 xl.Cells(1, 1) = "LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - ** TODAS LAS SEDES ** - CATEG: " & loc_lisCat
  wcia = "('06','05','04','03','14','13','07','11','09','12','10','99','90','02','08','01','16','17','18','20','21')"
  'xl.Workbooks.Columns("M:M").ColumnWidth = 2
  'xl.Workbooks.Columns("N:N").ColumnWidth = 1
     xl.Columns("M:M").ColumnWidth = 0
     xl.Columns("N:N").ColumnWidth = 0
Else
xl.Cells(1, 1) = "LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - " & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
wcia = "('" & wcia & "')"
End If

'xl.application.Visible = True

'pub_cadena = "select  oslp.SlpName, " & _
'"clas.Name, st.ItemCode , stprom.U_Descripcion , clas.Code, (Convert(Char(10), oslp.U_SYP_VCOD)) " & _
'",((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) as proy , st.StockNeto , st.AvgPrice , stprom.U_Frecuencia  "

pub_cadena = " select  convert(char(40),oslp.SlpName) SlpName , convert(char(20),clas.Name) Name ,   convert(char(20),st.ItemCode) ItemCode , " & _
  " convert(char(80),stprom.U_Descripcion) U_Descripcion ,   convert(char(10), clas.Code) Code ,    Convert(Char(10), oslp.U_SYP_VCOD) u_syp_vcod, " & _
  "  ((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) as proy  , st.StockNeto , st.AvgPrice ,  Convert(Char(10), stprom.U_Frecuencia) U_Frecuencia  ,  sds.name   Tienda " & _
" from B1H_CSPS.Abra_Stock_Tipo_Almacen  as st , " & _
"  B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom  ,  B1H_CSPS.oitm, B1H_CSPS.""@SYP_SUBDIVI"" clas , B1H_CSPS.oslp  , B1H_CSPS.ABRA_SEDES sds where  ( st.""Sede"" = sds.""Code"") AND " & _
  " (clas.Code = oitm.U_SYP_SUBDIVI )  and  (convert(char(10),oslp.U_SYP_VCOD) = convert(char(10),st.u_casilla)) and " & _
     "oitm.ItemCode = st.ItemCode    and st.ItemCode = stprom.U_CodigoArticulo    and st.Sede = stprom.U_topg and " & _
   " st.U_SYP_TALM = 'LO'  and st.U_Columna " & loc_lisCat & "  and stprom.U_Promedio <> 0  and " & ws_whereclase & " st.Sede  IN " & wcia & "  AND " & _
    "Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0     then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end " & _
    "   >=0  order by Case when((Convert(Numeric(18, 2), stprom.U_Promedio) / 4)) > 0       then (st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4)) else 0      end "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
WACUMUN = 0
TAvance.Visible = True
DoEvents
Do Until X.EOF
    If flaqconQ = 1 Then
        WVALPROY = Val(Nulo_Valor0(X!proy))
        If WVALPROY < PUB_IND_QUIEBRE Then
            'WVALPROY = WVALPROY * -1
         Else
            GoTo avanzaotropro
        End If
    End If
    fila = fila + 1
    TAvance.Text = X.AbsolutePosition & " / " & X.RowCount
    DoEvents
'    CADENOMBRE = Trim(X!ItemName)
 '   CADEARTI = Trim(X!ItemCode)
    xl.Cells(fila, 1) = Trim(X!SlpName)
    xl.Cells(fila, 2) = Trim(X!Name)
    xl.Cells(fila, 3) = Trim(X!Itemcode)
    xl.Cells(fila, 4) = Trim(X!U_Descripcion)
    WVALPROY = Val(Nulo_Valor0(X!proy))
    If WVALPROY < PUB_IND_QUIEBRE Then
    WVALPROY = WVALPROY * -1
    xl.Cells(fila, 5) = WVALPROY
    xl.Application.Cells(fila, 5).Font.ColorIndex = 5
    Else
    xl.Cells(fila, 5) = WVALPROY
    End If
    'xl.Cells(fila, 5) = WVALPROY
    xl.Cells(fila, 6) = Val(X!STOCKNETO)
    xl.Cells(fila, 7) = Format(Val(X!AVGPRICE) * Val(X!STOCKNETO), "0.00")
    xl.Cells(fila, 8) = Trim(X!U_Frecuencia)
    'If WVALPROY <= 0 Then
     pub_cadena = "SELECT  sum(cantidad) as cantiOC FROM B1H_CSPS.vwu_Abra_OC_Pendientes  where sede in " & wcia & "  AND itemcode = '" & Trim(X!Itemcode) & "'"
     Set ps_penme = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
     If Not ps_penme.EOF Then
        xl.Cells(fila, 15) = Nulo_Valor0(ps_penme!cantiOC)
     End If
    'End If
    pub_cadena = "select sum(cantidad) as cantiTr from B1H_CSPS.vwu_Abra_Transf_Pendientes  where sede in " & wcia & "  AND itemcode = '" & Trim(X!Itemcode) & "'"
    Set ps_penme = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
    If Not ps_penme.EOF Then
        xl.Cells(fila, 16) = Nulo_Valor0(ps_penme!cantiTr)
    End If
    'xl.application.Visible = True
    xl.Cells(fila, 17) = Trim(X!Tienda)
    
    If Val(xl.Cells(fila, 5)) > 8 Then
    xl.Cells(fila, 9) = Val(xl.Cells(fila, 6)) / Val(xl.Cells(fila, 5))
    xl.Cells(fila, 10) = Val(xl.Cells(fila, 7)) / Val(xl.Cells(fila, 6))
    xl.Cells(fila, 11) = Val(xl.Cells(fila, 5)) - 8
    xl.Cells(fila, 12) = Val(xl.Cells(fila, 9)) * Val(xl.Cells(fila, 11))
    xl.Cells(fila, 13) = Val(xl.Cells(fila, 10)) * Val(xl.Cells(fila, 12))
    WACUMUN = WACUMUN + Val(xl.Cells(fila, 13))
    xl.Cells(fila, 14) = Val(xl.Cells(fila, 12)) * 100 / Val(xl.Cells(fila, 6))
    
   
    End If
avanzaotropro:
    X.MoveNext
Loop
TAvance.Visible = False
DoEvents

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



Public Sub MostrarFiltroFP()
On Error GoTo sale
CmdActualizar.Enabled = False
LK_CODCIA = "01"
Dim wcap_prom As Currency
Dim wiPareto As String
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
Dim wsstock1  As Currency
If Trim(t_codigo.Text) = "" Then
  CmdActualizar.Enabled = True
  Exit Sub
End If
CheInd.Value = 0
GridHisto.Visible = False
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
' GridCabeD1 ' limpiar
Print GridD1.TextMatrix(2, 0)
GridD1.Tag = "X"
If WDirecto = "D" Then

Else
LimpiaGrid
GridD1.Visible = False
End If
DoEvents
Screen.MousePointer = 13

codCia = ""
pb.Visible = True
DoEvents
pb.Min = 0
pb.Max = 27
pb.Value = 0

If WDirecto = "D" Then GoTo Part01
'GridD1.Visible = True
For i = 1 To 27
  pb.Value = pb.Value + 1
  If Val(GridD1.TextMatrix(i, 0)) = 0 Then GoTo avaotro
  If Val(GridD1.TextMatrix(i, 0)) = -1 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
           If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
           
Part01:
            If WDirecto = "D" Then
            iCia = wDirectoCOL
            i = 2 'wDirectoCOL
            End If
            
            codCia = GridD1.TextMatrix(0, iCia)
            pub_cadena = "select  STOCK, ""AvgPrice"", ""BWeight1"",  to_varchar(IFNULL(""U_Columna"", '')) AS TIPOP, TO_VARCHAR(u_syp_talm) AS u_syp_talm, TO_VARCHAR(sede) AS  sede, TO_VARCHAR(""ItemCode"") AS itemcode from B1H_CSPS.Abra_Stock_Tipo_Almacen where ""ItemCode"" = '" & Trim(t_codigo.Text) & "' AND Sede = '" & codCia & "' and u_syp_talm = 'LO'"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            
            'pub_cadena = "SELECT sum(d.""Quantity"") cant FROM B1H_CSPS.ODRF o INNER JOIN B1H_CSPS.DRF1 d ON o.""DocEntry"" = d.""DocEntry"" INNER JOIN B1H_CSPS.OWHS o2 ON D.""WhsCode"" = o2.""WhsCode"" WHERE o.""DocStatus"" = 'O' and o.""ObjType"" = 67 AND o.""U_ValidaStock"" = '1' AND o2.U_SYP_TALM='LO' AND o2.U_SYP_SEDE='" & codCia & "' AND d.""ItemCode"" = '" & Trim(t_codigo.Text) & "'"
            pub_cadena = "SELECT sum(d.""Quantity"") cant FROM B1H_CSPS.ODRF o INNER JOIN B1H_CSPS.DRF1 d ON o.""DocEntry"" = d.""DocEntry"" INNER JOIN B1H_CSPS.OWHS o2 ON D.""WhsCode"" = o2.""WhsCode"" WHERE o.""DocStatus"" = 'O' and o.""ObjType"" = 67 AND o2.U_SYP_TALM='LO' AND o2.U_SYP_SEDE='" & codCia & "' AND d.""ItemCode"" = '" & Trim(t_codigo.Text) & "'"
            Set X2 = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            wsstock = 0
            If Not X2.EOF Then
                wsstock1 = Nulo_Valor0(X2!CANT)
            End If
            
            'If X.EOF Then Stop
            If Not X.EOF Then
              wsstock = (Val(X!STOCK) - wsstock1) - Int(Val(X!STOCK))
              If wsstock <> 0 Then
                  If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(X!STOCK, "###,###.00") Else GridD1.TextMatrix(i, iCia) = "-"
              Else
                   If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(X!STOCK, "###,###") Else GridD1.TextMatrix(i, iCia) = "-"
              End If
              
              GridD1.TextMatrix(21, iCia) = Format(Nulo_Valor0(X!AVGPRICE), "0.0000")
              GridD1.TextMatrix(22, iCia) = Format(Nulo_Valor0(X!BWeight1), "0.0000")
              GridD1.TextMatrix(26, iCia) = (Trim(Nulo_Valors(X!TIPOP)))
              GridD1.TextMatrix(28, iCia) = Trim(Nulo_Valors(X!U_SYP_TALM)) & "-" & Trim(Nulo_Valors(X!sede)) & "-" & Trim(Nulo_Valors(X!Itemcode))
              
              'GridD1.TextMatrix(21, iCia) = Format(Nulo_Valor0(X!AVGPRICE), "0.0000")
              'GridD1.TextMatrix(22, iCia) = Format(Nulo_Valor0(X!BWeight1), "0.0000")
              'GridD1.TextMatrix(26, iCia) = (Trim(Nulo_Valors(X!TIPOP)))
              'GridD1.TextMatrix(28, iCia) = Trim(Nulo_Valors(X!u_syp_talm)) & "-" & Trim(Nulo_Valors(X!sede)) & "-" & Trim(Nulo_Valors(X!Itemcode))
            End If
            
            GridD1.Col = iCia
            GridD1.Row = i
            GridD1.CellFontBold = True
            If WDirecto = "D" Then GoTo Salir_Part01
           End If
        End If
      Next iCia
  End If

Salir_Part01:

If WDirecto = "D" Then GoTo Part02
'GridD1.Visible = False
  If Val(GridD1.TextMatrix(i, 0)) = 1 Then ' Facturas de Reserva.
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part02:
            If WDirecto = "D" Then
             iCia = wDirectoCOL
             i = 3
            End If
          
            codCia = GridD1.TextMatrix(0, iCia)
            pub_cadena = "Select Sum(b.""OpenQty"") as stock from B1H_CSPS.OINV a INNER JOIN B1H_CSPS.INV1 b ON a.""DocEntry"" = b.""DocEntry"" INNER JOIN B1H_CSPS.NNM1 t3 ON t3.""Series"" = a.""Series"" INNER JOIN B1H_CSPS.OWHS al ON b.""WhsCode"" = al.""WhsCode"" " & _
            " where b.""ItemCode"" = '" & Trim(t_codigo.Text) & "' and al.U_SYP_SEDE  = '" & codCia & "' and a.U_SYP_STATUS = 'V' " & _
            "AND IFNULL(a.U_SYP_MDCD, '') <> '' " & _
            " AND IFNULL(a.U_SYP_MDSD, '') <> '' " & _
            " AND a.U_SYP_MDTD in ('01','03','12') and a.""DocDate"" between ADD_DAYS(CURRENT_DATE, -90) AND CURRENT_DATE and a.""isIns"" = 'Y' and a.""InvntSttus"" = 'O' AND b.""OpenQty"" <> 0"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              wsstock = Val(Nulo_Valor0(X!STOCK))
              If Val(wsstock) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(wsstock, "###,###") Else GridD1.TextMatrix(i, iCia) = "-"
            End If
            If WDirecto = "D" Then GoTo Salir_Part02
        End If
        End If
      Next iCia
  End If
  
Salir_Part02:
If WDirecto = "D" Then GoTo Part03

  If Val(GridD1.TextMatrix(i, 0)) = 2 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part03:
            If WDirecto = "D" Then
             iCia = wDirectoCOL
             i = 4 ' wDirectoCOL
            End If
            
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
            GoSub VERCIA
            pub_cadena = " select st.Stock, a.""MinStock"" from B1H_CSPS.Abra_Stock_Tipo_Almacen st, B1H_CSPS.OITW a  where  st.""ItemCode"" = a.""ItemCode"" and st.""ItemCode"" = '" & Trim(t_codigo.Text) & "' AND ST.Sede = '" & codCia & "'   and ST.U_SYP_TALM  = 'CO' AND A.""WhsCode"" =  '" & WS_CIAALM & "'"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              wsstock = Val(X!STOCK) - Int(Val(X!STOCK))
              If wsstock <> 0 Then
                  If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(X!STOCK, "###,###.00") Else GridD1.TextMatrix(i, iCia) = "-"
              Else
                   If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(X!STOCK, "###,###") Else GridD1.TextMatrix(i, iCia) = "-"
              End If
              'If Val(X!MinStock) <> 0 Then GridD1.TextMatrix(6, iCia) = Format(X!MinStock, "###,###") Else GridD1.TextMatrix(6, iCia) = "-"
            End If
            If WDirecto = "D" Then GoTo Salir_Part03
        End If
        End If
      Next iCia
  End If
  
Salir_Part03:
If WDirecto = "D" Then GoTo Part04

  If Val(GridD1.TextMatrix(i, 0)) = 6 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part04:
            If WDirecto = "D" Then
             iCia = wDirectoCOL
             i = 9 'wDirectoCOL
            End If
            
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
            
            'If codCia = "21" Then Stop
            
            GoSub VERCIA
            pub_cadena = "SELECT TO_VARCHAR(""U_Frecuencia"") U_Frecuencia, TO_VARCHAR(""U_NroVecesVenta"") AS NROVF, TO_VARCHAR(""U_Moneda"") AS iPareto, TO_VARCHAR(U_flag_fuera) u_flag_fuera , TO_VARCHAR(""U_Promedio"") AS PROMD, U_PROM_ANT, TO_VARCHAR(""U_paretoTN"") as uparetoTN FROM B1H_CSPS.""@SYP_TABCOMPRAS"" WHERE ""U_CodigoArticulo"" = '" & Trim(t_codigo.Text) & "' AND ""U_Almacen"" = '" & WS_CIACONTABLE & "'"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              If (Val(X!PROMD)) <> 0 Then GridD1.TextMatrix(8, iCia) = Format(Val(X!PROMD) / 4, "###,##0.00") Else GridD1.TextMatrix(8, iCia) = "-"
            End If
            If Not X.EOF Then
              If (Val(X!PROMD)) <> 0 Then GridD1.TextMatrix(7, iCia) = Format(Val(X!PROMD), "###,###") Else GridD1.TextMatrix(7, iCia) = "-"
              WPORQ = 0
              If Val(X!U_PROM_ANT) <> 0 Then WPORQ = (Val(X!PROMD) * 100 / Val(X!U_PROM_ANT)) - 100
              GridD1.TextMatrix(19, iCia) = Format(WPORQ, "0.00")
              If WPORQ < 0 Then
                GridD1.Col = iCia
                GridD1.Row = 19
                GridD1.CellForeColor = vbRed
              End If
            End If
            wstock = Val(Format(GridD1.TextMatrix(2, iCia), "0.00"))
            wstsem = Val(Format(GridD1.TextMatrix(8, iCia), "0.00"))
            wcap_prom = Val(Format(GridD1.TextMatrix(7, iCia), "0.00"))
            If Val(GridD1.TextMatrix(8, iCia)) <> 0 Then GridD1.TextMatrix(i, iCia) = Format((wstock / wstsem), "0") Else GridD1.TextMatrix(i, iCia) = "-"
            
            'If Val(X!MinStock) <> 0 Then GridD1.TextMatrix(6, iCia) = Format(X!MinStock, "###,###") Else GridD1.TextMatrix(6, iCia) = "-"
            
            If Val(4) <> 0 Then GridD1.TextMatrix(6, iCia) = Format((wcap_prom / 4), "###,###") Else GridD1.TextMatrix(6, iCia) = "-"
            
            
            GridD1.Col = iCia
            GridD1.Row = i
            GridD1.CellFontBold = True
            If Val(GridD1.TextMatrix(i, iCia)) >= 0 And Val(GridD1.TextMatrix(i, iCia)) <= PUB_IND_QUIEBRE Then
              GridD1.Col = iCia
              GridD1.Row = i
              GridD1.CellForeColor = vbRed
            End If
            If Not X.EOF Then
              If (Val(X!NROVF)) <> 0 Then GridD1.TextMatrix(11, iCia) = Format(Val(X!NROVF), "###,###") Else GridD1.TextMatrix(11, iCia) = "-"
              GridD1.Row = 11
              GridD1.Col = iCia
              GridD1.CellAlignment = 3
              If X!U_flag_fuera <> 0 Then
                If (Val(X!NROVF)) <> 0 Then GridD1.TextMatrix(11, iCia) = Format(Val(X!NROVF), "###,###") & "(" & Trim(X!U_flag_fuera) & ")"
              Else
              End If
              GridD1.TextMatrix(23, iCia) = Trim(X!iPareto) & "/" & Trim(Trim(X!uparetoTN))
              GridD1.TextMatrix(10, iCia) = Trim(X!U_Frecuencia) & " / " & GridD1.TextMatrix(26, iCia) & ""   ' muestra frecuencia y tipode  prductos
              GridD1.Row = 10
              GridD1.Col = iCia
              GridD1.CellAlignment = 3
            End If
            
            pub_cadena = "select (STOCK + (select IFNULL(SUM(SC),0) from B1H_CSPS.vwu_TransferenciasDesdeCD where ItemCode = '" & Trim(t_codigo.Text) & "' AND ""WhsCode"" = '" & WS_CIAALM & "')) STOCK, ""AvgPrice"", ""BWeight1"",  to_varchar(IFNULL(""U_Columna"", '')) AS TIPOP, TO_VARCHAR(u_syp_talm) AS u_syp_talm, TO_VARCHAR(sede) AS  sede, TO_VARCHAR(""ItemCode"") AS itemcode from B1H_CSPS.Abra_Stock_Tipo_Almacen where ""ItemCode"" = '" & Trim(t_codigo.Text) & "' AND Sede = '" & codCia & "' and u_syp_talm = 'LO'"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              wsstock = Val(X!STOCK) - Int(Val(X!STOCK))
              If wsstock <> 0 Then
                  If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(6, iCia) = Format(X!STOCK, "###,###.00") Else GridD1.TextMatrix(i, iCia) = "-"
              Else
                   If Val(X!STOCK) <> 0 Then GridD1.TextMatrix(6, iCia) = Format(X!STOCK, "###,###") Else GridD1.TextMatrix(i, iCia) = "-"
              End If
              'If Val(X!MinStock) <> 0 Then GridD1.TextMatrix(6, iCia) = Format(X!MinStock, "###,###") Else GridD1.TextMatrix(6, iCia) = "-"
            End If
            
        End If
        End If
      If WDirecto = "D" Then GoTo Salir_Part04
      Next iCia
  End If
  
Salir_Part04:

If WDirecto = "D" Then GoTo Part05
  
  If Val(GridD1.TextMatrix(i, 0)) = 9 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part05:
            If WDirecto = "D" Then
             iCia = wDirectoCOL
             i = 12 'wDirectoCOL
            End If

            codCia = GridD1.TextMatrix(0, iCia)
            wstock = Val(Format(GridD1.TextMatrix(2, iCia), "0.00"))
            wstsem = Val(Format(GridD1.TextMatrix(8, iCia), "0.00"))
 '           If Val(GridD1.TextMatrix(8, iCia)) <> 0 Then
'                GridD1.TextMatrix(i, iCia) = Format((wstock / wstsem), "0.00")
  '          Else
                GridD1.TextMatrix(i, iCia) = "-"
   '         End If
            
              If Val(GridD1.TextMatrix(i, iCia)) >= 0 And Val(GridD1.TextMatrix(i, iCia)) >= 8 Then
                GridD1.Col = iCia
                GridD1.Row = 9 'i ' marca el superpor a 8 semans de stock en Azul
                GridD1.CellForeColor = vbBlue
              Else
                GridD1.TextMatrix(i, iCia) = "-"
              End If
            
         End If
         End If
         If WDirecto = "D" Then GoTo Salir_Part05
      Next iCia
  End If
Salir_Part05:

If WDirecto = "D" Then
    i = 14
End If

  
  If Val(GridD1.TextMatrix(i, 0)) = 10 Then
  
  If Loc_TipoAcceso <> 1 Then
        GridD1.RowHeight(i) = 0
  Else
    If WDirecto = "D" Then GoTo Part06
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part06:
            If WDirecto = "D" Then
             iCia = wDirectoCOL
             i = 14 'wDirectoCOL
            End If
            
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
            ' TRANSFERENCIAS QUE ESTAN POR CONFIRMAR PARA SALIDA A TIENDA
            pub_cadena = "select SUM(CANTIDAD) AS CantReq from B1H_CSPS.vwu_Abra_Transf_Pendientes WHERE sede = '" & codCia & "' and ""ItemCode"" = '" & Trim(t_codigo.Text) & "' AND U_SYP_GRASOC = '' "
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            'MsgBox codCia
            If Not X.EOF Then
              wsstock = Nulo_Valor0(X!CantReq)
              If (Val(wsstock)) <> 0 Then
                    GridD1.TextMatrix(i, iCia) = Format(Val(wsstock), "###,###")
                    GridD1.Col = iCia
                    GridD1.Row = i
                    GridD1.CellForeColor = RGB(180, 0, 0) ' vbRed
                    GridD1.CellFontBold = True
              Else
                    GridD1.TextMatrix(i, iCia) = "-"
              End If
            End If
        End If
        End If
        If WDirecto = "D" Then GoTo Salir_Part06
      Next iCia
  End If
  End If
Salir_Part06:

If WDirecto = "D" Then GoTo Part07
  
  If Val(GridD1.TextMatrix(i, 0)) = 11 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part07:
            If WDirecto = "D" Then
             iCia = wDirectoCOL
             i = 16 'wDirectoCOL
            End If
           
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
            If Loc_TipoAcceso <> 1 Then
                pub_cadena = "select  SUM(cantidad) as cantOC from B1H_CSPS.vwu_Abra_OC_Pendientes where sede = '" & codCia & "' and ""ItemCode"" = '" & Trim(t_codigo.Text) & "' and ""CardCode"" <> 'P09915440041' "
            Else
                If Loc_GrupoUser = 1 Then
                    pub_cadena = "select  SUM(cantidad) as cantOC from B1H_CSPS.vwu_Abra_OC_Pendientes where sede = '" & codCia & "' and ""ItemCode"" = '" & Trim(t_codigo.Text) & "' and ""CardCode"" <> 'P09915440041' "
                Else
                    pub_cadena = "select  SUM(cantidad) as cantOC from B1H_CSPS.vwu_Abra_OC_Pendientes where sede = '" & codCia & "' and ""ItemCode"" = '" & Trim(t_codigo.Text) & "' "
                End If
            End If
            'pub_cadena = "select  SUM(cantidad) as cantOC from vwu_Abra_OC_Pendientes where sede = '" & codCia & "' and itemcode = '" & Trim(t_codigo.Text) & "' "
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              wsstock = Nulo_Valor0(X!cantOC)
              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(Val(wsstock), "###,###") Else GridD1.TextMatrix(i, iCia) = "-"
            End If
        End If
        End If
        If WDirecto = "D" Then GoTo Salir_Part07
      Next iCia
  End If
Salir_Part07:

If WDirecto = "D" Then GoTo Part08

  If Val(GridD1.TextMatrix(i, 0)) = 12 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part08:
            If WDirecto = "D" Then
              iCia = wDirectoCOL
              i = 16 'wDirectoCOL
            End If
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
            ' TRANSFERENCIAS QUE YA ESTAN CONFIRMADAS
            pub_cadena = "select SUM(CANTIDAD) AS CANTTRNS from B1H_CSPS.vwu_Abra_Transf_Pendientes WHERE sede = '" & codCia & "' and ""ItemCode"" = '" & Trim(t_codigo.Text) & "' AND U_SYP_GRASOC <> ''  "
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              wsstock = Nulo_Valor0(X!CANTTRNS)
              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(Val(wsstock), "###,###") Else GridD1.TextMatrix(i, iCia) = "-"
            End If
        End If
        End If
        If WDirecto = "D" Then GoTo Salir_Part08
      Next iCia
  End If
Salir_Part08:
If WDirecto = "D" Then GoTo Part09

  If Val(GridD1.TextMatrix(i, 0)) = 14 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part09:
            If WDirecto = "D" Then
              iCia = wDirectoCOL
              i = 20 'wDirectoCOL
            End If
            
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
           
            pub_cadena = "select  c.""DistribId"", e.""SlpName"",  c.""Fecha"", c.""ItemCode"", c.""Cantidad"" cantGlobal, d.""SedeCode"", d.""Cantidad"" as cantpar " & _
            "from B1H_CSPS.Distrib c, B1H_CSPS.DistribDet d , B1H_CSPS.oslp e where c.""EmployCode"" = e.U_SYP_VCOD and  c.""DistribId"" = d.""DistribId"" and d.""Cantidad"" <> 0  and  " & _
            " c.""ItemCode"" = '" & Trim(t_codigo.Text) & "'  and d.""SedeCode"" = '" & codCia & "'  and c.""Fecha"" >= to_date('" & Format(LK_FECHA_DIA - 30, "dd/mm/yyyy") & "', 'dd/MM/yyyy') order by c.""Fecha"" desc"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If X.EOF Then
            Else
              wsstock = Nulo_Valor0(X!cantpar)
              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(i, iCia) = "--"
            End If
        End If
        End If
         If WDirecto = "D" Then GoTo Salir_Part09
      Next iCia
  End If
Salir_Part09:
If WDirecto = "D" Then GoTo Part10

  If Val(GridD1.TextMatrix(i, 0)) = 33 And CheInd.Value = 1 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part10:
            If WDirecto = "D" Then
              iCia = wDirectoCOL
              i = 25 'wDirectoCOL
            End If
            
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
         pub_cadena = "select sum(CASE WHEN ((st.StockNeto /(TO_DECIMAL(stprom.""U_Promedio"", 18, 2)  /4))) <= " & PUB_IND_QUIEBRE & " THEN 1 else 0 end)  AS Acu_Quiebre ," & _
        " sum(CASE WHEN ((st.StockNeto /(TO_DECIMAL(stprom.""U_Promedio"", 18, 2)  /4))) > " & PUB_IND_QUIEBRE & " THEN 1 else 0 end ) AS Acu_Resto  from B1H_CSPS.Abra_Stock_Tipo_Almacen  as st , B1H_CSPS.""@SYP_TABCOMPRAS"" as stprom   " & _
         "  where st.""ItemCode"" = stprom.""U_CodigoArticulo"" and st.Sede = stprom.""U_topg"" and st.U_SYP_TALM = 'LO'  and st.""U_Columna"" " & loc_lisCat & " " & _
        " and stprom.""U_Promedio"" <> 0 and  st.Sede  = '" & codCia & "' AND    Case when((TO_DECIMAL(stprom.""U_Promedio"", 18, 2) / 4)) > 0     then (st.StockNeto /(TO_DECIMAL(stprom.""U_Promedio"", 18, 2)  /4)) else 0 end  >=0"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              wsstock = 0
              If (Nulo_Valor0(X!Acu_Quiebre) + Nulo_Valor0(X!Acu_Resto)) <> 0 Then
               wsstock = Nulo_Valor0(X!Acu_Resto) * 100 / (Nulo_Valor0(X!Acu_Quiebre) + Nulo_Valor0(X!Acu_Resto))
              End If
              If (Val(wsstock)) <> 0 Then GridD1.TextMatrix(i, iCia) = Format(Val(wsstock), "###.00") Else GridD1.TextMatrix(i, iCia) = "-"
               If Val(wsstock) < 90 Then
                GridD1.Row = i
                GridD1.Col = iCia
                GridD1.CellForeColor = vbRed
                End If
            End If
           End If
        End If
        If WDirecto = "D" Then GoTo Salir_Part10
      Next iCia
  End If
Salir_Part10:

If WDirecto = "D" Then GoTo Part11

  If Val(GridD1.TextMatrix(i, 0)) = 30 Then  ' semaforizacion
      For iCia = 1 To GridD1.Cols - 1
'      Print GridD1.TextMatrix(0, iCia)
Part11:
            If WDirecto = "D" Then
              iCia = wDirectoCOL
              i = 18 'wDirectoCOL
            End If


        If Val(GridD1.TextMatrix(0, iCia)) <> 0 And Val(GridD1.TextMatrix(11, iCia)) <> 0 And Val(GridD1.TextMatrix(7, iCia)) <> 0 Then
          If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "0" Then
          GoTo pasaciadema
        End If
          wstock = Val(Format(GridD1.TextMatrix(2, iCia), "0.00")) - Val(Format(GridD1.TextMatrix(3, iCia), "0.00")) + Val(Format(GridD1.TextMatrix(4, iCia), "0.00")) + Val(Format(GridD1.TextMatrix(16, iCia), "0.00")) + Val(Format(GridD1.TextMatrix(17, iCia), "0.00"))
          wstsem = Val(Format(GridD1.TextMatrix(7, iCia), "0.00"))
          If wstsem <> 0 Then
            wPorSem = (wstock * 100) / wstsem
          Else
            wPorSem = 0
          End If
          
          wiPareto = GridD1.TextMatrix(23, iCia)
          
        '  newPareto = Format(GridD1.TextMatrix(23, iCia), "0") & "/" & Format(GridD1.TextMatrix(23, iCia), "0")
          
          wPorSem = wPorSem * 3
          wPorFre = Val(Format(GridD1.TextMatrix(11, iCia), "0.00")) * 1
          
          wResul = (wPorSem + wPorFre) / 4
          wIndSemaf = 0
          If wResul < 0 Then
            ' critico
            wIndSemaf = -1
          End If
          If wResul >= 0 And wResul <= 44.75 Then
            ' critico
            wIndSemaf = 1
          ElseIf wResul >= 44.76 And wResul <= 77.25 Then
            ' Risgo
            wIndSemaf = 2
          ElseIf wResul >= 77.26 And wResul <= 120 Then
            ' Aceptable
            wIndSemaf = 3
          ElseIf wResul >= 120.01 Then
            ' Muy Aceptable
            wIndSemaf = 4
          End If
          
          If Left(wiPareto, 2) = "30" Then ' variable pareto si rep el 20 de la ganancia
              If wIndSemaf = 1 Or wIndSemaf = 2 Then
                  wIndSemaf = 1
              End If
          End If
            codCia = GridD1.TextMatrix(0, iCia)
            GridD1.Row = i
            GridD1.Col = iCia
            GridD1.CellAlignment = 4
            If wIndSemaf = -1 Then
              GridD1.Text = wiPareto
            End If
            If wIndSemaf = 0 Then
            Else
            GridD1.Text = wiPareto
            End If
            If wIndSemaf = 1 Then
              'GridD1.CellForeColor = vbRed '
              GridD1.CellBackColor = RGB(180, 0, 0) ' vbRed
              GridD1.CellForeColor = vbWhite
            ElseIf wIndSemaf = 2 Then
              'GridD1.CellForeColor = vbYellow
              GridD1.CellBackColor = vbYellow
            ElseIf wIndSemaf = 3 Then
              'GridD1.CellForeColor = vbGreen
              GridD1.CellBackColor = RGB(0, 200, 0) 'vbGreen
            ElseIf wIndSemaf = 4 Then
             'GridD1.CellForeColor = vbBlue
             GridD1.CellBackColor = RGB(0, 0, 150) ' vbBlue
             GridD1.CellForeColor = vbWhite
            ElseIf wIndSemaf = -1 Then
             'GridD1.CellForeColor = vbBlue
             GridD1.CellBackColor = RGB(180, 0, 0)
             GridD1.CellForeColor = vbWhite
             GridD1.Text = wiPareto & " ???"
            Else
             
            End If
            
        End If
        
pasaciadema:
     If WDirecto = "D" Then GoTo Salir_Part11
      Next iCia
  End If
  
Salir_Part11:

If WDirecto = "D" Then GoTo Part12

  
  If Val(GridD1.TextMatrix(i, 0)) = 34 Then
      For iCia = 1 To GridD1.Cols - 1
        If Val(GridD1.TextMatrix(0, iCia)) <> 0 Then
        If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, iCia)))) = "1" Then
Part12:
            If WDirecto = "D" Then
              iCia = wDirectoCOL
              i = 27 'wDirectoCOL
            End If
            codCia = GridD1.TextMatrix(0, iCia)
            LK_CODCIA_ASOC = codCia
            GoSub VERCIA
            pub_cadena = "SELECT TO_CHAR(""U_Transportista"") AS cBloqueoOC FROM B1H_CSPS.""@SYP_TABCOMPRAS"" WHERE ""U_CodigoArticulo"" = '" & Trim(t_codigo.Text) & "' AND ""U_Almacen"" = '" & WS_CIACONTABLE & "'"
            Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
            If Not X.EOF Then
              GridD1.Row = i
              GridD1.Col = iCia
               If X!cBloqueoOC = "1" Then
                GridD1.TextMatrix(i, iCia) = "Bloq/OC"
                GridD1.CellBackColor = RGB(180, 0, 0) ' vbRed
                GridD1.CellForeColor = vbWhite
               Else
                GridD1.TextMatrix(i, iCia) = "Libre"
               End If
              GridD1.CellAlignment = 3
            End If
        End If
        End If
        If WDirecto = "D" Then GoTo Salir_Part12
      Next iCia
  End If
  
avaotro:
Next i
Salir_Part12:
'If WDirecto = "D" Then ' temporal
'WDirecto = ""
'GoTo Fin_Todo
'End If




Fin_Todo:
pb.Visible = False
DoEvents
Screen.MousePointer = 0
GridD1.Visible = True
CmdActualizar.Enabled = True
GridHisto.Visible = True
GridD1.Row = 1
GridD1.Col = 1
FramCabe.Visible = False
GridD1.SetFocus
DoEvents

Exit Sub
VERCIA:
WS_CIAALM = ""
WS_CIACONTABLE = ""

If LK_CODCIA_ASOC = "01" Then
'  If PUB_DSN_LOCAL = "DSN_SAP_SELVA" Then
'    WS_CIAALM = "EL01"
'    WS_CIACONTABLE = "EC01"
'  Else
    WS_CIAALM = "TL01"
    WS_CIACONTABLE = "TC01"
  ' End If
   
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
WS_CIAALM = "AL01"
WS_CIACONTABLE = "AC01"
ElseIf LK_CODCIA_ASOC = "09" Then
WS_CIAALM = "VL09"
WS_CIACONTABLE = "VC09"
ElseIf LK_CODCIA_ASOC = "10" Then
WS_CIAALM = "LM1L"
WS_CIACONTABLE = "LM1C"
ElseIf LK_CODCIA_ASOC = "11" Then
WS_CIAALM = "ZL11"
WS_CIACONTABLE = "ZC11"
ElseIf LK_CODCIA_ASOC = "13" Then
WS_CIAALM = "OL13"
WS_CIACONTABLE = "OC13"
ElseIf LK_CODCIA_ASOC = "14" Then
WS_CIAALM = "UL14"
WS_CIACONTABLE = "UC14"
ElseIf LK_CODCIA_ASOC = "15" Then
WS_CIAALM = "ML15"
WS_CIACONTABLE = "MC15"
ElseIf LK_CODCIA_ASOC = "16" Then
 WS_CIAALM = "SL16"
 WS_CIACONTABLE = "SC16"
ElseIf LK_CODCIA_ASOC = "17" Then
 WS_CIAALM = "DL17"
 WS_CIACONTABLE = "DC17"
ElseIf LK_CODCIA_ASOC = "18" Then
 WS_CIAALM = "NL18"
 WS_CIACONTABLE = "NC18"
ElseIf LK_CODCIA_ASOC = "19" Then
 WS_CIAALM = "FL19"
 WS_CIACONTABLE = "FC19"
ElseIf LK_CODCIA_ASOC = "20" Then
 WS_CIAALM = "GL20"
 WS_CIACONTABLE = "GC20"
ElseIf LK_CODCIA_ASOC = "21" Then
 WS_CIAALM = "KL21"
 WS_CIACONTABLE = "KC21"
ElseIf LK_CODCIA_ASOC = "23" Then
 WS_CIAALM = "SJL23"
 WS_CIACONTABLE = "SJC23"
ElseIf LK_CODCIA_ASOC = "24" Then
 WS_CIAALM = "TBL24"
 WS_CIACONTABLE = "TBC24"
 ElseIf LK_CODCIA_ASOC = "26" Then
 WS_CIAALM = "SJL26"
 WS_CIACONTABLE = "SJC26"
ElseIf LK_CODCIA_ASOC = "25" Then
 WS_CIAALM = "ICL25"
 WS_CIACONTABLE = "ICC25"
 ElseIf LK_CODCIA_ASOC = "27" Then
 WS_CIAALM = "STL27"
 WS_CIACONTABLE = "STC27"
 ElseIf LK_CODCIA_ASOC = "28" Then
 WS_CIAALM = "VL28"
 WS_CIACONTABLE = "VC28"
 ElseIf LK_CODCIA_ASOC = "29" Then
 WS_CIAALM = "CRL29"
 WS_CIACONTABLE = "CRC29"
ElseIf LK_CODCIA_ASOC = "30" Then
 WS_CIAALM = "CZL30"
 WS_CIACONTABLE = "CZC30"
ElseIf LK_CODCIA_ASOC = "31" Then
 WS_CIAALM = "LRL31"
 WS_CIACONTABLE = "LRC31"
ElseIf LK_CODCIA_ASOC = "32" Then
 WS_CIAALM = "SLL32"
 WS_CIACONTABLE = "SLC32"
ElseIf LK_CODCIA_ASOC = "33" Then
 WS_CIAALM = "TBL33"
 WS_CIACONTABLE = "TBC33"
ElseIf LK_CODCIA_ASOC = "34" Then
 WS_CIAALM = "TL34"
 WS_CIACONTABLE = "TC34"
ElseIf LK_CODCIA_ASOC = "35" Then
 WS_CIAALM = "GL35"
 WS_CIACONTABLE = "GC35"
ElseIf LK_CODCIA_ASOC = "36" Then
 WS_CIAALM = "PL36"
 WS_CIACONTABLE = "PC36"
ElseIf LK_CODCIA_ASOC = "37" Then
 WS_CIAALM = "YL37"
 WS_CIACONTABLE = "YC37"
ElseIf LK_CODCIA_ASOC = "38" Then
 WS_CIAALM = "PML38"
 WS_CIACONTABLE = "PMC38"
ElseIf LK_CODCIA_ASOC = "39" Then
 WS_CIAALM = "TBL39"
 WS_CIACONTABLE = "TBC39"
ElseIf LK_CODCIA_ASOC = "40" Then
 WS_CIAALM = "LQL40"
 WS_CIACONTABLE = "LQC40"
ElseIf LK_CODCIA_ASOC = "41" Then
 WS_CIAALM = "PCC41"
 WS_CIACONTABLE = "PCL41"
ElseIf LK_CODCIA_ASOC = "90" Then
 WS_CIAALM = "QL90"
 WS_CIACONTABLE = "QC90"
ElseIf LK_CODCIA_ASOC = "98" Then
 WS_CIAALM = "LL99"
 WS_CIACONTABLE = "LC99"
ElseIf LK_CODCIA_ASOC = "51" Then
 WS_CIAALM = "EL51"
 WS_CIACONTABLE = "EC51"
ElseIf LK_CODCIA_ASOC = "52" Then
 WS_CIAALM = "PL52"
 WS_CIACONTABLE = "PC52"
End If
Return



    
Exit Sub
sale:
MsgBox Err.Description & " , Intentar Nuevamente."
Screen.MousePointer = 0
Resume Next


End Sub
Private Sub bloqueo9()
 lblUsuario.Caption = ""
 lblTipo.Caption = "01 "
 Loc_TipoAcceso = 1
 Wre_filtro = ""
 CheInd.Value = 0: CheResumen.Value = 0:    ChkCQ.Value = 0
 ' GridCabeD1 ' limpiar
 LimpiaGrid
 
End Sub


Private Sub MaxiVentana(ws_vta As String)
If ws_vta = "MAX" Then
framax.Left = 4200
framax.Top = 600
framax.Height = 6015 + 300
framax.Width = 9375 + 2500

'MsgBox "inicio gridhisto"
GridHisto.Left = 120
GridHisto.Top = 480 '  240
GridHisto.Height = 5655
GridHisto.Width = 9135 + 2500
'MsgBox "fin  gridhisto"
ElseIf ws_vta = "MIN" Then
framax.Left = 1800
framax.Top = 6720
framax.Width = 9375 - 1000
framax.Height = 3495

GridHisto.Left = 120
GridHisto.Top = 480  ' 240
GridHisto.Width = 7935 ' 9135
GridHisto.Height = 2895 ' 3135

End If



'        Maxi     Normal
'Frame
'Left =  4200        1800
'Top =   600         6720
'Width=  9375        9375
'Heigth  = 6015      3495
'GRILLA
'Left =  120        120
'Top =   240        240
'Width=    9135     9135'
'Heigth  = 5655     3135


End Sub

Private Sub MuestraQuiebres()
Dim XTempo As rdoResultset
Dim wcompara As String


pub_cadena = "select  * from SAP_OWN_Addons.Z_QuiebresItem where m_fecha = to_date('" & Format(LK_FECHA_DIA, "dd/mm/yyyy") & "', 'dd/MM/yyyy') order by  m_proy desc " ' and m_proy <= 1.5 order by  m_proy"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
'CmdMsg.Caption  = "Actualizar (" & X.RowCount & ").. "
GridQuiebre.Rows = 1
Do Until X.EOF
 wcompara = "*" & Format(X!m_codlinea, "000") & "*"
 If Trim(Loc_Filtro_Lin) = "" Then GoTo mst
If Loc_Filtro_Lin Like wcompara Then
mst:

    WPORC = (1 - (Val(X!m_proy) - 1.5) / 1.5) * 100
    If WPORC >= Val(CmbPorc.Text) Then
    GridQuiebre.Rows = GridQuiebre.Rows + 1
    GridQuiebre.RowHeight(GridQuiebre.Rows - 1) = 300
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 1) = Trim(X!m_slpname)
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 2) = Trim(X!m_namelinea)
    
    pub_cadena = "select * from ABRA_SEDES  where Code = '" & X!m_sede & "'"
    Set XTempo = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 3) = Trim(XTempo!Name)
    
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 4) = Trim(X!m_ItemCode)
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 5) = Trim(X!m_ItemName)
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 6) = (Format(X!m_proy, "0.00"))
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 7) = Trim(X!m_fre)
    GridQuiebre.TextMatrix(GridQuiebre.Rows - 1, 8) = ""
    End If
End If
X.MoveNext
Loop

 
End Sub

Private Sub tHora_Timer()
TimerQ.Tag = Val(TimerQ.Tag) - 1
CmdMsg.Caption = "Actualizar (" & (Val(TimerQ.Tag)) & ").."
End Sub

Private Sub TimerQ_Timer()
If GridD1.Visible = False Then Exit Sub
TimerQ.Tag = (Val(TimerQ.Interval) / 1000) + 1
MuestraQuiebres

End Sub
Sub LimpiaGrid()
Dim i As Integer
Dim j As Integer
GridD1.Tag = "X"
GridD1.Visible = False
DoEvents
For i = 2 To GridD1.Rows - 1
  
   For j = 2 To GridD1.Cols - 1
    If Trim(MUESTRA_SEDE(Val(GridD1.TextMatrix(0, j)))) = "0" Then GoTo pasa_limpia
    GridD1.Row = i
    GridD1.Col = j
    GridD1.CellForeColor = 1
    GridD1.CellBackColor = vbWhite
'    GridD1.TextMatrix(i, j) = ""
pasa_limpia:
    Next j
  
Next i
GridD1.Visible = True
DoEvents
GridD1.Tag = ""
End Sub

Sub MstPrecioCompe(wcodart As String, wcodcia As String, wValdias As Integer)
Dim wtoplcs As Currency
Dim sumdifere  As Currency
Dim wdias As String



wdias = Format(wValdias, "0")
Screen.MousePointer = 13
GridHisto.Visible = False
DoEvents
GridHisto.Cols = 11
GridHisto.Rows = 1
GridHisto.Clear
GridHisto.ColWidth(0) = 650
GridHisto.ColWidth(1) = 900
GridHisto.ColWidth(2) = 900
GridHisto.ColWidth(3) = 0
GridHisto.ColWidth(4) = 0
GridHisto.ColWidth(5) = 0
GridHisto.ColWidth(6) = 0
GridHisto.ColWidth(7) = 1300
GridHisto.ColWidth(8) = 1500
GridHisto.ColWidth(9) = 1500
GridHisto.ColWidth(10) = 800

GridHisto.TextMatrix(0, 0) = "Tda."
GridHisto.TextMatrix(0, 1) = "F.Captura"
GridHisto.TextMatrix(0, 2) = "Prec.Comp"
GridHisto.TextMatrix(0, 3) = "Con%Dsto"
GridHisto.TextMatrix(0, 4) = "Con%UtBr"
GridHisto.TextMatrix(0, 5) = "CantSolic"
GridHisto.TextMatrix(0, 6) = "F.Stock"
GridHisto.TextMatrix(0, 7) = "Cliente"
GridHisto.TextMatrix(0, 8) = "Competidor"
GridHisto.TextMatrix(0, 9) = "Observ."
GridHisto.TextMatrix(0, 10) = "CodUsu"

GridHisto.RowHeight(0) = 300

LblNroA.Caption = ""
        Dim wFechaIni As Date
        Dim Pub_Fecha_Actual As Date
        FPCodigo = wcodart
        wFechaIni = DateAdd("d", -30, LK_FECHA_DIA)
        Pub_Fecha_Actual = LK_FECHA_DIA
        
        Dim wdif As Double
        
        If wcodcia = "05" Or wcodcia = "06" Then
            pub_cadena = "SELECT p.* , s.NAME , m.m_razonsocial   from SAP_OWN_Addons.co_precios_comp p , ABRA_SEDES s ,  sap_own_addons.CO_MAE_COMP m  " & _
           "WHERE P.C_IDEMP = " & 1 & " AND  p.c_Sede = s.code AND p.c_IdCompe = m.m_id AND   c_ItemCode = '" & FPCodigo & "' AND c_Sede in ('05','06') and  C_FECHA >= '" & Format(wFechaIni, "dd/MM/yyyy") & "' AND C_FECHA<= '" & Format(Pub_Fecha_Actual, "dd/MM/yyyy") & "'  ORDER BY C_FECHA DESC"
        ElseIf wcodcia = "01" Or wcodcia = "11" Or wcodcia = "16" Then
            pub_cadena = "SELECT p.* , s.NAME , m.m_razonsocial   from SAP_OWN_Addons.co_precios_comp p , ABRA_SEDES s ,  sap_own_addons.CO_MAE_COMP m  " & _
           "WHERE  P.C_IDEMP = " & 1 & " AND p.c_Sede = s.code AND p.c_IdCompe = m.m_id AND   c_ItemCode = '" & FPCodigo & "' AND c_Sede in ('01','11','16') and  C_FECHA >= '" & Format(wFechaIni, "dd/MM/yyyy") & "' AND C_FECHA<= '" & Format(Pub_Fecha_Actual, "dd/MM/yyyy") & "'  ORDER BY C_FECHA DESC"
        ElseIf wcodcia = "10" Or wcodcia = "09" Or wcodcia = "17" Then
            pub_cadena = "SELECT p.* , s.NAME , m.m_razonsocial   from SAP_OWN_Addons.co_precios_comp p , ABRA_SEDES s ,  sap_own_addons.CO_MAE_COMP m  " & _
           "WHERE  P.C_IDEMP = " & 1 & " AND p.c_Sede = s.code AND p.c_IdCompe = m.m_id AND   c_ItemCode = '" & FPCodigo & "' AND c_Sede in ('09','10','17') and  C_FECHA >= '" & Format(wFechaIni, "dd/MM/yyyy") & "' AND C_FECHA<= '" & Format(Pub_Fecha_Actual, "dd/MM/yyyy") & "'  ORDER BY C_FECHA DESC"
        ElseIf wcodcia = "02" Or wcodcia = "18" Then
            pub_cadena = "SELECT p.* , s.NAME , m.m_razonsocial   from SAP_OWN_Addons.co_precios_comp p , ABRA_SEDES s ,  sap_own_addons.CO_MAE_COMP m  " & _
           "WHERE  P.C_IDEMP = " & 1 & " AND p.c_Sede = s.code AND p.c_IdCompe = m.m_id AND   c_ItemCode = '" & FPCodigo & "' AND c_Sede in ('02','18') and  C_FECHA >= '" & Format(wFechaIni, "dd/MM/yyyy") & "' AND C_FECHA<= '" & Format(Pub_Fecha_Actual, "dd/MM/yyyy") & "'  ORDER BY C_FECHA DESC"
        Else
            pub_cadena = "SELECT p.* , s.NAME , m.m_razonsocial   from SAP_OWN_Addons.co_precios_comp p , ABRA_SEDES s ,  sap_own_addons.CO_MAE_COMP m  " & _
           "WHERE P.C_IDEMP = " & 1 & " AND p.c_Sede = s.code AND p.c_IdCompe = m.m_id AND   c_ItemCode = '" & FPCodigo & "' AND c_Sede = '" & FPCia & "' and  C_FECHA >= '" & Format(wFechaIni, "dd/MM/yyyy") & "' AND C_FECHA<= '" & Format(Pub_Fecha_Actual, "dd/MM/yyyy") & "'  ORDER BY C_FECHA DESC"
        End If
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
sumdifere = 0
Do Until X.EOF
    GridHisto.Rows = GridHisto.Rows + 1
    GridHisto.RowHeight(GridHisto.Rows - 1) = 285
    
    GridHisto.TextMatrix(GridHisto.Rows - 1, 0) = X!Name
    GridHisto.TextMatrix(GridHisto.Rows - 1, 1) = Format(X!c_fecha, "dd/mm/yyyy")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 2) = Format(X!c_precio, "0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 3) = Format(Val(X!c_precio), "0.00")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 4) = Format(0, "0")
    GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = X!c_cant
    GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = X!c_fstock
    GridHisto.TextMatrix(GridHisto.Rows - 1, 7) = Nulo_Valors(X!c_clientes)
    GridHisto.TextMatrix(GridHisto.Rows - 1, 8) = X!m_razonsocial
    GridHisto.TextMatrix(GridHisto.Rows - 1, 9) = X!c_obs
    GridHisto.TextMatrix(GridHisto.Rows - 1, 10) = X!c_codusu
            
  X.MoveNext
Loop
GridHisto.Rows = GridHisto.Rows + 1
'GridHisto.TextMatrix(GridHisto.Rows - 1, 5) = "S/. = "
'GridHisto.TextMatrix(GridHisto.Rows - 1, 6) = Format(sumdifere, "#,##0.00")

Screen.MousePointer = 0
GridHisto.Visible = True
DoEvents

End Sub


Public Sub ListaTop(wcia As String)
Dim ps_penme As rdoResultset
Dim fila As Integer
Dim xl  As Object
Dim CADENOMBRE As String * 50
Dim CADEARTI  As String * 15
Dim WVALPROY As Currency
Dim WACUMUN As Currency
Screen.MousePointer = 13
DoEvents
If flaqconQ = 1 Then
   MsgBox "!!! ESTA MARCADO LA OPCION CHECK DE SOLO QUEBRADOS!!!", 48
End If

If xl Is Nothing Then
  Set xl = CreateObject("Excel.Application")
End If
If wtodo = 1 Then
    ws_whereclase = "  convert(char(40),oslp.SlpName) = '" & wusu & "' and clas.name = '" & wClase & "' and "
Else
    ws_whereclase = ""
End If
DoEvents
xl.Workbooks.Open PUB_RUTAFP & "FotoProducto\listapareto.xls"
xl.Cells(2, 1) = PUB_EMPRESAFP & Now

fila = 4

'If todaCia = "1" Then
' xl.Cells(1, 1) = "LISTADO DE MERCADERIA CON PROYECCION DE STOCK EN SEMANAS - ** TODAS LAS SEDES ** - CATEG: " & loc_lisCat
'  wcia = "('06','05','04','03','14','13','07','11','09','12','10','99','90','02','08','01')"
'  'xl.Workbooks.Columns("M:M").ColumnWidth = 2
'  'xl.Workbooks.Columns("N:N").ColumnWidth = 1
'     xl.Columns("M:M").ColumnWidth = 0
'     xl.Columns("N:N").ColumnWidth = 0
'Else
xl.Cells(1, 1) = "PARETO- " & UCase(Trim(GridD1.TextMatrix(1, GridD1.Col))) & " - CATEG: " & loc_lisCat
wcia = "('" & wcia & "')"
'End If

'xl.application.Visible = True

'pub_cadena = "select  oslp.SlpName, " & _
'"clas.Name, st.ItemCode , stprom.U_Descripcion , clas.Code, (Convert(Char(10), oslp.U_SYP_VCOD)) " & _
'",((st.StockNeto /(convert( numeric(18,2),stprom.U_Promedio)  /4))) as proy , st.StockNeto , st.AvgPrice , stprom.U_Frecuencia  "

pub_cadena = " select TO_CHAR(stprom.""U_linea"") u_linea  , to_varhcar(stprom.""U_CodigoArticulo"") U_CodigoArticulo, " & _
" to_varchar(stprom.""U_Descripcion"") U_Descripcion ,  U_UnidadPro, 0 AS WVALOR , 0 AS WPORCE, " & _
 " to_varchar(stprom.""U_Moneda"") U_Moneda ,  to_varchar(stprom.""U_Frecuencia"") U_Frecuencia  ," & _
 " to_decimal(stprom.""U_Promedio"", 18, 2) Promedio, 0 AS STOCK from B1H_CSPS""@SYP_TABCOMPRAS"" AS stprom " & _
" where stprom.""U_topg"" =  '" & wcia & "'  order by ""U_linea"""
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)

WACUMUN = 0
TAvance.Visible = True
DoEvents
Do Until X.EOF
    fila = fila + 1
    TAvance.Text = X.AbsolutePosition & " / " & X.RowCount
    DoEvents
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
     pub_cadena = "SELECT  sum(cantidad) as cantiOC FROM B1H_CSPS.vwu_Abra_OC_Pendientes  where sede in " & wcia & "  AND itemcode = '" & Trim(X!Itemcode) & "'"
     Set ps_penme = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
     If Not ps_penme.EOF Then
        xl.Cells(fila, 15) = Nulo_Valor0(ps_penme!cantiOC)
     End If
    'End If
    pub_cadena = "select sum(cantidad) as cantiTr from B1H_CSPS.vwu_Abra_Transf_Pendientes  where sede in " & wcia & "  AND itemcode = '" & Trim(X!Itemcode) & "'"
    Set ps_penme = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)
    If Not ps_penme.EOF Then
        xl.Cells(fila, 16) = Nulo_Valor0(ps_penme!cantiTr)
    End If
    'xl.application.Visible = True
    xl.Cells(fila, 17) = Trim(X!Tienda)
    
    If Val(xl.Cells(fila, 5)) > 8 Then
    xl.Cells(fila, 9) = Val(xl.Cells(fila, 6)) / Val(xl.Cells(fila, 5))
    xl.Cells(fila, 10) = Val(xl.Cells(fila, 7)) / Val(xl.Cells(fila, 6))
    xl.Cells(fila, 11) = Val(xl.Cells(fila, 5)) - 8
    xl.Cells(fila, 12) = Val(xl.Cells(fila, 9)) * Val(xl.Cells(fila, 11))
    xl.Cells(fila, 13) = Val(xl.Cells(fila, 10)) * Val(xl.Cells(fila, 12))
    WACUMUN = WACUMUN + Val(xl.Cells(fila, 13))
    xl.Cells(fila, 14) = Val(xl.Cells(fila, 12)) * 100 / Val(xl.Cells(fila, 6))
    
   
    End If
avanzaotropro:
    X.MoveNext
Loop
TAvance.Visible = False
DoEvents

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



