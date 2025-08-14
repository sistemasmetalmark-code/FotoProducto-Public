VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Begin VB.Form FrmPreUnidad 
   Caption         =   "ABRA Actualizacion de Precios"
   ClientHeight    =   6255
   ClientLeft      =   210
   ClientTop       =   885
   ClientWidth     =   8430
   ControlBox      =   0   'False
   ForeColor       =   &H00808000&
   Icon            =   "FrmPreUnidad.frx":0000
   LinkTopic       =   "Form2"
   MDIChild        =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6255
   ScaleWidth      =   8430
   WindowState     =   2  'Maximized
   Begin VB.CommandButton Command1 
      Caption         =   "COPY LIST."
      Height          =   615
      Left            =   10560
      TabIndex        =   81
      Top             =   8520
      Width           =   855
   End
   Begin VB.ComboBox cmbopmm 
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
      ItemData        =   "FrmPreUnidad.frx":0442
      Left            =   5280
      List            =   "FrmPreUnidad.frx":044C
      Style           =   2  'Dropdown List
      TabIndex        =   66
      Top             =   3120
      Width           =   1815
   End
   Begin VB.Frame Frame1 
      Height          =   4935
      Left            =   120
      TabIndex        =   59
      Top             =   3480
      Width           =   14655
      Begin VB.TextBox textovar 
         Height          =   285
         Left            =   4560
         MaxLength       =   9
         TabIndex        =   61
         Top             =   1080
         Visible         =   0   'False
         Width           =   1095
      End
      Begin MSFlexGridLib.MSFlexGrid Grid_Arti 
         Height          =   4575
         Left            =   120
         TabIndex        =   60
         Top             =   240
         Width           =   14295
         _ExtentX        =   25215
         _ExtentY        =   8070
         _Version        =   393216
         Rows            =   3
         FixedRows       =   2
         FocusRect       =   2
         HighLight       =   2
         AllowUserResizing=   1
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Información Anterior del Producto :"
      Height          =   855
      Left            =   120
      TabIndex        =   76
      Top             =   8400
      Width           =   10335
      Begin VB.Label lblhora 
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   255
         Left            =   2400
         TabIndex        =   80
         Top             =   480
         Width           =   6615
      End
      Begin VB.Label lblporcentajes 
         Caption         =   "."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00400000&
         Height          =   255
         Left            =   3480
         TabIndex        =   79
         Top             =   240
         Width           =   6615
      End
      Begin VB.Label Label10 
         Caption         =   "Ultimo Fecha Hora y Usuario :"
         Height          =   255
         Left            =   120
         TabIndex        =   78
         Top             =   480
         Width           =   2775
      End
      Begin VB.Label lblant 
         Caption         =   "Ultimo Porcentaje % de Actulizacion y T.C. :"
         Height          =   255
         Left            =   120
         TabIndex        =   77
         Top             =   240
         Width           =   3135
      End
   End
   Begin VB.Frame fracopialista 
      Caption         =   "Copiar Lista de Precios "
      ForeColor       =   &H00808000&
      Height          =   1455
      Left            =   15720
      TabIndex        =   71
      Top             =   7920
      Visible         =   0   'False
      Width           =   3015
      Begin VB.CommandButton CMDCANCEL 
         Caption         =   "Cancelar"
         Height          =   375
         Left            =   1800
         TabIndex        =   75
         Top             =   960
         Width           =   975
      End
      Begin VB.CommandButton cmdcopiarlista 
         Caption         =   "Copiar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   240
         TabIndex        =   74
         Top             =   960
         Width           =   1095
      End
      Begin VB.ComboBox cmbsucur 
         Height          =   315
         Left            =   240
         Style           =   2  'Dropdown List
         TabIndex        =   72
         Top             =   480
         Width           =   2655
      End
      Begin VB.Label Label9 
         Caption         =   "Sucursal :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00808000&
         Height          =   255
         Left            =   240
         TabIndex        =   73
         Top             =   240
         Width           =   1335
      End
   End
   Begin VB.CommandButton cmdcopiar 
      Caption         =   "Copiar Lista a Sucursal"
      Height          =   495
      Left            =   12240
      TabIndex        =   70
      Top             =   2880
      Width           =   1335
   End
   Begin VB.TextBox TXTPOR 
      Height          =   285
      Left            =   9720
      TabIndex        =   68
      Text            =   "0.00"
      Top             =   3120
      Width           =   615
   End
   Begin VB.CommandButton cmdaplica 
      Caption         =   ">> Aplicar %"
      Height          =   495
      Left            =   10800
      TabIndex        =   65
      Top             =   2880
      Width           =   1095
   End
   Begin VB.CheckBox cheprelis 
      Caption         =   "al Pre. Lista"
      Height          =   255
      Left            =   7200
      TabIndex        =   64
      Top             =   3120
      Value           =   1  'Checked
      Width           =   1335
   End
   Begin VB.CheckBox chepremin 
      Caption         =   "al Pre. Min."
      Height          =   255
      Left            =   8520
      TabIndex        =   63
      Top             =   3120
      Value           =   1  'Checked
      Width           =   1215
   End
   Begin VB.CommandButton SALIR 
      Caption         =   "Ce&rrar"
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
      Left            =   13320
      TabIndex        =   9
      Top             =   8520
      Width           =   1215
   End
   Begin VB.Frame fracambia 
      Caption         =   "Actualizacion de Precios"
      Height          =   855
      Left            =   5040
      TabIndex        =   28
      Top             =   10560
      Visible         =   0   'False
      Width           =   9615
      Begin MSFlexGridLib.MSFlexGrid gridp 
         Height          =   2055
         Left            =   4440
         TabIndex        =   48
         TabStop         =   0   'False
         Top             =   600
         Visible         =   0   'False
         Width           =   5055
         _ExtentX        =   8916
         _ExtentY        =   3625
         _Version        =   393216
         FocusRect       =   2
         HighLight       =   0
         AllowUserResizing=   1
      End
      Begin VB.CommandButton preliminar 
         Caption         =   "&Preliminar"
         Height          =   375
         Left            =   5280
         TabIndex        =   46
         Top             =   3000
         Width           =   2895
      End
      Begin VB.CommandButton propre 
         Caption         =   "Cambiar Lista de Precios"
         Height          =   375
         Left            =   1920
         TabIndex        =   45
         Top             =   3720
         Width           =   5535
      End
      Begin VB.TextBox pre5 
         Height          =   285
         Left            =   4080
         MaxLength       =   10
         TabIndex        =   43
         Top             =   3120
         Width           =   855
      End
      Begin VB.TextBox pre4 
         Height          =   285
         Left            =   3120
         MaxLength       =   10
         TabIndex        =   41
         Top             =   3120
         Width           =   855
      End
      Begin VB.TextBox pre3 
         Height          =   285
         Left            =   2160
         MaxLength       =   10
         TabIndex        =   39
         Top             =   3120
         Width           =   855
      End
      Begin VB.TextBox pre2 
         Height          =   285
         Left            =   1200
         MaxLength       =   10
         TabIndex        =   37
         Top             =   3120
         Width           =   855
      End
      Begin VB.TextBox pre1 
         Height          =   285
         Left            =   240
         MaxLength       =   10
         TabIndex        =   35
         Top             =   3120
         Width           =   855
      End
      Begin VB.ListBox grupo 
         Height          =   1860
         Left            =   3120
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   31
         Top             =   600
         Width           =   1215
      End
      Begin VB.ListBox subfami 
         Height          =   1185
         Left            =   120
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   30
         Top             =   1320
         Width           =   2895
      End
      Begin VB.ComboBox fami 
         Height          =   315
         Left            =   120
         Style           =   2  'Dropdown List
         TabIndex        =   29
         Top             =   600
         Width           =   2895
      End
      Begin VB.Label eti 
         Caption         =   "Lista de Productos"
         Height          =   255
         Index           =   8
         Left            =   4680
         TabIndex        =   47
         Top             =   360
         Width           =   2535
      End
      Begin VB.Label eti 
         Caption         =   "Precio 5"
         Height          =   255
         Index           =   7
         Left            =   4080
         TabIndex        =   44
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label eti 
         Caption         =   "Precio 4"
         Height          =   255
         Index           =   6
         Left            =   3120
         TabIndex        =   42
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label eti 
         Caption         =   "Precio 3"
         Height          =   255
         Index           =   5
         Left            =   2160
         TabIndex        =   40
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label eti 
         Caption         =   "P.Minor."
         Height          =   255
         Index           =   4
         Left            =   1200
         TabIndex        =   38
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label eti 
         Caption         =   "P.Mayor."
         Height          =   255
         Index           =   3
         Left            =   240
         TabIndex        =   36
         Top             =   2880
         Width           =   975
      End
      Begin VB.Label eti 
         Caption         =   "Grupo"
         Height          =   255
         Index           =   2
         Left            =   3240
         TabIndex        =   34
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label eti 
         Caption         =   "Sub Familia"
         Height          =   255
         Index           =   1
         Left            =   120
         TabIndex        =   33
         Top             =   1080
         Width           =   1215
      End
      Begin VB.Label eti 
         Caption         =   "Familia"
         Height          =   375
         Index           =   0
         Left            =   240
         TabIndex        =   32
         Top             =   360
         Width           =   1215
      End
   End
   Begin ComctlLib.ListView ListView1 
      Height          =   375
      Left            =   9720
      TabIndex        =   3
      Top             =   7920
      Visible         =   0   'False
      Width           =   3015
      _ExtentX        =   5318
      _ExtentY        =   661
      View            =   3
      Arrange         =   1
      LabelEdit       =   1
      LabelWrap       =   -1  'True
      HideSelection   =   0   'False
      _Version        =   327682
      ForeColor       =   -2147483640
      BackColor       =   -2147483643
      BorderStyle     =   1
      Appearance      =   1
      NumItems        =   0
   End
   Begin VB.ListBox ListUnidad 
      BeginProperty Font 
         Name            =   "Courier"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1230
      Left            =   10560
      TabIndex        =   20
      Top             =   6960
      Visible         =   0   'False
      Width           =   2055
   End
   Begin VB.CommandButton cmdcompras 
      Caption         =   "   ===> &Ultimas Compras"
      Height          =   735
      Left            =   15600
      TabIndex        =   19
      Top             =   6960
      Width           =   730
   End
   Begin VB.CommandButton cmdgrabar 
      Caption         =   "&Grabar Datos"
      Enabled         =   0   'False
      Height          =   375
      Left            =   9960
      TabIndex        =   16
      Top             =   7920
      Visible         =   0   'False
      Width           =   1095
   End
   Begin MSFlexGridLib.MSFlexGrid grid_det 
      Height          =   975
      Left            =   8640
      TabIndex        =   15
      Top             =   7320
      Visible         =   0   'False
      Width           =   3855
      _ExtentX        =   6800
      _ExtentY        =   1720
      _Version        =   393216
      Rows            =   3
      Cols            =   5
      FixedRows       =   2
      FixedCols       =   4
      Enabled         =   0   'False
      FocusRect       =   2
      HighLight       =   2
      AllowUserResizing=   1
   End
   Begin VB.Frame fra2 
      Height          =   2655
      Left            =   120
      TabIndex        =   1
      Top             =   0
      Width           =   14655
      Begin VB.ComboBox cmdcia 
         Height          =   315
         ItemData        =   "FrmPreUnidad.frx":0471
         Left            =   10920
         List            =   "FrmPreUnidad.frx":047B
         Sorted          =   -1  'True
         Style           =   2  'Dropdown List
         TabIndex        =   57
         Top             =   480
         Width           =   2295
      End
      Begin VB.TextBox tc 
         Height          =   285
         Left            =   10920
         Locked          =   -1  'True
         TabIndex        =   55
         Text            =   "0.00"
         Top             =   1680
         Width           =   975
      End
      Begin VB.ComboBox cmdmoneda 
         Height          =   315
         ItemData        =   "FrmPreUnidad.frx":0497
         Left            =   10920
         List            =   "FrmPreUnidad.frx":049E
         Style           =   2  'Dropdown List
         TabIndex        =   52
         Top             =   1080
         Width           =   1455
      End
      Begin VB.ListBox lstgrupos 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1950
         Left            =   7320
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   50
         Top             =   600
         Width           =   3375
      End
      Begin VB.CommandButton CmdProcesa 
         Caption         =   "&Listar Articulos"
         Height          =   615
         Left            =   12240
         TabIndex        =   18
         Top             =   1920
         Width           =   2175
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Proveedor"
         Height          =   255
         Index           =   2
         Left            =   2160
         TabIndex        =   12
         Top             =   120
         Visible         =   0   'False
         Width           =   1095
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Division"
         Height          =   255
         Index           =   1
         Left            =   720
         TabIndex        =   11
         Top             =   120
         Value           =   -1  'True
         Width           =   1815
      End
      Begin VB.OptionButton Option1 
         Caption         =   "&Articulo"
         Height          =   255
         Index           =   0
         Left            =   120
         TabIndex        =   10
         Top             =   120
         Visible         =   0   'False
         Width           =   975
      End
      Begin VB.ListBox PROV 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   540
         Left            =   13320
         Style           =   1  'Checkbox
         TabIndex        =   8
         Top             =   1080
         Visible         =   0   'False
         Width           =   1215
      End
      Begin VB.ListBox lineas 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1920
         Left            =   120
         TabIndex        =   5
         Top             =   600
         Visible         =   0   'False
         Width           =   3375
      End
      Begin VB.ListBox listapro 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1920
         Left            =   3720
         TabIndex        =   4
         Top             =   600
         Visible         =   0   'False
         Width           =   3375
      End
      Begin VB.TextBox txt_key 
         Height          =   315
         Left            =   120
         MaxLength       =   8
         TabIndex        =   0
         Top             =   600
         Width           =   1215
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Compañia:"
         Height          =   195
         Index           =   3
         Left            =   10920
         TabIndex        =   58
         Top             =   240
         Width           =   975
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "T. Cambio:"
         Height          =   195
         Index           =   1
         Left            =   10920
         TabIndex        =   54
         Top             =   1440
         Width           =   765
      End
      Begin VB.Label Label6 
         AutoSize        =   -1  'True
         Caption         =   "Moneda:"
         Height          =   195
         Index           =   0
         Left            =   10920
         TabIndex        =   53
         Top             =   840
         Width           =   630
      End
      Begin VB.Label Label5 
         AutoSize        =   -1  'True
         Caption         =   "Grupos :"
         Height          =   195
         Left            =   7440
         TabIndex        =   51
         Top             =   360
         Width           =   600
      End
      Begin VB.Label Label4 
         AutoSize        =   -1  'True
         Caption         =   "Lineas :"
         Height          =   195
         Left            =   3840
         TabIndex        =   49
         Top             =   360
         Width           =   555
      End
      Begin VB.Label Label2 
         AutoSize        =   -1  'True
         Caption         =   "Division :"
         Height          =   195
         Left            =   120
         TabIndex        =   7
         Top             =   360
         Width           =   645
      End
      Begin VB.Label Label1 
         AutoSize        =   -1  'True
         Caption         =   "Producto:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   690
      End
      Begin VB.Label lblopcion 
         Caption         =   " "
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
         TabIndex        =   2
         Top             =   1560
         Width           =   2445
      End
   End
   Begin ComctlLib.ProgressBar PB 
      Height          =   255
      Left            =   4320
      TabIndex        =   13
      Top             =   2760
      Visible         =   0   'False
      Width           =   5535
      _ExtentX        =   9763
      _ExtentY        =   450
      _Version        =   327682
      Appearance      =   0
   End
   Begin MSFlexGridLib.MSFlexGrid grid_compras 
      Height          =   30
      Left            =   3660
      TabIndex        =   17
      Top             =   11265
      Width           =   4575
      _ExtentX        =   8070
      _ExtentY        =   53
      _Version        =   393216
      Rows            =   6
      Cols            =   5
      FocusRect       =   2
      HighLight       =   2
      AllowUserResizing=   1
   End
   Begin VB.Label Label8 
      AutoSize        =   -1  'True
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
      Height          =   240
      Left            =   10320
      TabIndex        =   69
      Top             =   3120
      Width           =   210
   End
   Begin VB.Label Label7 
      Caption         =   "Dar [Supr] para Quitar de la Lista "
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   615
      Left            =   11640
      TabIndex        =   67
      Top             =   8520
      Width           =   1335
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Lista de Precios y Costos NO Incluyen el I.G.V. "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00000080&
      Height          =   195
      Index           =   4
      Left            =   1200
      TabIndex        =   62
      Top             =   3120
      Width           =   4095
   End
   Begin VB.Label Label6 
      AutoSize        =   -1  'True
      Caption         =   "Productos :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Index           =   2
      Left            =   120
      TabIndex        =   56
      Top             =   3120
      Width           =   990
   End
   Begin VB.Label LBLARTI 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   -1  'True
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   2400
      TabIndex        =   27
      Top             =   6720
      Visible         =   0   'False
      Width           =   2175
   End
   Begin VB.Label lblcosto 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "COSTO"
      Height          =   315
      Left            =   4680
      TabIndex        =   26
      Top             =   6645
      Visible         =   0   'False
      Width           =   735
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PRECIO. 5"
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
      Index           =   4
      Left            =   10185
      TabIndex        =   25
      Top             =   6645
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PRECIO. 4"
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
      Index           =   3
      Left            =   9015
      TabIndex        =   24
      Top             =   6645
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PRECIO. 3"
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
      Index           =   2
      Left            =   7800
      TabIndex        =   23
      Top             =   6645
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PRECIO. 2"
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
      Index           =   1
      Left            =   6615
      TabIndex        =   22
      Top             =   6645
      Visible         =   0   'False
      Width           =   1185
   End
   Begin VB.Label Label3 
      Alignment       =   2  'Center
      BackStyle       =   0  'Transparent
      BorderStyle     =   1  'Fixed Single
      Caption         =   "PRECIO. 1"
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
      Index           =   0
      Left            =   5400
      TabIndex        =   21
      Top             =   6645
      Visible         =   0   'False
      Width           =   1215
   End
   Begin VB.Label lblmensa 
      Caption         =   "Procensando  . . . "
      Height          =   255
      Left            =   120
      TabIndex        =   14
      Top             =   2760
      Visible         =   0   'False
      Width           =   3975
   End
End
Attribute VB_Name = "FrmPreUnidad"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim loc_stop  As String * 1
Dim loc_key  As Integer
Dim PSART_LOC As rdoQuery
Dim PSART_LOC2 As rdoQuery
Dim PSPRO_V As rdoQuery
Dim artloc_llave As rdoResultset
Dim artloc_mayor As rdoResultset
Dim PRO_V As rdoResultset
Dim PRE_UNIDADES As rdoQuery
Dim preuni_llave As rdoResultset
Dim PRE_UNIDADES2 As rdoQuery
Dim preuni_llave2 As rdoResultset
Dim Flag_Consis As String * 1
Dim Flag_F2 As String * 1
Dim Flag_Bloq As String * 1
Dim Flag_Inicial As String * 1
Dim Flag_Change  As String * 1
Dim loc_fila  As Integer
Dim loc_colum  As Integer
Dim loc_unid As String * 1
Dim WCOD_ORIGINAL As Currency
Dim loc_flag_stock As String * 1
Dim loc_flag_por As String * 1
Dim loc_flag_precios As String * 1
Dim loc_comis(5)  As String * 10
Dim VAR_ACTIVAR As Integer
Dim wnormal As Integer
Dim LOC_EQUIV As Currency


Private Sub PROCESAR_DATOS()
Dim sk_sede As rdoResultset
Dim Cia_Emp As String * 2
Dim Modo As String * 1
Dim clave_far As String
Dim suma_cantid As Currency
Dim ENTRADA
Dim WALT As String * 8
Cia_Emp = Left(cmdcia.Text, 2)
lblmensa.Visible = True
Modo = ""
Dim cade_grupo As String
cade_grupo = ""
For fila = 0 To lstgrupos.ListCount - 1
  If lstgrupos.Selected(fila) Then
    cade_grupo = cade_grupo + Right(lstgrupos.List(fila), 8) + ", "
  End If
Next fila
If Trim(cade_grupo) <> "" Then
  cade_grupo = " AND U_SYP_CLASE IN (" & Mid(cade_grupo, 1, Len(cade_grupo) - 2) & ")"
End If

If Option1(0).Value Then
 '  If Val(txt_key.Text) <= 0 And LK_FLAG_ALTERNO <> "A" Then
 '    lblmensa.Visible = False
 '    MsgBox "Seleccione Codigo, para Procesar ", 48, Pub_Titulo
 '    GoTo fin
 '  End If
 '  If LK_FLAG_ALTERNO = "A" And LK_FLAG_ORIGINAL <> "A" Then
 '    ENTRADA = WCOD_ORIGINAL
 '  Else
 '    ENTRADA = Val(txt_key.Text)
 '  End If
 '  pub_cadena = "SELECT * FROM ARTI WHERE ART_CODCIA = ?  AND ART_KEY = ?  AND ART_CALIDAD = 1 " & cade_grupo & " ORDER BY ART_ALTERNO"
   Modo = "1"
ElseIf Option1(1).Value Then
  If lineas.ListCount = 0 And listapro.ListCount = 0 Then
    lblmensa.Visible = False
    MsgBox "Seleccione Datos, para Procesar ", 48, Pub_Titulo
    GoTo fin
  End If
  If Trim(lineas.Text) = "" And Trim(listapro.Text) = "" Then
    lblmensa.Visible = False
    MsgBox "Seleccione Datos, para Procesar ", 48, Pub_Titulo
    GoTo fin
  End If
  ' ItemCode
  ' ItemName
  ' AvgPrice
  ' Price
  ' U_SYP_SEDE
  ' U_SYP_DIVISI
  ' U_SYP_SUBDIVI
   ' U_SYP_CLASE


  If Trim(listapro.Text) = "" And Trim(lineas.Text) <> "" Then
     pub_cadena = "SELECT * FROM ABRA_MUESTRALISTAS  WHERE U_SYP_SEDE = '" & Cia_Emp & "'  AND U_SYP_DIVISI = '" & Trim(Right(lineas.Text, 10)) & "' " & cade_grupo & " ORDER BY ItemCode"
  ElseIf Trim(listapro.Text) <> "" And Trim(lineas.Text) = "" Then
     pub_cadena = "SELECT * FROM ABRA_MUESTRALISTAS WHERE U_SYP_SEDE = '" & Cia_Emp & "'  AND U_SYP_SUBDIVI = '" & Trim(Right(listapro.Text, 10)) & "'  " & cade_grupo & " ORDER BY ItemCode"
  Else
    pub_cadena = "SELECT * FROM ABRA_MUESTRALISTAS WHERE U_SYP_SEDE = '" & Cia_Emp & "'  AND U_SYP_DIVISI = '" & Trim(Right(lineas.Text, 10)) & "' AND U_SYP_SUBDIVI = '" & Trim(Right(listapro.Text, 10)) & "' " & cade_grupo & " ORDER BY ItemCode"
  End If
  Modo = "2"
ElseIf Option1(2).Value Then
 '  If Trim(PROV.Text) = "" Then
 '    lblmensa.Visible = False
 '    MsgBox "Seleccione Datos, para Procesar ", 48, Pub_Titulo
 '    GoTo fin
 '  End If
 '  Wche = 0
 '  wkSELECT = ""
 '  For i = 0 To PROV.ListCount - 1
 '    PROV.ListIndex = i
 '    If PROV.Selected(i) Then
  '     Wche = 1
  '     wkSELECT = wkSELECT + " ART_CODCLIE = " & Trim(Right(PROV.Text, 10)) & " OR"
  '    End If
  ' Next i
  ' If Wche = 0 Then
  '   lblmensa.Visible = False
  '   MsgBox "Seleccione Datos, para Procesar ", 48, Pub_Titulo
  '   GoTo fin
  ' End If
  ' wkSELECT = Left(wkSELECT, Len(wkSELECT) - 3)
  ' pub_cadena = "SELECT * FROM ARTI WHERE ART_CODCIA = ? AND " & wkSELECT & " AND ART_CALIDAD = 1 " & cade_grupo & " ORDER BY ART_ALTERNO"
   Modo = "3"
End If

'Set PSART_LOC = CN.CreateQuery("", pub_cadena)
'PSART_LOC(0) = 0
''PSART_LOC(1) = 0
'If Trim(listapro.Text) <> "" Then
' PSART_LOC(2) = 0
'End If


Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues)  ' rdConcurReadOnly) ', rdConcurLock)

ws_codcia = Cia_Emp
If LK_EMP_PTO = "A" Then
  ws_codcia = "00"
End If

'If Modo = "1" Then
'   PSART_LOC(0) = ws_codcia
'   PSART_LOC(1) = ENTRADA
'ElseIf Modo = "2" Then
'    If Trim(listapro.Text) = "" And Trim(lineas.Text) <> "" Then
'       PSART_LOC(0) = ws_codcia
'       PSART_LOC(1) = Right(lineas.Text, 10)
'    ElseIf Trim(listapro.Text) <> "" And Trim(lineas.Text) = "" Then
'       PSART_LOC(0) = ws_codcia
'       PSART_LOC(1) = Right(listapro.Text, 10)
'    Else
'       PSART_LOC(0) = ws_codcia
'       PSART_LOC(1) = Right(lineas.Text, 10)
'       PSART_LOC(2) = Right(listapro.Text, 10)
'    End If
'ElseIf Modo = "3" Then
'   PSART_LOC(0) = ws_codcia
'End If
  
  If X.EOF Then
    lblmensa.Visible = False
    PB.Visible = False
    MsgBox "No existen Articulos en la Lista", 48, Pub_Titulo
    GoTo fin
  End If
  lblmensa.Caption = "Procesando . . . "
  DoEvents
  PB.Max = X.RowCount
  PB.Min = 0
  PB.Value = 0
  PB.Visible = True
  DoEvents
  fila = 1
  Flag_Inicial = "A"
  Grid_Arti.Clear
  Grid_Arti.Rows = 3
  Grid_Arti.FixedRows = 2
  CABEZA_ARTI
 ' PRE_UNIDADES(0) = Cia_Emp
 ' PRE_UNIDADES(2) = "A"
  WALT = String(8, " ")
  pu_codcia = Cia_Emp
  SQ_OPER = 1
  Grid_Arti.Visible = False
  DoEvents
  
  Do Until X.EOF
    PB.Value = PB.Value + 1
    DoEvents
    If loc_stop = "A" Then
      loc_stop = ""
      Exit Do
    End If
    'PRE_UNIDADES(1) = Val(artloc_llave!art_key)
    'preuni_llave.Requery
    DoEvents
    'PUB_CODART = Val(artloc_llave!art_key)
    'LEER_ARM_LLAVE
    DoEvents
    fila = fila + 1
    Grid_Arti.Rows = fila + 1
    Grid_Arti.Row = fila
    Grid_Arti.RowHeight(fila) = 285
      WALT = Trim((X!ItemCode))
      Grid_Arti.TextMatrix(fila, 0) = "'" & WALT + "-" + Trim(X!ItemName)
    lblmensa.Caption = "Procesando . . .  " & Trim(X!ItemName)
    DoEvents
    'If preuni_llave.EOF Then
    ' GoTo NOMUESTRA
    'End If
    'wsCostoRep = COSTO_REPOS(artloc_llave!ART_KEY)
    Grid_Arti.TextMatrix(fila, 1) = "..."
    Grid_Arti.TextMatrix(fila, 2) = Format(X!AvgPrice, "0.00")
    Grid_Arti.TextMatrix(fila, 3) = Format(X!AvgPrice, "0.00")
    Grid_Arti.TextMatrix(fila, 6) = Format(Nulo_Valor0(X!AvgPrice), "0.000")
    
   ' If Left(cmdmoneda.Text, 1) = "S" Then
   '   Grid_Arti.TextMatrix(fila, 4) = Nulo_Valors(preuni_llave!pre_pre1)
   '   Grid_Arti.TextMatrix(fila, 5) = Nulo_Valors(preuni_llave!pre_pre5)
   ' Else
      Grid_Arti.TextMatrix(fila, 6) = Format((Nulo_Valor0(X!AvgPrice)) / Val(tc.Text), "0.000")
    pub_cadena = " SELECT Price FROM ABRA_MUESTRAPV WHERE ItemCode = '" & Trim((X!ItemCode)) & "' AND U_SYP_SEDE = '" & Trim(Left(cmdcia.Text, 2)) & "'"
    Set sk_sede = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If sk_sede.EOF Then
    Grid_Arti.TextMatrix(fila, 4) = "0" ' Format(Nulo_Valor0(arm_llave!ARM_STOCK) / preuni_llave!pre_equiv, "0.00")
    Else
    Grid_Arti.TextMatrix(fila, 4) = Format(Nulo_Valor0(sk_sede!Price), "0.00") ' Format(Nulo_Valor0(arm_llave!ARM_STOCK) / preuni_llave!pre_equiv, "0.00")
    End If
    
     ' Grid_Arti.TextMatrix(fila, 4) = "..." 'Nulo_Valors(artloc_llave!Price)
      Grid_Arti.TextMatrix(fila, 5) = Format(Nulo_Valor0(X!Price), "0.00")
    'End If
    If Val(Grid_Arti.TextMatrix(fila, 5)) <> 0 Then
     Grid_Arti.TextMatrix(fila, 7) = Format(100 - (Val(Grid_Arti.TextMatrix(fila, 6)) / Grid_Arti.TextMatrix(fila, 5)) * 100, "0.00")
    End If
    pub_cadena = "Select a.onhand as stock from oitw a inner join OWHS b on b.whscode = a.WhsCode  where ItemCode = '" & Trim((X!ItemCode)) & "' and b.U_SYP_TALM = 'LO' and b.U_SYP_SEDE = '" & Trim(Left(cmdcia.Text, 2)) & "'"
    Set sk_sede = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    If sk_sede.EOF Then
    Grid_Arti.TextMatrix(fila, 8) = "0" ' Format(Nulo_Valor0(arm_llave!ARM_STOCK) / preuni_llave!pre_equiv, "0.00")
    Else
    Grid_Arti.TextMatrix(fila, 8) = Format(Nulo_Valor0(sk_sede!stock), "0.00") ' Format(Nulo_Valor0(arm_llave!ARM_STOCK) / preuni_llave!pre_equiv, "0.00")
    End If
    
    
    Grid_Arti.TextMatrix(fila, 9) = "..." ' Format(Nulo_Valor0(artloc_llave!ART_STOCK_MIN) / preuni_llave!pre_equiv, "0.00")
    Grid_Arti.TextMatrix(fila, 10) = (X!ItemCode)
    Grid_Arti.TextMatrix(fila, 11) = 0
    Grid_Arti.TextMatrix(fila, 12) = Trim(Left(cmdcia.Text, 2))
    Grid_Arti.TextMatrix(fila, 13) = Trim(Left(cmdmoneda.Text, 1))
    Grid_Arti.TextMatrix(fila, 21) = ""
    Grid_Arti.TextMatrix(fila, 22) = ""

    If Val(Grid_Arti.TextMatrix(fila, 7)) < 0 Then
     Grid_Arti.Col = 7
     Grid_Arti.Row = fila
     Grid_Arti.CellForeColor = vbRed
    End If

NOMUESTRA:
   X.MoveNext
  Loop
  Grid_Arti.Visible = True
  DoEvents
  PB.Visible = False
  lblmensa.Visible = False
  Grid_Arti.Col = 1
  Grid_Arti.Row = 2
  Flag_Inicial = ""
'  Grid_Arti.SetFocus
Exit Sub

GoTo fin
Exit Sub
fin:

PB.Visible = False
lblmensa.Visible = False
DoEvents
CmdProcesa.Enabled = True
DoEvents
'opciones.Enabled = True

End Sub



Private Sub cmbopmm_Click()
Azul TXTPOR, TXTPOR
End Sub

Private Sub cmbopmm_GotFocus()
fracopialista.Visible = False
End Sub

Private Sub cmbsucur_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then fracopialista.Visible = False
End Sub

Private Sub cmdaplica_Click()
MsgBox "En Construccion ABRA"
Exit Sub
End Sub

Private Sub CMDCANCEL_Click()
fracopialista.Visible = False
cmdcopiar.SetFocus
End Sub

Private Sub cmdcia_Click()
If loc_unid = "A" Then
 Exit Sub
End If
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
LBLARTI.Caption = ""
grid_det.Cols = 1
grid_det.Rows = 1
CmdGrabar.Enabled = False
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 3
grid_compras.Enabled = False
cmdcompras.Enabled = False
End Sub

Private Sub cmdcompras_Click()
Dim Mensaje, Título, valorpred, mivalor
    Mensaje = "Cuantas ultimos compras desea ver : "
    Título = "Ultmas Compras "
    valorpred = "5"
    mivalor = InputBox(Mensaje, Título, valorpred)
    If mivalor = "" Or Val(mivalor) = 0 Then
       Exit Sub
    End If
    If Len(Trim(mivalor)) > 4 Or Len(Trim(mivalor)) = 0 Then
       MsgBox "Demaciados Datos", 48, Pub_Titulo
       Exit Sub
    End If
    If InStr(1, mivalor, ".") > 0 Then
       MsgBox "Debe ser Entero  .... ", 48, Pub_Titulo
       Exit Sub
    End If
    If Not IsNumeric(mivalor) Then
       MsgBox "Debe ser Numerico .... ", 48, Pub_Titulo
       Exit Sub
    End If
    Screen.MousePointer = 11
    cmdcompras.Enabled = False
    COMPRAS_ULT Val(mivalor)
    cmdcompras.Enabled = True
    grid_det.SetFocus
    Screen.MousePointer = 0
End Sub

Private Sub cmdcopiar_Click()
MsgBox "En Construccion ABRA"
Exit Sub

'cmbsucur.Clear
' For fila = 1 To 30 Step 2
'   PUB_CODCIA = Mid(Trim(par_llave!par_art_cias), fila, 2)
'   If Trim(PUB_CODCIA) = "" Then Exit For
'   If PUB_CODCIA <> Left(cmdcia.Text, 2) Then
'    PSPAR_MULTI(0) = PUB_CODCIA
'    par_multi.Requery
'    cmbsucur.AddItem PUB_CODCIA & " - " & Trim(par_multi!PAR_NOMBRE)
'   End If
' Next fila
' If cmbsucur.ListCount > 0 Then cmbsucur.ListIndex = 0
'fracopialista.Visible = True
'cmbsucur.SetFocus
End Sub

Private Sub cmdgrabar_Click()
On Error GoTo mensa
If loc_flag_precios <> "A" Then
 MsgBox "No Tiene Ascceso ... ", 48, Pub_Titulo
 Exit Sub
End If
If textovar.Visible = True Then
   MsgBox "Esta Editando Datos, No procede...", 48, Pub_Titulo
   Exit Sub
End If
If grid_det.Enabled = False Then
   Exit Sub
End If
If Not CONSIS_UNIDAD Then
    Screen.MousePointer = 0
    grid_det.SetFocus
    Exit Sub
End If

pub_mensaje = " Grabar todas la modificaciones.  ¿Desea Continuar... ?"
Pub_Respuesta = MsgBox(pub_mensaje, Pub_Estilo, Pub_Titulo)
If Pub_Respuesta = vbNo Then
   grid_det.SetFocus
   Exit Sub
End If
preuni_llave2.MoveFirst
If preuni_llave2.EOF Then
 MsgBox " Llave Fuera preuni_llave2...", 48, Pub_Titulo
 Exit Sub
End If
fila = 0
Flag_Inicial = "A"
Do Until preuni_llave2.EOF
   fila = fila + 1
   preuni_llave2.Edit
   preuni_llave2!PRE_costo = Val(grid_det.TextMatrix(fila, 3))
   preuni_llave2!PRE_POR1 = Val(grid_det.TextMatrix(fila, 4))
   preuni_llave2!pre_pre1 = Val(grid_det.TextMatrix(fila, 5))
   preuni_llave2!PRE_POR2 = Val(grid_det.TextMatrix(fila, 6))
   preuni_llave2!PRE_PRE2 = Val(grid_det.TextMatrix(fila, 7))
   preuni_llave2!PRE_POR3 = Val(grid_det.TextMatrix(fila, 8))
   preuni_llave2!PRE_PRE3 = Val(grid_det.TextMatrix(fila, 9))
   preuni_llave2!PRE_POR4 = Val(grid_det.TextMatrix(fila, 10))
   preuni_llave2!PRE_PRE4 = Val(grid_det.TextMatrix(fila, 11))
   preuni_llave2!PRE_POR5 = Val(grid_det.TextMatrix(fila, 12))
   preuni_llave2!pre_pre5 = Val(grid_det.TextMatrix(fila, 13))
   preuni_llave2.Update
   If preuni_llave2!PRE_FLAG_UNIDAD = "A" Then
    Grid_Arti.TextMatrix(Grid_Arti.Row, 2) = Format(Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 9)) * preuni_llave2!pre_equiv, "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 3) = Format(Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) * preuni_llave2!pre_equiv, "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 4) = Format(preuni_llave2!PRE_costo, "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 5) = preuni_llave2!PRE_POR1
    Grid_Arti.TextMatrix(Grid_Arti.Row, 6) = preuni_llave2!pre_pre1
    Grid_Arti.TextMatrix(Grid_Arti.Row, 8) = preuni_llave2!pre_equiv
   End If
   preuni_llave2.MoveNext
Loop
'MsgBox "Ok. Actualizado .", 48, Pub_Titulo
LBLARTI.Caption = ""
Flag_Inicial = ""

grid_det.Clear
grid_det.Cols = 1
grid_det.Rows = 1
grid_det.Enabled = False
Grid_Arti.Row = loc_fila
For fila = -6 To -1
  Grid_Arti.Col = fila * -1
  Grid_Arti.CellForeColor = QBColor(0)
  Grid_Arti.CellBackColor = QBColor(15)
Next fila
CmdGrabar.Enabled = False
grid_compras.Clear
grid_compras.Enabled = False
cmdcompras.Enabled = False
'FrmPreUnidad
Grid_Arti.SetFocus
Exit Sub
mensa:
If Err.Number = 40002 Then
 MsgBox "Verificar Datos de Porcentajes, deben ser menores de 100% - Intente Nuevamente ", 48, Pub_Titulo
Else
 MsgBox "Verificar Datos , Intente Nuevamente ", 48, Pub_Titulo
End If
End Sub

Private Sub CmdProcesa_Click()
If Val(tc.Text) = 0 Then
  MsgBox "Debe ingresar al SAP y colocar el Tipo de Cambio del Día."
  Exit Sub
End If
fracopialista.Visible = False
loc_stop = ""
If Trim(CmdProcesa.Caption) = "Detener" Then
 loc_stop = "A"
 Exit Sub
End If
If Val(tc.Text) = 0 Then
  MsgBox "Definir el Tipo de Cambio del Dia: " & LK_FECHA_DIA, 48, Pub_Titulo
  Exit Sub
End If
If Trim(Left(cmdcia.Text, 2)) = "" Then
  MsgBox "Seleccione Compañia", 48, Pub_Titulo
  Exit Sub
End If
CmdProcesa.Caption = "Detener"
DoEvents

 VAR_ACTIVAR = 0
 
 DoEvents
 Grid_Arti.Visible = False
 SALIR.Enabled = False
 Screen.MousePointer = 13
 DoEvents
 PROCESAR_DATOS
 DoEvents
 Screen.MousePointer = 0
 SALIR.Enabled = True
 If Grid_Arti.Rows < 2 Then
    CmdProcesa.Caption = "&Listar  Articulo (s)"
    loc_stop = ""
    Exit Sub
 End If
 If Val(tc.Text) = 0 Then
   tc.Text = "1.00"
 End If
 If Grid_Arti.Rows = 3 Then
  Grid_Arti.TextMatrix(1, 0) = Left(Grid_Arti.TextMatrix(1, 0), 8) & " (" & Grid_Arti.Rows - 2 & ")"
 Else
  Grid_Arti.TextMatrix(1, 0) = Grid_Arti.TextMatrix(1, 0) & "(" & Grid_Arti.Rows - 2 & ")"
 End If
 CmdProcesa.Caption = "&Listar  Articulo (s)"
 loc_stop = ""
 grid_det.Enabled = False
 grid_compras.Enabled = False
 CmdGrabar.Enabled = False
 Grid_Arti.Visible = True
 Grid_Arti.Enabled = True
 Grid_Arti.SetFocus
End Sub

Private Sub CmdProcesa_GotFocus()
If loc_unid = "A" Then
 Exit Sub
End If
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
grid_det.Cols = 1
grid_det.Rows = 1
CmdGrabar.Enabled = False
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 3
grid_compras.Enabled = False
cmdcompras.Enabled = False

End Sub


Private Sub Command1_Click()
Stop
Stop
Stop


pub_cadena = "select ITM1.itemcode as codart ,ITM1.Price as precioart  from ITM1 , OPLN WHERE(ITM1.PriceList =  OPLN.ListNum)  AND OPLN.U_SYP_MON = 'US$'  AND  OPLN.U_SYP_TIPO = 'PM'   AND OPLN.U_SYP_SEDE = '02'"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
Do Until X.EOF
  DoEvents
  Command1.Caption = X.AbsolutePosition
  pub_cadena = "update ITM1 set ITM1.Price = " & Nulo_Valor0(X!precioart) & " from ITM1 , OPLN WHERE(ITM1.PriceList =  OPLN.ListNum)  AND OPLN.U_SYP_MON = 'US$'  AND  OPLN.U_SYP_TIPO = 'PM'   AND OPLN.U_SYP_SEDE = '07' AND  ITM1.itemcode = '" & X!codart & "'"
  CN.Execute pub_cadena
X.MoveNext
Loop

MsgBox "Termino"

End Sub

Private Sub fami_Click()
Dim wpos As Integer
Dim WFAMI2 As Integer
If Trim(fami.Text) = "" Then
 subfami.Clear
 Exit Sub
End If
Screen.MousePointer = 11
wpos = subfami.ListIndex
WFAMI2 = Val(Trim(Right(fami.Text, 6)))
FAMI_SUBFAM WFAMI2
On Error GoTo sigue
subfami.ListIndex = wpos
Screen.MousePointer = 0
Exit Sub
sigue:
Resume Next

End Sub

Private Sub Form_Activate()
For fila = 0 To cmdcia.ListCount - 1
  If Left(cmdcia.List(fila), 2) = LK_CODCIA Then
   cmdcia.ListIndex = fila
   Exit For
  End If
Next fila
cmdmoneda.ListIndex = 0
cmbopmm.ListIndex = 0
Option1_Click 1
End Sub

Private Sub Form_Load()
Dim wtcambio As Currency
Dim xcuenta As Integer
Dim fech As String
Dim wmes As String * 10
Dim VARX As String
Dim r As Integer
Dim WT As Integer

wnormal = 1 ' Siempre calida Normal es codigo 1

Flag_Change = "A"
Flag_Inicial = ""
'pub_cadena = "SELECT * FROM PRECIOS WHERE PRE_CODCIA = ? AND PRE_CODART = ? AND PRE_FLAG_UNIDAD = ? ORDER BY PRE_CODART"
'Set PRE_UNIDADES = CN.CreateQuery("", pub_cadena)
'PRE_UNIDADES(0) = 0
'PRE_UNIDADES(1) = 0
'PRE_UNIDADES(2) = 0
'Set preuni_llave = PRE_UNIDADES.OpenResultset(rdOpenKeyset, rdConcurReadOnly)

'pub_cadena = "SELECT * FROM PRECIOS WHERE PRE_CODCIA = ? AND PRE_CODART = ?  ORDER BY PRE_CODART, PRE_SECUENCIA"
'Set PRE_UNIDADES2 = CN.CreateQuery("", pub_cadena)
'PRE_UNIDADES2(0) = 0
'PRE_UNIDADES2(1) = 0
'Set preuni_llave2 = PRE_UNIDADES2.OpenResultset(rdOpenKeyset, rdConcurValues)

'pub_cadena = "SELECT * FROM CLIENTES WHERE CLI_CP = 'P'  AND CLI_CODCIA = ? ORDER BY CLI_NOMBRE"
'Set PSPRO_V = CN.CreateQuery("", pub_cadena)
'PSPRO_V(0) = 0
'Set PRO_V = PSPRO_V.OpenResultset(rdOpenKeyset, rdConcurReadOnly)
'PSPRO_V(0) = LK_CODCIA
'PRO_V.Requery
'Do Until PRO_V.EOF
'    PROV.AddItem PRO_V!CLI_NOMBRE & String(15, " ") & PRO_V!cli_codclie
'    PRO_V.MoveNext
'Loop
'PROV.Visible = False
'PUB_CODCIA = LK_CODCIA
'If LK_EMP_PTO = "A" Then
'    PUB_CODCIA = "00"
'End If
LLENADOS_DIVI lineas
LLENADOS_SUBDIVI listapro, 1
LLENADOS_GRUPO lstgrupos

ListView1.Visible = False
txt_key.Visible = True
lineas.Visible = False
listapro.Visible = False
PROV.Visible = False
Label1.Visible = True
Label1.Caption = "Codigo :"
Label2.Visible = False
CABEZA_ARTI
CABEZA_DET
txt_key.MaxLength = 15
'SQ_OPER = 2
'PUB_TIPREG = 45
'PUB_CODCIA = LK_CODCIA
'LEER_TAB_LLAVE
'Do Until tab_mayor.EOF
'  Label3(tab_mayor!TAB_NUMTAB - 1).Caption = Trim(tab_mayor!TAB_NOMLARGO)
'  loc_comis(tab_mayor!TAB_NUMTAB) = Trim(tab_mayor!TAB_NOMLARGO)
'  tab_mayor.MoveNext
'Loop
'PUB_CAL_INI = LK_FECHA_DIA
'PUB_CAL_FIN = LK_FECHA_DIA
'pu_codcia = LK_CODCIA
'PUB_CODCIA = LK_CODCIA
'SQ_OPER = 1
'LEER_CAL_LLAVE
tc.Text = "1.00"
'If Not cal_llave.EOF Then
'  tc.Text = Nulo_Valor0(cal_llave!cal_tipo_cambio)
'End If


pub_cadena = "SELECT * FROM [@SYP_SEDE] AS TABSEDES "
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
 cmdcia.Clear
 Do Until X.EOF
 
 cmdcia.AddItem X!code & " - " & Trim(X!Name)
 X.MoveNext
 Loop
 
 

pub_cadena = "Select rate from ortt where currency = 'US$' and convert(nvarchar, ratedate, 112) = convert(nvarchar, getdate(), 112)"
Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
If X.EOF Then
wtcambio = 0
Else
wtcambio = Nulo_Valor0(X!Rate)
End If

tc.Text = Val(wtcambio)
 
 
 
End Sub

Private Sub Grid_Arti_DblClick()
If ListUnidad.Visible Then
 ListUnidad.Visible = False
 loc_unid = ""
 Exit Sub
End If
Grid_Arti_KeyPress 13
End Sub

Private Sub Grid_Arti_EnterCell()
If Flag_Inicial = "A" Then
 Exit Sub
End If
If LK_EMP = "PIU" And Grid_Arti.Col >= 5 Then
  ElGrid_EnterCell Grid_Arti, textovar
End If
If Grid_Arti.Col >= 11 Then
 ElGrid_EnterCell Grid_Arti, textovar
End If

lblporcentajes.Caption = Grid_Arti.TextMatrix(Grid_Arti.Row, 21)
lblhora.Caption = Grid_Arti.TextMatrix(Grid_Arti.Row, 22)



End Sub

Private Sub Grid_Arti_GotFocus()
fracopialista.Visible = False
If ListUnidad.Visible Then
 ListUnidad.Visible = False
 loc_unid = ""
 Exit Sub
End If
If loc_unid = "A" Then
 loc_unid = ""
 Exit Sub
End If
 If grid_det.Enabled Then
   grid_det.Cols = 1
   grid_det.Rows = 1
   grid_det.Clear
   CmdGrabar.Enabled = False
   grid_det.Enabled = False
   CmdGrabar.Enabled = False
   Grid_Arti.Row = loc_fila
   For fila = -6 To -1
     Grid_Arti.Col = fila * -1
     Grid_Arti.CellForeColor = QBColor(0)
     Grid_Arti.CellBackColor = QBColor(15)
   Next fila
   grid_compras.Clear
   grid_compras.Enabled = False
   cmdcompras.Enabled = False
   Grid_Arti.SetFocus
 End If

End Sub


Private Sub Grid_Arti_KeyDown(KeyCode As Integer, Shift As Integer)
If KeyCode = 46 Then
 If Grid_Arti.Rows >= 4 Then Grid_Arti.RemoveItem Grid_Arti.Row
End If
If KeyCode = 32 Then
  If Grid_Arti.Col = 1 Then
    If Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 1)) = "" Then
       Exit Sub
    End If
    Dim wsUnidad As String * 15
    Dim wsEquiv As String * 5
    'pub_cadena = "SELECT * FROM PRECIOS WHERE PRE_CODCIA = ? AND PRE_CODART = ? ORDER BY PRE_CODART, PRE_SECUENCIA"
    'Set PRE_UNIDADES2 = CN.CreateQuery("", pub_cadena)
    'Set preuni_llave2 = PRE_UNIDADES2.OpenResultset(rdOpenKeyset, rdConcurReadOnly)
    PRE_UNIDADES2(0) = LK_CODCIA
    PRE_UNIDADES2(1) = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 7))
    preuni_llave2.Requery
    If preuni_llave2.EOF Then
     Exit Sub
    End If
    ListUnidad.Clear
    ListUnidad.Visible = True
    Do Until preuni_llave2.EOF
     wsUnidad = Trim(preuni_llave2!pre_UNIDAD)
     wsEquiv = Str(preuni_llave2!pre_equiv)
     ListUnidad.AddItem wsUnidad & "   " & wsEquiv & String(40, " ") & preuni_llave2!pre_secuencia
     preuni_llave2.MoveNext
    Loop
    loc_unid = "A"
    ListUnidad.ListIndex = 0
    ListUnidad.SetFocus
  End If
 Exit Sub
End If
If Flag_Inicial = "A" Then
 Exit Sub
End If
If (Grid_Arti.Col = 5 Or Grid_Arti.Col = 6) Or Grid_Arti.Col >= 11 And Grid_Arti.Col <= 17 Then
 loc_unid = "A"
 ElGrid_KeyDown Grid_Arti, textovar, KeyCode
 loc_unid = ""
End If
End Sub

Private Sub Grid_Arti_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
  If txt_key.Visible = True Then
     txt_key.SetFocus
  End If
  If PROV.Visible = True Then
     PROV.SetFocus
  End If
  If lineas.Visible = True Then
     lineas.SetFocus
  End If
  Exit Sub
End If
If KeyAscii = 13 Then
   'grid_det.Col = 4
    If Grid_Arti.Col = 4 Or Grid_Arti.Col = 5 Then
    Else
    Exit Sub
    End If
    textovar.Left = Grid_Arti.Left + Grid_Arti.CellLeft
    textovar.Width = Grid_Arti.CellWidth
    textovar.Height = Grid_Arti.CellHeight
    textovar.Top = Grid_Arti.Top + Grid_Arti.CellTop
    textovar.Text = Grid_Arti.TextMatrix(Grid_Arti.Row, Grid_Arti.Col)
    textovar.Visible = True
    Azul textovar, textovar
    textovar.SetFocus
End If
If Flag_Inicial = "A" Then
 Exit Sub
End If
loc_unid = "A"
'ElGrid_KeyPress Grid_Arti, textovar, KeyAscii
loc_unid = ""
End Sub

Private Sub Grid_Arti_LeaveCell()
If Flag_Inicial = "A" Then
 Exit Sub
End If
If Grid_Arti.Col >= 11 Then
 ElGrid_LeaveCell Grid_Arti, textovar
End If
If LK_EMP = "PIU" And (Grid_Arti.Col = 5 Or Grid_Arti.Col = 6) Then
 ElGrid_LeaveCell Grid_Arti, textovar
End If

End Sub

Private Sub grid_det_Click()
If loc_flag_precios <> "A" Then
 Exit Sub
End If
ElGrid_Click grid_det, textovar
End Sub

Private Sub grid_det_DblClick()
If loc_flag_precios <> "A" Then
 Exit Sub
End If
If Flag_Inicial = "A" Then
 Exit Sub
End If
If grid_det.Col = 3 Then Exit Sub
ElGrid_DblClick grid_det, textovar
End Sub

Private Sub grid_det_EnterCell()
If loc_flag_precios <> "A" Then
 Exit Sub
End If
If Flag_Inicial = "A" Then
 Exit Sub
End If
ElGrid_EnterCell grid_det, textovar
End Sub

Private Sub grid_det_GotFocus()
If loc_flag_precios <> "A" Then
 Exit Sub
End If
If Flag_Inicial = "A" Then
 Exit Sub
End If
ElGrid_GotFocus grid_det, textovar
'grid_det.Row = loc_fila
'grid_det.Col = loc_colum

End Sub

Private Sub grid_det_KeyDown(KeyCode As Integer, Shift As Integer)
If loc_flag_precios <> "A" Then
 Exit Sub
End If
If grid_det.Col = 3 Then Exit Sub
ElGrid_KeyDown grid_det, textovar, KeyCode
End Sub

Private Sub grid_det_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
  Grid_Arti.Enabled = True
  LBLARTI.Caption = ""
  grid_compras.Clear
  grid_compras.Enabled = False
  cmdcompras.Enabled = False
  CmdGrabar.Enabled = False
  grid_det.Clear
  grid_det.Cols = 1
  grid_det.Rows = 1
  grid_det.Enabled = False
  For fila = -6 To -1
     Grid_Arti.Col = fila * -1
     Grid_Arti.CellForeColor = QBColor(0)
     Grid_Arti.CellBackColor = QBColor(15)
  Next fila
  
  grid_det.Enabled = False
  Grid_Arti.SetFocus
  Exit Sub
End If
If loc_flag_precios <> "A" Then
 Exit Sub
End If
If grid_det.Col = 3 Then Exit Sub

ElGrid_KeyPress grid_det, textovar, KeyAscii, 13
End Sub

Private Sub grid_det_LeaveCell()
If loc_flag_precios <> "A" Then
 Exit Sub
End If
If Flag_Inicial = "A" Then
 Exit Sub
End If
If Flag_Change <> "A" Then
  If grid_det.Col = 3 Then ' costo base
    If LK_FLAG_CALCULO = "A" Then
      CALCULAR Val(grid_det.TextMatrix(grid_det.Row, 3))
    Else
      CALCULAR_OTRO Val(grid_det.TextMatrix(grid_det.Row, 3))
    End If
  End If
  If grid_det.Col = 5 Or grid_det.Col = 7 Or grid_det.Col = 9 Or grid_det.Col = 11 Or grid_det.Col = 13 Then ' costo PORCENTAJE
    CALCULAR_POR Val(grid_det.TextMatrix(grid_det.Row, grid_det.Col)), grid_det.Col
  End If
  If grid_det.Col = 4 Or grid_det.Col = 6 Or grid_det.Col = 8 Or grid_det.Col = 10 Or grid_det.Col = 12 Then ' costo PORCENTAJE
    CALCULAR_PRE Val(grid_det.TextMatrix(grid_det.Row, grid_det.Col)), grid_det.Col
  End If
  Flag_Change = "A"
End If

ElGrid_LeaveCell grid_det, textovar
End Sub


Private Sub lineas_Click()
Dim wpos As Integer
Dim WFAMI2 As Integer
If Trim(lineas.Text) = "" Then
 listapro.Clear
 Exit Sub
End If
Screen.MousePointer = 11
wpos = listapro.ListIndex
WFAMI2 = Val(Trim(Right(lineas.Text, 6)))
'LLENADO_SUBFAM WFAMI2
LLENADOS_SUBDIVI listapro, WFAMI2
On Error GoTo sigue
listapro.ListIndex = wpos
Screen.MousePointer = 0
Exit Sub
sigue:
Resume Next

End Sub

Private Sub lineas_DblClick()
lineas_KeyPress 13
End Sub

Private Sub lineas_GotFocus()
fracopialista.Visible = False
If loc_unid = "A" Then
 Exit Sub
End If
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
LBLARTI.Caption = ""
grid_det.Cols = 1
grid_det.Rows = 1
CmdGrabar.Enabled = False
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 1
grid_compras.Cols = 1
grid_compras.Clear
grid_compras.Enabled = False
cmdcompras.Enabled = False

End Sub

Private Sub lineas_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then
  Exit Sub
End If
CmdProcesa_Click
End Sub


Private Sub listapro_DblClick()
listapro_KeyPress 13
End Sub

Private Sub listapro_GotFocus()
fracopialista.Visible = False
If loc_unid = "A" Then
 Exit Sub
End If
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
LBLARTI.Caption = ""
grid_det.Cols = 1
grid_det.Rows = 1
CmdGrabar.Enabled = False
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 3
grid_compras.Enabled = False
cmdcompras.Enabled = False

End Sub

Private Sub listapro_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then
Exit Sub
End If
CmdProcesa_Click
End Sub

Private Sub ListUnidad_DblClick()
ListUnidad_KeyPress 13
End Sub

Private Sub ListUnidad_KeyPress(KeyAscii As Integer)
On Error GoTo SALE
If KeyAscii = 27 Then
 Grid_Arti.SetFocus
 ListUnidad.Visible = False
 loc_unid = ""
 Exit Sub
End If
If KeyAscii <> 13 Then
 Exit Sub
End If
If Trim(ListUnidad.Text) = "" Then
 Exit Sub
End If
 Dim wsUnidad As String * 15
 Dim wsEquiv As Currency
 Dim wsCosto As Currency
 loc_unid = "A"
 preuni_llave2.MoveFirst
 If preuni_llave2.EOF Then
  Exit Sub
 End If
 Screen.MousePointer = 11
 Do Until preuni_llave2.EOF
  If preuni_llave2!PRE_FLAG_UNIDAD = "A" Then
    preuni_llave2.Edit
    preuni_llave2!PRE_FLAG_UNIDAD = " "
    preuni_llave2.Update
  End If
  If preuni_llave2!pre_secuencia = Val(Right(ListUnidad.Text, 4)) Then
    preuni_llave2.Edit
    preuni_llave2!PRE_FLAG_UNIDAD = "A"
    preuni_llave2.Update
    Grid_Arti.TextMatrix(Grid_Arti.Row, 1) = Trim(preuni_llave2!pre_UNIDAD)
    Grid_Arti.TextMatrix(Grid_Arti.Row, 2) = Format(Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 9)) * preuni_llave2!pre_equiv, "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 3) = Format(Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) * preuni_llave2!pre_equiv, "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 4) = Format(preuni_llave2!PRE_costo, "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 5) = preuni_llave2!PRE_POR1
    Grid_Arti.TextMatrix(Grid_Arti.Row, 6) = preuni_llave2!pre_pre1
    Grid_Arti.TextMatrix(Grid_Arti.Row, 7) = preuni_llave2!PRE_CODART
    Grid_Arti.TextMatrix(Grid_Arti.Row, 8) = preuni_llave2!pre_equiv
    Grid_Arti.TextMatrix(Grid_Arti.Row, 11) = Format((Grid_Arti.TextMatrix(Grid_Arti.Row, 19) / preuni_llave2!pre_equiv), "0.00")
    Grid_Arti.TextMatrix(Grid_Arti.Row, 12) = Format((Grid_Arti.TextMatrix(Grid_Arti.Row, 20) / preuni_llave2!pre_equiv), "0.00")
    
  End If
 preuni_llave2.MoveNext
 Loop
 Grid_Arti.SetFocus
 Screen.MousePointer = 0
 ListUnidad.Visible = False
loc_unid = ""
Exit Sub
SALE:
 MsgBox Err.Description + ", Intente Nuevamente ", 48, Pub_Titulo
End Sub

Private Sub ListUnidad_LostFocus()
ListUnidad.Visible = False
End Sub

Private Sub ListView1_DblClick()
 loc_key = ListView1.SelectedItem.Index
 txt_key.Text = Trim(ListView1.ListItems.Item(loc_key).Text) & " "
 'txt_key_KeyPress 13

End Sub

Private Sub ListView1_GotFocus()
If loc_key <> 0 Then
 Set ListView1.SelectedItem = ListView1.ListItems(loc_key)
 ListView1.ListItems.Item(loc_key).Selected = True
 ListView1.ListItems.Item(loc_key).EnsureVisible
End If

End Sub

Private Sub ListView1_ItemClick(ByVal Item As ComctlLib.ListItem)
If loc_key <> 0 Then
 loc_key = ListView1.SelectedItem.Index
 txt_key.Text = Trim(ListView1.ListItems.Item(loc_key).Text) & " "
End If

End Sub

Private Sub ListView1_KeyPress(KeyAscii As Integer)
If KeyAscii = 27 Then
 txt_key.Text = ""
End If
If KeyAscii <> 13 Then
 Exit Sub
End If
'txt_key_KeyPress 13
End Sub


Private Sub lstgrupos_GotFocus()
fracopialista.Visible = False
End Sub

Private Sub Option1_Click(Index As Integer)
If Option1(0).Value = True Then
   lblopcion.Caption = ""
   txt_key.Text = ""
   txt_key.Visible = True
   lineas.Visible = False
   listapro.Visible = False
   PROV.Visible = False
   Label1.Visible = True
   Label1.Caption = "Codigo :"
   Label2.Visible = False
   txt_key.SetFocus
ElseIf Option1(1).Value = True Then
   lblopcion.Caption = ""
   txt_key.Text = ""
   lineas.Visible = True
   listapro.Visible = True
   If listapro.ListCount > 0 Then
     listapro.ListIndex = -1
   End If
   If lineas.ListCount > 0 Then
      lineas.ListIndex = -1
   End If
   PROV.Visible = False
   Label1.Visible = True
   Label1.Caption = "Familia :"
   Label2.Visible = True
   lineas.SetFocus
ElseIf Option1(2).Value = True Then
   For I = 0 To PROV.ListCount - 1
      PROV.Selected(I) = False
   Next I
   lblopcion.Caption = ""
   txt_key.Text = ""
   lineas.Visible = False
   listapro.Visible = False
   PROV.Visible = True
   Label1.Caption = "Proveedor"
   Label1.Visible = True
   Label2.Visible = False
   txt_key.Visible = False
   PROV.SetFocus
End If

End Sub

Private Sub Option1_GotFocus(Index As Integer)
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
LBLARTI.Caption = ""
grid_det.Cols = 1
grid_det.Rows = 1
CmdGrabar.Enabled = False
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 1
grid_compras.Cols = 1
grid_compras.Clear
grid_compras.Enabled = False
cmdcompras.Enabled = False
End Sub

Private Sub preliminar_Click()
Dim cam_llave As rdoResultset
Dim CAM_PRECIO As rdoQuery
Dim WS_FAMI As String
Dim WVER1 As String
Dim WVER2 As String
gridp.Cols = 3
gridp.Rows = 1
gridp.ColWidth(0) = 1500
gridp.ColWidth(1) = 900
gridp.ColWidth(2) = 900
gridp.TextMatrix(0, 0) = "Producto"
gridp.TextMatrix(0, 1) = "Mayor."
gridp.TextMatrix(0, 2) = "Minor."
gridp.ColWidth(1) = 900
gridp.ColWidth(2) = 900

WS_FAMI = Trim(Right(fami.Text, 8))

WVER1 = ""
For fila = 0 To subfami.ListCount - 1
  subfami.ListIndex = fila
  If subfami.Selected(fila) Then
    WVER1 = WVER1 & " ART_SUBFAM = " & Trim(Right(subfami.Text, 8)) & " OR"
  End If
Next fila
If WVER1 <> "" Then
    WVER1 = Mid(WVER1, 1, Len(WVER1) - 3)
End If

WVER2 = ""
For fila = 0 To grupo.ListCount - 1
  grupo.ListIndex = fila
  If grupo.Selected(fila) And Trim(grupo.Text) <> "" Then
    WVER2 = WVER2 & " ART_SUBGRU = " & Trim(Right(grupo.Text, 8)) & " OR"
  End If
Next fila
If WVER2 <> "" Then
    WVER2 = Mid(WVER2, 1, Len(WVER2) - 3)
End If


pub_cadena = "SELECT * FROM ARTI,PRECIOS WHERE (ART_CODCIA = PRE_CODCIA) AND (ART_KEY = PRE_CODART) AND ART_CODCIA = ? AND ART_FAMILIA = '" & WS_FAMI & "' "
If WVER1 <> "" Then
 pub_cadena = pub_cadena & " AND (" & WVER1 & ") "
End If
If WVER2 <> "" Then
 pub_cadena = pub_cadena & " AND (" & WVER2 & ") "
End If

'Debug.Print pub_cadena
Set CAM_PRECIO = CN.CreateQuery("", pub_cadena)
CAM_PRECIO(0) = 0
Set cam_llave = CAM_PRECIO.OpenResultset(rdOpenKeyset, rdConcurReadOnly)
CAM_PRECIO(0) = LK_CODCIA
cam_llave.Requery
Do Until cam_llave.EOF
  gridp.Rows = gridp.Rows + 1
  gridp.RowHeight(gridp.Rows - 1) = 285
  gridp.TextMatrix(gridp.Rows - 1, 0) = cam_llave!art_nombre
  gridp.TextMatrix(gridp.Rows - 1, 1) = cam_llave!pre_pre1
  gridp.TextMatrix(gridp.Rows - 1, 2) = cam_llave!PRE_PRE2
  cam_llave.MoveNext
Loop
gridp.Visible = True
End Sub

Private Sub PROV_GotFocus()
If loc_unid = "A" Then
 Exit Sub
End If
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
LBLARTI.Caption = ""
grid_det.Cols = 1
grid_det.Rows = 1
CmdGrabar.Enabled = False
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 1
grid_compras.Cols = 1
grid_compras.Clear
grid_compras.Enabled = False
cmdcompras.Enabled = False
End Sub

Private Sub PROV_KeyPress(KeyAscii As Integer)
If KeyAscii <> 13 Then
Exit Sub
End If
CmdProcesa_Click
End Sub

Private Sub salir_Click()
 Unload FrmPreUnidad
End Sub

Public Sub LLENADOS_SUBDIVI(cont As ListBox, tip As Integer)
    pub_cadena = "SELECT * FROM [@SYP_SUBDIVI] AS TABSUBDIV WHERE TABSUBDIV.U_SYP_DIVI = " & tip
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    cont.Clear
    Do Until X.EOF
        cont.AddItem X!Name & String(60, " ") & X!code
        X.MoveNext
    Loop
End Sub

Public Sub LLENADOS_DIVI(cont As ListBox)
    pub_cadena = "SELECT * FROM [@SYP_DIVISION] AS TABDIVISION"
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    cont.Clear
    Do Until X.EOF
        cont.AddItem X!Name & String(60, " ") & X!code
        X.MoveNext
    Loop
End Sub

Public Sub LLENADOS_GRUPO(cont As ListBox)
    pub_cadena = "SELECT * FROM [@SYP_CLASE] AS TABCLASE"
    Set X = CN.OpenResultset(pub_cadena, rdOpenKeyset, rdConcurValues) ' rdConcurReadOnly) ', rdConcurLock)
    cont.Clear
    Do Until X.EOF
        cont.AddItem X!Name & String(60, " ") & X!code
        X.MoveNext
    Loop
End Sub

Private Sub textovar_Change()
Grid_Arti.TextMatrix(Grid_Arti.Row, Grid_Arti.Col) = Format(textovar.Text, "0.00")
End Sub

Private Sub textovar_KeyDown(KeyCode As Integer, Shift As Integer)
Exit Sub
If grid_det.Enabled Then
 If KeyCode = 40 Or KeyCode = 37 Or KeyCode = 39 Or KeyCode = 38 Then
  If grid_det.Col = 4 Or grid_det.Col = 6 Or grid_det.Col = 8 Or grid_det.Col = 10 Or grid_det.Col = 12 Then
    If Val(textovar.Text) > 999.99 Or Val(textovar.Text) < 0 Then
       Azul textovar, textovar
       Beep
       KeyAscii = 0
      Exit Sub
     End If
   End If
 End If
 TEXTO_KeyDown grid_det, textovar, KeyCode, 13
Else
 loc_unid = "A"
 TEXTO_KeyDown Grid_Arti, textovar, KeyCode
End If
End Sub

Private Sub textovar_KeyPress(KeyAscii As Integer)
On Error GoTo SALESAP
SOLO_DECIMAL textovar, KeyAscii
If KeyAscii <> 13 Then Exit Sub
SQ_OPER = 1
pu_codcia = Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 12))
' PUB_CODART = Val(Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)))
PUB_SECUEN = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 11))
If Grid_Arti.Col = 5 Then
  pub_cadena = "Update ITM1 set ITM1.Price = " & Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 5)) & "   FROM ITM1, OPLN WHERE ITM1.ItemCode = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) & "' AND  (ITM1.PriceList =  OPLN.ListNum)  AND  (OPLN.U_SYP_MON = 'US$' AND OPLN.U_SYP_TIPO = 'PM' AND OPLN.U_SYP_SEDE = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 12)) & "')"
 CN.Execute pub_cadena
End If

If Grid_Arti.Col = 4 Then
  pub_cadena = "Update ITM1 set ITM1.Price = " & Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 4)) & "   FROM ITM1, OPLN WHERE ITM1.ItemCode = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) & "' AND  (ITM1.PriceList =  OPLN.ListNum)  AND  (OPLN.U_SYP_MON = 'US$' AND OPLN.U_SYP_TIPO = 'PV' AND OPLN.U_SYP_SEDE = '" & Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 12)) & "')"
 CN.Execute pub_cadena
End If


'MsgBox ""
'LEER_PRE_LLAVE
'If pre_llave.EOF Then
'  MsgBox "No Actualizo", 48, Pub_Titulo
'  Exit Sub
'End If
'pre_llave.Edit
'If Grid_Arti.Col = 4 Then
' If Trim(Left(cmdmoneda.Text, 1)) = "S" Then
'   pre_llave!pre_pre1 = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 4))
' Else
'  pre_llave!pre_pre11 = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 4))
' End If
'Else
 'If Trim(Left(cmdmoneda.Text, 1)) = "S" Then
 '  pre_llave!pre_pre5 = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 5))
 'Else
 ' pre_llave!pre_pre55 = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 5))
 'End If

'End If
'pre_llave.Update

textovar.Visible = False
If Grid_Arti.Rows = Grid_Arti.Row + 1 Then
Else
  Grid_Arti.Row = Grid_Arti.Row + 1
End If
Grid_Arti.SetFocus

Exit Sub
SALESAP:
MsgBox Err.Description
MsgBox "Informar ABRA !!!!!. Termino de Sistema"
End
End Sub

Private Sub textovar_LostFocus()
Exit Sub
If grid_det.Enabled Then
 TEXTO_LosFocus grid_det, textovar
Else
 loc_unid = "A"
 TEXTO_LosFocus Grid_Arti, textovar
End If
End Sub

Private Sub Txt_key_Change()
If txt_key.Text = "" Then
 lblopcion.Caption = ""
 VAR_ACTIVAR = 0
End If
End Sub

Private Sub txt_key_GotFocus()
'PRO_GOTFOCUS
End Sub

Private Sub txt_key_KeyDown(KeyCode As Integer, Shift As Integer)
Dim strFindMe As String
Dim itmFound As ListItem    ' Variable FoundItem.
If Not ListView1.Visible Then
 Exit Sub
End If
If KeyCode <> 40 And KeyCode <> 38 And KeyCode <> 34 And KeyCode <> 33 And txt_key.Text = "" Then
  loc_key = 1
  Set ListView1.SelectedItem = ListView1.ListItems(loc_key)
  ListView1.ListItems.Item(loc_key).Selected = True
  ListView1.ListItems.Item(loc_key).EnsureVisible
  GoTo fin
End If

If KeyCode = 40 Then  ' flecha abajo
  loc_key = loc_key + 1
  If loc_key > ListView1.ListItems.Count Then loc_key = ListView1.ListItems.Count
  GoTo POSICION
End If
If KeyCode = 38 Then
  loc_key = loc_key - 1
  If loc_key < 1 Then loc_key = 1
  GoTo POSICION
End If
If KeyCode = 34 Then
 loc_key = loc_key + 17
 If loc_key > ListView1.ListItems.Count Then loc_key = ListView1.ListItems.Count
 GoTo POSICION
End If
If KeyCode = 33 Then
 loc_key = loc_key - 17
 If loc_key < 1 Then loc_key = 1
 GoTo POSICION
End If
GoTo fin
POSICION:
  ListView1.ListItems.Item(loc_key).Selected = True
  ListView1.ListItems.Item(loc_key).EnsureVisible
  txt_key.Text = Trim(ListView1.ListItems.Item(loc_key).Text)
  DoEvents
  txt_key.SelStart = Len(txt_key.Text)
  DoEvents
fin:

End Sub
Public Sub CABEZA_ARTI()
Dim parte1
Dim parte2
Grid_Arti.FixedRows = 2
Grid_Arti.Cols = 23
Grid_Arti.ColWidth(0) = 5500 ' nombre
Grid_Arti.ColWidth(1) = 700 ' unidad
Grid_Arti.ColWidth(2) = 1 '700  'c.prom.
Grid_Arti.ColWidth(3) = 1 '700  ' c. Repos.
Grid_Arti.ColWidth(4) = 900  ' cos. base
Grid_Arti.ColWidth(5) = 900   'Precio 1
Grid_Arti.ColWidth(6) = 800    'Precio 2
Grid_Arti.ColWidth(7) = 800    'codigo articulo
Grid_Arti.ColWidth(8) = 800    'EQUIVALENCIA
Grid_Arti.ColWidth(9) = 800    'costo promedio
Grid_Arti.ColWidth(10) = 1    'costo reposicion
Grid_Arti.Visible = True
Grid_Arti.ColWidth(11) = 1
Grid_Arti.ColWidth(12) = 1
Grid_Arti.ColWidth(13) = 1
Grid_Arti.ColWidth(14) = 1
Grid_Arti.ColWidth(15) = 1
Grid_Arti.ColWidth(16) = 1
Grid_Arti.ColWidth(17) = 1
Grid_Arti.ColWidth(18) = 1
Grid_Arti.ColWidth(19) = 1
Grid_Arti.ColWidth(20) = 1
Grid_Arti.ColWidth(21) = 0 ' PORC Y TC
Grid_Arti.ColWidth(22) = 0 ' HORA FECHA
 

Grid_Arti.RowHeight(0) = 300
Grid_Arti.TextMatrix(0, 0) = ""
Grid_Arti.Col = 0
Grid_Arti.Row = 0
Grid_Arti.CellFontName = "Arial"
Grid_Arti.TextMatrix(0, 0) = "F2 = Editar / [Enter] = Precios"
Grid_Arti.CellTextStyle = 4
Grid_Arti.CellFontSize = 7
Grid_Arti.Row = 1
Grid_Arti.CellTextStyle = 3
Grid_Arti.CellFontBold = True


    

Grid_Arti.TextMatrix(1, 0) = "ARTICULOS "
Grid_Arti.TextMatrix(0, 1) = "Unidad"
Grid_Arti.TextMatrix(1, 1) = "Activa"
Grid_Arti.TextMatrix(0, 2) = "Precio"
Grid_Arti.TextMatrix(1, 2) = "Lista"
'Grid_Arti.TextMatrix(0, 3) = "Cos.C/IGV"
'Grid_Arti.TextMatrix(1, 3) = "Repos."

Grid_Arti.TextMatrix(0, 4) = "Precio"
Grid_Arti.TextMatrix(1, 4) = "Lista."

Grid_Arti.TextMatrix(0, 5) = "Precio"
Grid_Arti.TextMatrix(1, 5) = "Minim."

Grid_Arti.TextMatrix(0, 6) = "Costo"
Grid_Arti.TextMatrix(1, 6) = "Promed."

Grid_Arti.TextMatrix(0, 7) = "Por.Min"
Grid_Arti.TextMatrix(1, 7) = "(%)"

Grid_Arti.TextMatrix(0, 8) = "Stock"
Grid_Arti.TextMatrix(1, 8) = "Actual"
Grid_Arti.TextMatrix(0, 9) = "Stock"
Grid_Arti.TextMatrix(1, 9) = "Minin"

parte1 = ""
parte2 = ""
On Error GoTo sigue
If LK_EMP <> "PIU" Then
 parte1 = Left(Label3(0).Caption, Int(Len(Label3(0).Caption) / 2))
 parte2 = Mid(Label3(0).Caption, Int(Len(Label3(0).Caption) / 2) + 1, Len(Label3(0).Caption))
On Error GoTo 0
'Grid_Arti.TextMatrix(0, 5) = parte1
'Grid_Arti.COL = 5
'Grid_Arti.Row = 0
'Grid_Arti.CellTextStyle = 3
'Grid_Arti.CellAlignment = 7
'Grid_Arti.CellFontBold = True
'Grid_Arti.TextMatrix(1, 5) = "( % )  "
'Grid_Arti.TextMatrix(0, 6) = parte2
'Grid_Arti.COL = 6
'Grid_Arti.CellFontBold = True
'Grid_Arti.CellTextStyle = 3
'Grid_Arti.CellAlignment = 1
'Grid_Arti.TextMatrix(1, 6) = "  Valor"
'Else
'Grid_Arti.TextMatrix(1, 5) = Label3(0).Caption
'Grid_Arti.TextMatrix(1, 6) = Label3(1).Caption

End If
Exit Sub
sigue:
Resume Next
End Sub
Public Sub CABEZA_DET()
Flag_Inicial = "A"
grid_det.FixedRows = 1
grid_det.Cols = 14
grid_det.ColWidth(0) = 1100 ' unidad
grid_det.ColWidth(1) = 600 ' equivalencia
grid_det.ColWidth(2) = 700  'c. Repos.
grid_det.ColWidth(3) = 700  ' cos. base
grid_det.ColWidth(4) = 550   ' % 1
grid_det.ColWidth(5) = 650   ' p 1
grid_det.ColWidth(6) = 550   ' % 2
grid_det.ColWidth(7) = 650   ' p 2
grid_det.ColWidth(8) = 550   ' % 3
grid_det.ColWidth(9) = 650   ' p 3
grid_det.ColWidth(10) = 550   ' % 4
grid_det.ColWidth(11) = 650   ' p 4
grid_det.ColWidth(12) = 550   ' % 5
grid_det.ColWidth(13) = 650   ' p 5
grid_det.TextMatrix(0, 0) = "Unidades"
grid_det.TextMatrix(0, 1) = "Equiv."
grid_det.TextMatrix(0, 2) = "C.Rep."
grid_det.TextMatrix(0, 3) = " PROM."
grid_det.TextMatrix(0, 4) = "( % )  "
grid_det.TextMatrix(0, 5) = "  Valor"
grid_det.TextMatrix(0, 6) = "( % )  "
grid_det.TextMatrix(0, 7) = "  Valor"
grid_det.TextMatrix(0, 8) = "( % )  "
grid_det.TextMatrix(0, 9) = "  Valor"
grid_det.TextMatrix(0, 10) = "( % )  "
grid_det.TextMatrix(0, 11) = "  Valor"
grid_det.TextMatrix(0, 12) = "( % )  "
grid_det.TextMatrix(0, 13) = "  Valor"

Flag_Inicial = ""
End Sub

Public Sub LLENA_DETALLE()
Dim WSPOR As Currency
PRE_UNIDADES2(0) = LK_CODCIA
PRE_UNIDADES2(1) = Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 7))
preuni_llave2.Requery
If preuni_llave2.EOF Then
 MsgBox "Error de Unidades NO existe......", 48, Pub_Titulo
 Flag_Inicial = "X"
 Exit Sub
End If
fila = 0
grid_det.Clear
grid_det.Rows = 3
grid_det.Cols = 14
grid_det.FixedRows = 1
grid_det.FixedCols = 3
CABEZA_DET
grid_det.ColWidth(3) = 1  ' cos. base
grid_det.ColWidth(0) = 1800  ' cos. base
grid_det.ColAlignment(0) = 1
LBLARTI.Caption = Trim(Grid_Arti.TextMatrix(Grid_Arti.Row, 0))
Flag_Inicial = "A"
Do Until preuni_llave2.EOF
   fila = fila + 1
   grid_det.Rows = fila + 1
   grid_det.RowHeight(fila) = 285
   grid_det.Row = fila
   'grid_det.Col = 0
   'grid_det.CellFontBold = True
   grid_det.TextMatrix(fila, 0) = Trim(preuni_llave2!pre_UNIDAD)
   grid_det.TextMatrix(fila, 1) = preuni_llave2!pre_equiv
   'grid_det.TextMatrix(fila, 2) = Format(Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 10)) * preuni_llave2!PRE_EQUIV, "0.00")
   grid_det.TextMatrix(fila, 2) = Format((Nulo_Valor0(preuni_llave2!PRE_costo) * ((100 + LK_IGV) / 100)), "0.0000")
   grid_det.TextMatrix(fila, 3) = Format(Val(Grid_Arti.TextMatrix(Grid_Arti.Row, 9)) * preuni_llave2!pre_equiv, "0.00")
   grid_det.Col = 4
   grid_det.CellForeColor = QBColor(9)
   If Val(grid_det.TextMatrix(fila, 2)) <> 0 Then WSPOR = (Nulo_Valor0(preuni_llave2!pre_pre1) * 100) / Val(grid_det.TextMatrix(fila, 2)) - 100
   grid_det.TextMatrix(fila, 4) = Format(WSPOR, "0.00") ' Nulo_Valor0(preuni_llave2!PRE_POR1)
   grid_det.TextMatrix(fila, 5) = Nulo_Valor0(preuni_llave2!pre_pre1)
   grid_det.Col = 6
   grid_det.CellForeColor = QBColor(9)
   If Val(grid_det.TextMatrix(fila, 2)) <> 0 Then WSPOR = (Nulo_Valor0(preuni_llave2!PRE_PRE2) * 100) / Val(grid_det.TextMatrix(fila, 2)) - 100
   grid_det.TextMatrix(fila, 6) = Format(WSPOR, "0.00")
   grid_det.TextMatrix(fila, 7) = Nulo_Valor0(preuni_llave2!PRE_PRE2)
   grid_det.Col = 8
   grid_det.CellForeColor = QBColor(9)
   If Val(grid_det.TextMatrix(fila, 2)) <> 0 Then WSPOR = (Nulo_Valor0(preuni_llave2!PRE_PRE3) * 100) / Val(grid_det.TextMatrix(fila, 2)) - 100
   grid_det.TextMatrix(fila, 8) = Format(WSPOR, "0.00")
   grid_det.TextMatrix(fila, 9) = Nulo_Valor0(preuni_llave2!PRE_PRE3)
   grid_det.Col = 10
   grid_det.CellForeColor = QBColor(9)
   If Val(grid_det.TextMatrix(fila, 2)) <> 0 Then WSPOR = (Nulo_Valor0(preuni_llave2!PRE_PRE4) * 100) / Val(grid_det.TextMatrix(fila, 2)) - 100
   grid_det.TextMatrix(fila, 10) = Format(WSPOR, "0.00")
   grid_det.TextMatrix(fila, 11) = Nulo_Valor0(preuni_llave2!PRE_PRE4)
   grid_det.Col = 12
   grid_det.CellForeColor = QBColor(9)
   If Val(grid_det.TextMatrix(fila, 2)) <> 0 Then WSPOR = (Nulo_Valor0(preuni_llave2!pre_pre5) * 100) / Val(grid_det.TextMatrix(fila, 2)) - 100
   grid_det.TextMatrix(fila, 12) = Format(WSPOR, "0.00")
   grid_det.TextMatrix(fila, 13) = Nulo_Valor0(preuni_llave2!pre_pre5)
   preuni_llave2.MoveNext
Loop
Flag_Inicial = ""
grid_det.Row = 1
grid_det.Col = 3
grid_det.SetFocus
End Sub

Public Sub ElGrid_Click(wsGrid As MSFlexGrid, wsTexto As TextBox)
If wsGrid.CellWidth < 0 Then
Exit Sub
End If
wsTexto.Left = wsGrid.Left + wsGrid.CellLeft
wsTexto.Width = wsGrid.CellWidth
wsTexto.Top = wsGrid.Top + wsGrid.CellTop
wsTexto.Tag = wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)
wsTexto.Text = wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)
wsTexto.Visible = False

End Sub
Public Sub ElGrid_EnterCell(wsGrid As MSFlexGrid, wsTexto As TextBox, Optional Bloq1, Optional Bloq2, Optional Bloq3, Optional Bloq4, Optional Bloq5)
If wsGrid.CellWidth < 0 Then
'  wsGrid.SetFocus
 Exit Sub
End If
wsGrid.CellBackColor = QBColor(7)
'wsGrid.CellBackColor = QBColor(1)
'wsGrid.CellForeColor = QBColor(15)
wsTexto.Left = wsGrid.Left + wsGrid.CellLeft
wsTexto.Width = wsGrid.CellWidth
wsTexto.Top = wsGrid.Top + wsGrid.CellTop
wsTexto.Tag = wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)
wsTexto.Text = wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)
Flag_Bloq = ""
If Not IsMissing(Bloq1) Then
  If wsGrid.Col = Bloq1 Then
    Flag_Bloq = "A"
  End If
End If
If Not IsMissing(Bloq2) Then
  If wsGrid.Col = Bloq2 Then
    Flag_Bloq = "A"
  End If
End If
If Not IsMissing(Bloq3) Then
  If wsGrid.Col = Bloq3 Then
    Flag_Bloq = "A"
  End If
End If
If Not IsMissing(Bloq4) Then
  If wsGrid.Col = Bloq4 Then
    Flag_Bloq = "A"
  End If
End If
If Not IsMissing(Bloq5) Then
  If wsGrid.Col = Bloq5 Then
    Flag_Bloq = "A"
  End If
End If

End Sub
Public Sub ElGrid_KeyDown(wsGrid As MSFlexGrid, wsTexto As TextBox, wsKeyCode)
Flag_F2 = ""
If Flag_Bloq = "A" Then
  wsKeyCode = 0
  Exit Sub
End If

If wsKeyCode <> 113 Then
 Exit Sub
End If
If wsTexto.Visible = False Then
  Flag_F2 = "A"
  ElGrid_DblClick wsGrid, wsTexto
End If
End Sub
Public Sub ElGrid_KeyPress(wsGrid As MSFlexGrid, wsTexto As TextBox, wsKeyAscii, Optional SaltaCol)
If wsKeyAscii = 27 Then
 Exit Sub
End If
If wsKeyAscii = 9 Or wsKeyAscii = 13 Then
  If Not IsMissing(SaltaCol) Then
    If wsGrid.Col = SaltaCol And wsGrid.Row <> wsGrid.Rows - 1 Then
       wsGrid.Row = wsGrid.Row + 1
       wsGrid.Col = wsGrid.FixedCols
       Exit Sub
    End If
    
  End If
  If wsGrid.Col <> wsGrid.Cols - 1 Then
    wsGrid.Col = wsGrid.Col + 1
  End If
  Exit Sub
End If
If Flag_Bloq = "A" Then
 wsKeyAscii = 0
 Exit Sub
End If

Dim cade


wsTexto.Text = ""
wsTexto.Visible = True
cade = UCase(Chr(wsKeyAscii))
'wsTexto.text = cade
If wsTexto.Enabled = True And wsTexto.Visible = True Then
   wsTexto.SetFocus
   wsTexto.SelStart = 0
   wsTexto.SelLength = Len(wsTexto)
End If
Flag_Change = "A"
'cade = Chr(wsKeyAscii)
SendKeys cade, True
wsTexto.SelStart = Len(wsTexto)

'wsTexto.text = ""
'wsTexto.Visible = True
'cade = Chr(wsKeyAscii)
'wsTexto.text = cade
'If wsTexto.Enabled = True And wsTexto.Visible = True Then
'   wsTexto.SetFocus
'   wsTexto.SelStart = 0
'   wsTexto.SelLength = Len(wsTexto)
'End If
'Flag_Change = "A"
'cade = Chr(wsKeyAscii)
'SendKeys cade, True
'wsTexto.SelStart = Len(wsTexto)







End Sub
Private Sub ElGrid_LeaveCell(wsGrid As MSFlexGrid, wsTexto As TextBox)
If Flag_Consis = "A" Then
 'wsTexto.FontBold = True
' wsTexto.ForeColor = QBColor(12)
 
 wsTexto.Visible = True
 If wsTexto.Enabled = True And wsTexto.Visible = True Then
   wsTexto.SetFocus
   wsTexto.SelStart = 0
   wsTexto.SelLength = Len(wsTexto)
 End If
 Exit Sub
End If
wsGrid.CellBackColor = QBColor(15)
If Left(Trim(wsGrid.Text), 1) = "-" Then
' wsGrid.CellForeColor = QBColor(12)
' wsGrid.CellBackColor = QBColor(15)
Else
' wsGrid.CellBackColor = QBColor(15)
' wsGrid.CellForeColor = QBColor(0)
End If
'wsGrid.CellFontBold = False
End Sub
Private Sub ElGrid_DblClick(wsGrid As MSFlexGrid, wsTexto As TextBox)
If Flag_Bloq = "A" Then
  Exit Sub
End If
'wsTexto.FontBold = True
'wsTexto.ForeColor = QBColor(12)
wsTexto.Visible = True
If wsTexto.Enabled = True And wsTexto.Visible = True Then
   wsTexto.SetFocus
   wsTexto.SelStart = 0
   wsTexto.SelLength = Len(wsTexto)
End If
End Sub
Private Sub ElGrid_GotFocus(wsGrid As MSFlexGrid, wsTexto As TextBox)
ElGrid_Click wsGrid, wsTexto
End Sub
Private Sub TEXTO_LosFocus(wsGrid As MSFlexGrid, wsTexto As TextBox)
ElGrid_Click wsGrid, wsTexto
End Sub
Public Sub TEXTO_KeyDown(wsGrid As MSFlexGrid, wsTexto As TextBox, wsKeyCode As Integer, Optional SaltaCol)
If wsKeyCode = 40 Or wsKeyCode = 37 Or wsKeyCode = 39 Or wsKeyCode = 38 Then
 If Flag_F2 = "A" Then
   Exit Sub
 End If
 If Flag_Consis = "A" Then
   wsTexto.SetFocus
   wsTexto.SelStart = 0
   wsTexto.SelLength = Len(wsTexto)
   Beep
   Exit Sub
 End If
 Flag_Change = ""
 If wsGrid.Col >= 13 And wsGrid.Col <= 17 Then
   If Val(wsTexto.Text) > 999.99 Then
    Exit Sub
   End If
 End If
 If wsGrid.Col = 18 Then
   If Len(Trim(wsTexto.Text)) > 17 Then
    Exit Sub
   End If
 End If
 If Trim(wsTexto.Text) = "." Or Trim(wsTexto.Text) = "" Then
  wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col) = "0.00"
 Else
  wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col) = Format(wsTexto.Text, "0.00")
 End If
 If FrmPreUnidad.grid_det.Enabled = False And FrmPreUnidad.Grid_Arti.Enabled Then
   If wsGrid.Col = 5 Or wsGrid.Col = 6 Then
      GRABA_POR Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 99
      GoTo sa
   End If
   If wsGrid.Col = 11 Then
     GRABA_DATO Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 1
   ElseIf wsGrid.Col = 12 Then
     GRABA_DATO Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 2
   ElseIf wsGrid.Col = 13 Then
     GRABA_POR Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 1
   ElseIf wsGrid.Col = 14 Then
     GRABA_POR Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 2
   ElseIf wsGrid.Col = 15 Then
     GRABA_POR Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 3
   ElseIf wsGrid.Col = 16 Then
     GRABA_POR Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 4
   ElseIf wsGrid.Col = 17 Then
     GRABA_POR Val(wsGrid.TextMatrix(wsGrid.Row, wsGrid.Col)), 5
   End If
 End If
sa:
 Flag_Bloq = ""
 wsTexto.Visible = False
 If wsKeyCode = 40 Then ' ABAJO
  If wsGrid.Row <> wsGrid.Rows - 1 Then
     wsGrid.Row = wsGrid.Row + 1
  End If
 End If
 If wsKeyCode = 38 Then ' arriba
  If wsGrid.Row <> wsGrid.FixedRows Then
     wsGrid.Row = wsGrid.Row - 1
  End If
 End If
 If wsKeyCode = 37 Then ' isquierda
  If wsGrid.Col <> wsGrid.FixedCols Then
     wsGrid.Col = wsGrid.Col - 1
  End If
 End If
 If wsKeyCode = 39 Then ' derecha
  If Not IsMissing(SaltaCol) Then
     If wsGrid.Col = SaltaCol Then
        If wsGrid.Row <> wsGrid.Rows - 1 Then
          wsGrid.Row = wsGrid.Row + 1
          wsGrid.Col = wsGrid.FixedCols
          GoTo wsfinal
       ElseIf wsGrid.Row = wsGrid.Rows - 1 And wsGrid.Col = wsGrid.Cols - 1 Then
         'wsGrid.Row = wsGrid.Row + 1
          wsGrid.Col = wsGrid.FixedCols
          GoTo wsfinal
        End If
     ElseIf wsGrid.Row = wsGrid.Rows - 1 And wsGrid.Col = wsGrid.Cols - 1 Then
        wsGrid.Col = wsGrid.FixedCols
        GoTo wsfinal
     End If
  End If
  If wsGrid.Col <> wsGrid.Cols - 1 Then
    If LK_EMP = "PIU" And wsGrid.Col = 6 Then
    Else
    wsGrid.Col = wsGrid.Col + 1
    End If
      
  End If
 End If
wsfinal:
 wsTexto.FontBold = False
' wsTexto.ForeColor = QBColor(0)
 wsTexto.Text = ""
 wsGrid.SetFocus
End If
'Exit Sub

End Sub

Public Sub TEXTO_KeyPress(wsGrid As MSFlexGrid, wsTexto As TextBox, wsKeyAscii As Integer, Optional SaltaCol, Optional ConsisCol1, Optional ConsisVal1, Optional ConsisCol2, Optional ConsisVal2, Optional ConsisCol3, Optional ConsisVal3, Optional ConsisCol4, Optional ConsisVal4, Optional ConsisCol5, Optional ConsisVal5, Optional ConsisCol6, Optional ConsisVal6, Optional ConsisCol7, Optional ConsisVal7, Optional ConsisCol8, Optional ConsisVal8, Optional ConsisCol9, Optional ConsisVal9, Optional ConsisCol10, Optional ConsisVal10, Optional ConsisCol11, Optional ConsisVal11, Optional ConsisCol12, Optional ConsisVal12)
If wsKeyAscii = 13 Or wsKeyAscii = 9 Then
  Flag_F2 = ""
  TEXTO_KeyDown wsGrid, wsTexto, 39, SaltaCol
  Exit Sub
End If
If wsKeyAscii = 27 Then
  ElGrid_Click wsGrid, wsTexto
  Flag_Change = "A"
  wsGrid.SetFocus
End If
If Not IsMissing(ConsisCol1) And Not IsMissing(ConsisVal1) Then
  If wsGrid.Col = ConsisCol1 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal1, ConsisCol1
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol2) And Not IsMissing(ConsisVal2) Then
  If wsGrid.Col = ConsisCol2 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal2, ConsisCol2
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol3) And Not IsMissing(ConsisVal3) Then
  If wsGrid.Col = ConsisCol3 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal3, ConsisCol3
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol4) And Not IsMissing(ConsisVal4) Then
  If wsGrid.Col = ConsisCol4 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal4, ConsisCol4
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol5) And Not IsMissing(ConsisVal5) Then
  If wsGrid.Col = ConsisCol5 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal5, ConsisCol5
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol6) And Not IsMissing(ConsisVal6) Then
  If wsGrid.Col = ConsisCol6 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal6, ConsisCol6
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol7) And Not IsMissing(ConsisVal7) Then
  If wsGrid.Col = ConsisCol7 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal7, ConsisCol7
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol8) And Not IsMissing(ConsisVal8) Then
  If wsGrid.Col = ConsisCol8 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal8, ConsisCol8
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol9) And Not IsMissing(ConsisVal9) Then
  If wsGrid.Col = ConsisCol9 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal9, ConsisCol9
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol10) And Not IsMissing(ConsisVal10) Then
  If wsGrid.Col = ConsisCol10 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal10, ConsisCol10
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol11) And Not IsMissing(ConsisVal11) Then
  If wsGrid.Col = ConsisCol11 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal11, ConsisCol11
   Exit Sub
  End If
End If
If Not IsMissing(ConsisCol12) And Not IsMissing(ConsisVal12) Then
  If wsGrid.Col = ConsisCol12 Then
   Consistencias wsGrid, wsTexto, wsKeyAscii, ConsisVal12, ConsisCol12
   Exit Sub
  End If
End If

End Sub

Private Sub Consistencias(wsGrid As MSFlexGrid, wsTexto As TextBox, wsKeyAscii As Integer, Optional ConsisVal, Optional ConsisCol)
  Static valor
  Dim car As String
  Flag_Consis = ""
  If ConsisVal = 2 Then ' NUMEROS CON DECIMALES
    car = Chr$(wsKeyAscii)
    car = UCase$(Chr$(wsKeyAscii))
    wsKeyAscii = Asc(car)
    If wsKeyAscii = 45 Then
      If wsTexto.Text <> "" Then
         Beep
         wsKeyAscii = 0
         Exit Sub
      End If
      Flag_Consis = "A"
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
  ElseIf ConsisVal = 1 Then ' NUMEROS ENTEROS
    car = Chr$(wsKeyAscii)
    car = UCase$(Chr$(wsKeyAscii))
    wsKeyAscii = Asc(car)
    If car < "0" Or car > "9" Then
      If wsKeyAscii <> 8 And wsKeyAscii <> 13 And car <> "-" Then
          wsKeyAscii = 0
          Beep
        End If
      End If
  End If

End Sub


Public Sub CALCULAR(wsCosto As Currency)
Dim valor As Currency
Dim tc As Integer
Flag_Inicial = "A"
tc = grid_det.Col
valor = wsCosto * (1 + (Val(grid_det.TextMatrix(grid_det.Row, 4)) / 100))
If valor < 0 Then
 ' grid_det.Col = 5
 ' grid_det.CellForeColor = QBColor(12)
Else
 ' grid_det.Col = 5
 ' grid_det.CellForeColor = QBColor(0)
End If
grid_det.TextMatrix(grid_det.Row, 5) = Format(valor, "0.00") ' PRECIO 1
valor = wsCosto * (1 + (Val(grid_det.TextMatrix(grid_det.Row, 6)) / 100))
If valor < 0 Then
 ' grid_det.Col = 7
 ' grid_det.CellForeColor = QBColor(12)
Else
 ' grid_det.Col = 7
 ' grid_det.CellForeColor = QBColor(0)
End If
grid_det.TextMatrix(grid_det.Row, 7) = Format(valor, "0.00") ' PRECIO 2
valor = wsCosto * (1 + (Val(grid_det.TextMatrix(grid_det.Row, 8)) / 100))
If valor < 0 Then
 ' grid_det.Col = 9
 ' grid_det.CellForeColor = QBColor(12)
Else
 ' grid_det.Col = 9
 ' grid_det.CellForeColor = QBColor(0)
End If
grid_det.TextMatrix(grid_det.Row, 9) = Format(valor, "0.00") ' PRECIO 3
valor = wsCosto * (1 + (Val(grid_det.TextMatrix(grid_det.Row, 10)) / 100))
If valor < 0 Then
 ' grid_det.Col = 11
 ' grid_det.CellForeColor = QBColor(12)
Else
 ' grid_det.Col = 11
 ' grid_det.CellForeColor = QBColor(0)
End If
grid_det.TextMatrix(grid_det.Row, 11) = Format(valor, "0.00") ' PRECIO 4
valor = wsCosto * (1 + (Val(grid_det.TextMatrix(grid_det.Row, 12)) / 100))
If valor < 0 Then
 ' grid_det.Col = 13
 ' grid_det.CellForeColor = QBColor(12)
Else
  'grid_det.Col = 13
  'grid_det.CellForeColor = QBColor(0)
End If
grid_det.TextMatrix(grid_det.Row, 13) = Format(valor, "0.00") ' PRECIO 5
grid_det.Col = tc
Flag_Inicial = ""

End Sub
Public Sub CALCULAR_POR(WSPRE As Currency, WSCOL As Integer)
Dim valor As Currency
If Val(grid_det.TextMatrix(grid_det.Row, 3)) <> 0 Then
  valor = (WSPRE * 100) / Val(grid_det.TextMatrix(grid_det.Row, 2)) - 100
Else
  valor = 0
End If
Flag_Inicial = "A"
If valor < 0 Then
 ' grid_det.Col = WSCOL - 1
 ' grid_det.CellForeColor = QBColor(12)
Else
 ' grid_det.Col = WSCOL - 1
 ' grid_det.CellForeColor = QBColor(0)
End If
grid_det.Col = WSCOL
Flag_Inicial = ""

grid_det.TextMatrix(grid_det.Row, WSCOL - 1) = Format(valor, "0.00")


End Sub

Public Sub CALCULAR_PRE(WSPOR As Currency, WSCOL As Integer)
Dim valor As Currency
valor = Val(grid_det.TextMatrix(grid_det.Row, 2)) * (1 + (WSPOR / 100))
Flag_Inicial = "A"
If valor < 0 Then
 ' grid_det.Col = WSCOL + 1
 ' grid_det.CellForeColor = QBColor(12)
Else
 ' grid_det.Col = WSCOL + 1
 ' grid_det.CellForeColor = QBColor(0)
End If
grid_det.Col = WSCOL
Flag_Inicial = ""
grid_det.TextMatrix(grid_det.Row, WSCOL + 1) = Format(valor, "0.00")

End Sub
Public Sub CAL()

If KeyAscii = 13 Then
  Flag_Change = ""
  If Flag_Change <> "A" And grid_det.Row = grid_det.Rows - 1 Then
   If grid_det.Col = 3 Then ' costo base
     If LK_FLAG_CALCULO = "A" Then
      CALCULAR Val(grid_det.TextMatrix(grid_det.Row, 3))
     Else
      CALCULAR_OTRO Val(grid_det.TextMatrix(grid_det.Row, 3))
     End If
   End If
   If grid_det.Col = 5 Or grid_det.Col = 7 Or grid_det.Col = 9 Or grid_det.Col = 11 Or grid_det.Col = 13 Then ' costo PORCENTAJE
    CALCULAR_POR Val(grid_det.TextMatrix(grid_det.Row, grid_det.Col)), grid_det.Col
   End If
   If grid_det.Col = 4 Or grid_det.Col = 6 Or grid_det.Col = 8 Or grid_det.Col = 10 Or grid_det.Col = 12 Then ' costo PORCENTAJE
    CALCULAR_PRE Val(grid_det.TextMatrix(grid_det.Row, grid_det.Col)), grid_det.Col
   End If
  Flag_Change = "A"
 End If
End If



End Sub
Public Sub COMPRAS_ULT(TOT_COMPRAS As Integer)
End Sub

Public Function COSTO_REPOS(WCODART As Currency)
Dim wultimos As Integer
Dim PSART_LOC4 As rdoQuery
Dim artloc_llave4 As rdoResultset
'PSART_LOC.MaxRows = 1
pub_cadena = "SELECT * FROM FACART WHERE FAR_CODCIA = ?  AND FAR_TIPMOV = ? AND FAR_CODART = ? ORDER BY FAR_FECHA DESC"
Set PSART_LOC4 = CN.CreateQuery("", pub_cadena)
PSART_LOC4(0) = 0
PSART_LOC4(1) = 0
PSART_LOC4(2) = 0
Set artloc_llave4 = PSART_LOC4.OpenResultset(rdOpenKeyset, rdConcurValues)
PSART_LOC4(0) = LK_CODCIA
PSART_LOC4(1) = 20
PSART_LOC4(2) = WCODART
artloc_llave4.Requery
If artloc_llave4.EOF Then
    COSTO_REPOS = 0
    GoTo fin
End If
If artloc_llave4!far_cantidad = 0 Then
  COSTO_REPOS = 0
Else
  COSTO_REPOS = Format(artloc_llave4!far_precio_neto / artloc_llave4!far_cantidad, "0.00")
End If

fin:
End Function

Public Function CONSIS_UNIDAD() As Boolean
Dim I As Integer
Dim QUIEN As String
QUIEN = 0
For fila = 1 To grid_det.Rows - 1
   If Trim(grid_det.TextMatrix(fila, 0)) <> "" And Val(grid_det.TextMatrix(fila, 1)) <> 0 Then
   Else
    MsgBox "Verificar Datos de unidad no valido..", 48, Pub_Titulo
    CONSIS_UNIDAD = False
    Exit Function
   End If
   If Val(grid_det.TextMatrix(fila, 4)) > 999.99 Or Val(grid_det.TextMatrix(fila, 6)) > 999.99 Or Val(grid_det.TextMatrix(fila, 8)) > 999.99 Or Val(grid_det.TextMatrix(fila, 10)) > 999.99 Or Val(grid_det.TextMatrix(fila, 12)) > 999.99 Then
     MsgBox " El Procentaje debe ser menor o igual a  999.99 .", 48, Pub_Titulo
     CONSIS_UNIDAD = False
     Exit Function
   End If
   If Val(grid_det.TextMatrix(fila, 4)) < -999.99 Or Val(grid_det.TextMatrix(fila, 6)) < -999.99 Or Val(grid_det.TextMatrix(fila, 8)) < -999.99 Or Val(grid_det.TextMatrix(fila, 10)) < -999.99 Or Val(grid_det.TextMatrix(fila, 12)) < -999.99 Then
     MsgBox " El Procentaje debe ser menor o igual a  -999.99 .", 48, Pub_Titulo
     CONSIS_UNIDAD = False
     Exit Function
   End If
Next fila
CONSIS_UNIDAD = True
End Function

Public Sub GRABA_DATO(wSTOCK As Currency, w1Min_2Max As Integer)
End Sub
Public Sub GRABA_POR(wPORCENTAJE As Currency, w12345 As Integer)
End Sub

Public Sub PRO_GOTFOCUS()
If Grid_Arti.Enabled = False Then
 Exit Sub
End If
grid_det.Cols = 1
grid_det.Rows = 1
grid_det.Clear
grid_det.Enabled = False
Grid_Arti.Clear
Grid_Arti.Rows = 1
Grid_Arti.Cols = 1
Grid_Arti.Enabled = False
grid_compras.Rows = 1
grid_compras.Cols = 1
grid_compras.Clear
grid_compras.Enabled = False
cmdcompras.Enabled = False
txt_key.Text = ""

End Sub
Public Sub CALCULAR_OTRO(wsCosto As Currency)
Dim valor As Currency
Dim tc As Integer
If Flag_Inicial = "A" Then
  Exit Sub
End If
Flag_Inicial = "A"
tc = grid_det.Col
If wsCosto = 0 Then
  GoTo CERO
End If
valor = (Val(grid_det.TextMatrix(grid_det.Row, 5) * 100)) / Val(grid_det.TextMatrix(grid_det.Row, 3)) - 100
If Val(grid_det.TextMatrix(grid_det.Row, 5)) = 0 Then
'   grid_det.TextMatrix(grid_det.Row, 4) = Format(0, "0.00") ' PRECIO 1
  'grid_det.Col = 4
  'grid_det.CellForeColor = QBColor(12)
Else
   grid_det.TextMatrix(grid_det.Row, 4) = Format(valor, "0.00") ' PRECIO 1
  'grid_det.Col = 4
  'grid_det.CellForeColor = QBColor(0)
End If
valor = (Val(grid_det.TextMatrix(grid_det.Row, 7) * 100)) / Val(grid_det.TextMatrix(grid_det.Row, 3)) - 100
If Val(grid_det.TextMatrix(grid_det.Row, 7)) = 0 Then
 '  grid_det.TextMatrix(grid_det.Row, 6) = Format(0, "0.00") ' PRECIO 1
  'grid_det.Col = 6
  'grid_det.CellForeColor = QBColor(12)
Else
   grid_det.TextMatrix(grid_det.Row, 6) = Format(valor, "0.00") ' PRECIO 1
  'grid_det.Col = 6
  'grid_det.CellForeColor = QBColor(0)
End If
valor = (Val(grid_det.TextMatrix(grid_det.Row, 9) * 100)) / Val(grid_det.TextMatrix(grid_det.Row, 3)) - 100
If Val(grid_det.TextMatrix(grid_det.Row, 9)) = 0 Then
  ' grid_det.TextMatrix(grid_det.Row, 8) = Format(0, "0.00") ' PRECIO 1
  'grid_det.Col = 8
  'grid_det.CellForeColor = QBColor(12)
Else
  grid_det.TextMatrix(grid_det.Row, 8) = Format(valor, "0.00") ' PRECIO 1
  'grid_det.Col = 8
  'grid_det.CellForeColor = QBColor(0)
End If
valor = (Val(grid_det.TextMatrix(grid_det.Row, 11) * 100)) / Val(grid_det.TextMatrix(grid_det.Row, 3)) - 100
If Val(grid_det.TextMatrix(grid_det.Row, 11)) = 0 Then
  'grid_det.Col = 10
  'grid_det.CellForeColor = QBColor(12)
  'grid_det.TextMatrix(grid_det.Row, 10) = Format(0, "0.00") ' PRECIO 1
Else
 ' grid_det.Col = 10
 ' grid_det.CellForeColor = QBColor(0)
 grid_det.TextMatrix(grid_det.Row, 10) = Format(valor, "0.00") ' PRECIO 1
End If
valor = (Val(grid_det.TextMatrix(grid_det.Row, 13) * 100)) / Val(grid_det.TextMatrix(grid_det.Row, 3)) - 100
If Val(grid_det.TextMatrix(grid_det.Row, 13)) = 0 Then
  'grid_det.Col = 12
  'grid_det.CellForeColor = QBColor(12)
  'grid_det.TextMatrix(grid_det.Row, 12) = Format(0, "0.00") ' PRECIO 1
Else
  'grid_det.Col = 12
 ' grid_det.CellForeColor = QBColor(0)
  grid_det.TextMatrix(grid_det.Row, 12) = Format(valor, "0.00") ' PRECIO 1
End If
grid_det.Col = tc
Flag_Inicial = ""
Exit Sub
CERO:
   grid_det.TextMatrix(grid_det.Row, 5) = Format(0, "0.00") ' PRECIO 1
   grid_det.TextMatrix(grid_det.Row, 7) = Format(0, "0.00") ' PRECIO 2
   grid_det.TextMatrix(grid_det.Row, 9) = Format(0, "0.00") ' PRECIO 3
   grid_det.TextMatrix(grid_det.Row, 11) = Format(0, "0.00") ' PRECIO 4
   grid_det.TextMatrix(grid_det.Row, 13) = Format(0, "0.00") ' PRECIO 5
  Flag_Inicial = ""
End Sub

Public Sub LLENADO_SUBFAM(wfami As Integer)
End Sub

Public Sub LLENA_COMBO(cont As ComboBox, tip As Integer)
End Sub

Public Sub FAMI_SUBFAM(wfami As Integer)
End Sub

