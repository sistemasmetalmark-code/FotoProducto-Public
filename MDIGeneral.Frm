VERSION 5.00
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{00025600-0000-0000-C000-000000000046}#5.2#0"; "Crystl32.OCX"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.MDIForm MDIForm1 
   BackColor       =   &H8000000C&
   Caption         =   "SAP - GRUPO ABRA"
   ClientHeight    =   6510
   ClientLeft      =   -210
   ClientTop       =   735
   ClientWidth     =   10830
   Icon            =   "MDIGeneral.frx":0000
   LinkTopic       =   "MDIForm1"
   Moveable        =   0   'False
   Picture         =   "MDIGeneral.frx":0442
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar Toolbar2 
      Align           =   2  'Align Bottom
      Height          =   420
      Left            =   0
      TabIndex        =   0
      Top             =   6090
      Width           =   10830
      _ExtentX        =   19103
      _ExtentY        =   741
      Appearance      =   1
      _Version        =   327682
      Begin VB.CommandButton TXTCIA 
         BackColor       =   &H00E0E0E0&
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   165
         Left            =   5760
         TabIndex        =   1
         Top             =   240
         Visible         =   0   'False
         Width           =   315
      End
      Begin VB.CommandButton cmdbuscacia 
         Height          =   350
         Left            =   5760
         Picture         =   "MDIGeneral.frx":1504A4
         Style           =   1  'Graphical
         TabIndex        =   4
         Top             =   0
         Visible         =   0   'False
         Width           =   375
      End
      Begin VB.Frame Frame2 
         BackColor       =   &H00FFFFFF&
         Height          =   500
         Left            =   15
         TabIndex        =   2
         Top             =   -120
         Width           =   11880
         Begin VB.Label Label3 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "Ver Indicadores "
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   -1  'True
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00800000&
            Height          =   255
            Left            =   10320
            TabIndex        =   11
            Top             =   200
            Visible         =   0   'False
            Width           =   1455
         End
         Begin VB.Label Label1 
            AutoSize        =   -1  'True
            BackStyle       =   0  'Transparent
            Caption         =   "Sede :"
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   195
            Left            =   120
            TabIndex        =   9
            Top             =   135
            Width           =   495
         End
         Begin VB.Label gcodusu 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Tahoma"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   300
            Left            =   8640
            TabIndex        =   8
            Top             =   150
            Width           =   1575
         End
         Begin VB.Label Label2 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "User :"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   195
            Left            =   8040
            TabIndex        =   7
            Top             =   135
            Width           =   615
         End
         Begin VB.Label gfecha 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            BeginProperty Font 
               Name            =   "Courier New"
               Size            =   9
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   300
            Left            =   6840
            TabIndex        =   6
            Top             =   135
            Width           =   1215
         End
         Begin VB.Label glblFecha 
            AutoSize        =   -1  'True
            BackColor       =   &H00FFFFFF&
            Caption         =   "Fecha :"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00E0E0E0&
            Height          =   195
            Left            =   6135
            TabIndex        =   5
            Top             =   135
            Width           =   750
         End
         Begin VB.Label lblciagen 
            Alignment       =   2  'Center
            BackColor       =   &H00E0E0E0&
            BorderStyle     =   1  'Fixed Single
            Caption         =   "-"
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   12
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   -1  'True
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00000080&
            Height          =   300
            Left            =   675
            TabIndex        =   3
            Top             =   135
            Width           =   5010
         End
      End
   End
   Begin ACTIVESKINLibCtl.Skin Skin1 
      Left            =   1200
      OleObjectBlob   =   "MDIGeneral.frx":1508E6
      Top             =   4800
   End
   Begin VB.Timer timer_Indicadores 
      Enabled         =   0   'False
      Interval        =   10000
      Left            =   5760
      Top             =   2880
   End
   Begin MSComctlLib.ImageList ImageList2 
      Left            =   3555
      Top             =   1335
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   20
      ImageHeight     =   20
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   1
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":150B1A
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1425
      Top             =   1545
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   18
      ImageHeight     =   18
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":150F6E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":1513C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":151816
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":151C6A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":1520BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":152512
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":152966
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":152DBA
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":15320E
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":15352A
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":15397E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":153DD2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":154226
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":15467A
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":154ACE
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":154F22
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":155376
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":1557CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIGeneral.frx":155C1E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   390
      Left            =   0
      TabIndex        =   10
      Top             =   0
      Width           =   10830
      _ExtentX        =   19103
      _ExtentY        =   688
      ButtonWidth     =   661
      ButtonHeight    =   635
      Appearance      =   1
      Style           =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
      EndProperty
      Begin VB.Frame Frame1 
         BackColor       =   &H8000000C&
         BorderStyle     =   0  'None
         Height          =   375
         Left            =   8160
         TabIndex        =   12
         Top             =   0
         Width           =   3855
         Begin VB.Label lblsede 
            Alignment       =   2  'Center
            BackStyle       =   0  'Transparent
            Caption         =   "."
            BeginProperty Font 
               Name            =   "Arial"
               Size            =   9.75
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            ForeColor       =   &H00FFFFFF&
            Height          =   300
            Left            =   -120
            TabIndex        =   13
            Top             =   0
            Width           =   2835
         End
      End
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   135
      Top             =   2070
   End
   Begin Crystal.CrystalReport Reportes 
      Left            =   135
      Top             =   1290
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      WindowControlBox=   -1  'True
      WindowMaxButton =   -1  'True
      WindowMinButton =   -1  'True
      PrintFileLinesPerPage=   60
   End
   Begin Crystal.CrystalReport TablasC 
      Left            =   615
      Top             =   1290
      _ExtentX        =   741
      _ExtentY        =   741
      _Version        =   348160
      ReportFileName  =   "C:\Archivos de programa\PROYECTO WINDOWS NT\tablas.rpt"
      PrintFileLinesPerPage=   60
   End
   Begin VB.Menu UpMae 
      Caption         =   "Actualizaciones Maestros"
      Begin VB.Menu UpArt 
         Caption         =   "&Articulos - Lista de Precios"
         Enabled         =   0   'False
      End
      Begin VB.Menu Linart1 
         Caption         =   "-"
      End
      Begin VB.Menu gencal 
         Caption         =   "Generar Calendario "
      End
      Begin VB.Menu addproyec 
         Caption         =   "&Adicionar Proyecciones 3A Sedes"
      End
   End
   Begin VB.Menu GenRepo 
      Caption         =   "Opciones"
      Begin VB.Menu FilG 
         Caption         =   "&Filtros Generales"
         Enabled         =   0   'False
      End
      Begin VB.Menu l1 
         Caption         =   "-"
      End
      Begin VB.Menu FAuto 
         Caption         =   "Modulo de Envio para Autorizaciones SAP"
      End
      Begin VB.Menu l2 
         Caption         =   "-"
      End
      Begin VB.Menu EnvioTxt 
         Caption         =   "Enviar Txt de Pagos Proveedores"
         Enabled         =   0   'False
      End
      Begin VB.Menu l3 
         Caption         =   "-"
      End
      Begin VB.Menu top100 
         Caption         =   "TOP 100 - por Sede."
      End
   End
   Begin VB.Menu menuAyuda 
      Caption         =   "&Información"
      Begin VB.Menu menuAyudaSistema 
         Caption         =   "&Quienes somos..."
      End
      Begin VB.Menu menuRepoAyuda 
         Caption         =   "&Acerca de..."
      End
   End
   Begin VB.Menu iso 
      Caption         =   "ISO 9001:2008"
      Visible         =   0   'False
      Begin VB.Menu isoa 
         Caption         =   "Novedades recientes..."
         Begin VB.Menu iso1 
            Caption         =   "ISO"
         End
      End
      Begin VB.Menu Lin1 
         Caption         =   "-"
      End
      Begin VB.Menu iso2 
         Caption         =   "MANUAL DEL SISTEMA DE GESTION DE LA CALIDAD"
         Begin VB.Menu iso22 
            Caption         =   "Manual de Calidad - Edicion 7"
         End
         Begin VB.Menu iso22b 
            Caption         =   "Documentos Obsoletos"
            Begin VB.Menu iso22b1 
               Caption         =   "Manual de Calidad - Edicion 1"
            End
            Begin VB.Menu iso22b2 
               Caption         =   "Manual de Calidad - Edicion 2"
            End
            Begin VB.Menu iso22b3 
               Caption         =   "Manual de Calidad - Edicion 3"
            End
            Begin VB.Menu iso22b4 
               Caption         =   "Manual de Calidad - Edicion 4"
            End
            Begin VB.Menu iso22b5 
               Caption         =   "Manual de Calidad - Edicion 5"
            End
            Begin VB.Menu iso22b6 
               Caption         =   "Manual de Calidad - Edicion 6"
            End
         End
      End
      Begin VB.Menu lin2 
         Caption         =   "-"
      End
      Begin VB.Menu iso3 
         Caption         =   " DOCUMENTOS DEL SISTEMA DE GESTION DE LA CALIDAD"
         Begin VB.Menu iso33 
            Caption         =   "Procedimientos del Sistema de Gestion de la Calidad "
            Begin VB.Menu iso333 
               Caption         =   "PQ1 - Procedimiento para la Gestion del Sistema - Edicion 2"
            End
            Begin VB.Menu iso333a 
               Caption         =   "PQ2 - Procedimiento para la Gestion de la Mejora - Edicion 2"
            End
            Begin VB.Menu iso333b 
               Caption         =   "Documentos Obsoletos"
               Begin VB.Menu iso333b1 
                  Caption         =   "PQ1 - Procedimiento para la Gestion del Sistema - Edicion 1"
               End
               Begin VB.Menu iso333b2 
                  Caption         =   "PQ2 - Procedimiento para la Gestion de la Mejora - Edicion 1"
               End
            End
         End
         Begin VB.Menu iso33b 
            Caption         =   "Procedimientos Operativos "
            Begin VB.Menu iso33b1 
               Caption         =   "PO1 Ventas en Ventanilla - Edicion 2"
            End
            Begin VB.Menu iso33b2 
               Caption         =   "PO2 Ventas Tercerizadas - Edicion 2"
            End
            Begin VB.Menu iso33b3 
               Caption         =   "PO3 Adquisiciones - Edicion 3"
            End
            Begin VB.Menu iso33b4 
               Caption         =   "PO4 Almacenaje - Edicion 3"
            End
            Begin VB.Menu iso33b5 
               Caption         =   "PO5 Despacho - Edicion 1"
            End
            Begin VB.Menu iso33b6 
               Caption         =   "PO6 Creditos y Cobranzas - Edicion 1 "
            End
            Begin VB.Menu iso33b7 
               Caption         =   "Documentos Obsoletos"
               Begin VB.Menu iso33b71 
                  Caption         =   "PO3 Adquisiciones - Edicion 1 "
               End
               Begin VB.Menu iso33b72 
                  Caption         =   "PO4 Almacenaje - Edicion 1"
               End
               Begin VB.Menu iso33b73 
                  Caption         =   "PO1 Ventas en Ventanilla - Edicion 1"
               End
               Begin VB.Menu iso33b74 
                  Caption         =   "PO2 Ventas Tercerizadas - Edicion 1 "
               End
               Begin VB.Menu iso33b75 
                  Caption         =   "PO3 Adquisiciones - Edicion 2"
               End
               Begin VB.Menu iso33b76 
                  Caption         =   "PO4 Almacenaje - Edicion 2"
               End
            End
         End
         Begin VB.Menu iso33c 
            Caption         =   "Perfiles de Puesto "
            Begin VB.Menu iso33c1 
               Caption         =   "Gerente General - Edicion 2"
            End
            Begin VB.Menu iso33c2 
               Caption         =   "Gerente de Operaciones - Edicion 2"
            End
            Begin VB.Menu iso33c3 
               Caption         =   "Coordinador ISO - Edicion 1"
            End
            Begin VB.Menu iso33c4 
               Caption         =   "Coordinadora de Creditos y Cobranzas - Edicion 1"
            End
            Begin VB.Menu iso33c5 
               Caption         =   "Coordinadora de Operaciones - Edicion 1 "
            End
            Begin VB.Menu iso33c6 
               Caption         =   "Asistente de Operaciones - Edicion 2"
            End
            Begin VB.Menu iso33c7 
               Caption         =   "Coordinadora de Tienda - Edicion 3"
            End
            Begin VB.Menu iso33c8 
               Caption         =   "Asesor Comercial - Edicion 2"
            End
            Begin VB.Menu iso33c9 
               Caption         =   "Responsable de Almacen - Edicion 2"
            End
            Begin VB.Menu iso33c10 
               Caption         =   "Almacenero - Edicion 1"
            End
            Begin VB.Menu iso33c11 
               Caption         =   "Chofer - Edicion 1 "
            End
            Begin VB.Menu iso33c12 
               Caption         =   "Coordinador de Contabilidad - Edicion 1"
            End
            Begin VB.Menu iso33c13 
               Caption         =   "Asistente de Contabilidad - Edicion 1"
            End
            Begin VB.Menu iso33c14 
               Caption         =   "Documentos Obsoletos"
               Begin VB.Menu iso33c141 
                  Caption         =   "Gerente General - Edicion 1 "
               End
               Begin VB.Menu iso33c142 
                  Caption         =   "Gerente de Operaciones - Edicion 1"
               End
               Begin VB.Menu iso33c143 
                  Caption         =   "Coordinadora de Tienda - Edicion 1"
               End
               Begin VB.Menu iso33c144 
                  Caption         =   "Asistente de Operaciones - Edicion 1"
               End
               Begin VB.Menu iso33c145 
                  Caption         =   "Asesor Comercial - Edicion 1 "
               End
               Begin VB.Menu iso33c146 
                  Caption         =   "Responsable de Almacen - Edicion 1 "
               End
               Begin VB.Menu iso33c147 
                  Caption         =   "Coordinadora de Tienda - Edicion 2"
               End
            End
         End
         Begin VB.Menu iso33d10 
            Caption         =   "Documentos Externos "
            Begin VB.Menu iso33d10a 
               Caption         =   "Norma ISO 9000:2000 "
            End
            Begin VB.Menu iso33d10b 
               Caption         =   "Norma ISO 9001:2008"
            End
         End
      End
      Begin VB.Menu lin3 
         Caption         =   "-"
      End
      Begin VB.Menu iso4 
         Caption         =   "EVIDENCIAS DE LA GESTION POR PROCESOS"
         Begin VB.Menu iso441 
            Caption         =   "Gestion Directiva "
            Begin VB.Menu iso441a 
               Caption         =   "Informe Revision Directiva Nº 1-2009-SGC"
            End
            Begin VB.Menu iso441a1 
               Caption         =   "Informe Revision Directiva Nº 2-2010-SGC"
            End
            Begin VB.Menu iso441b 
               Caption         =   "Planificacion de los Objetivos de la Calidad 2010"
            End
            Begin VB.Menu iso441d 
               Caption         =   "Planificacion de los Objetivos de la Calidad 2009"
            End
            Begin VB.Menu iso441e 
               Caption         =   "Encuesta de Satisfaccion del Cliente 2010"
            End
            Begin VB.Menu iso441f 
               Caption         =   "Informe Revisión Directiva Nº 3-2011-SGC"
            End
            Begin VB.Menu iso441g 
               Caption         =   "Planificacion de objetivos de la calidad 2011"
            End
         End
         Begin VB.Menu iso442 
            Caption         =   "Mejora y Control"
            Begin VB.Menu iso442a 
               Caption         =   "Planificacion de Auditorias Internas SGC "
            End
            Begin VB.Menu iso442b 
               Caption         =   "Informe de Auditoria Interna Nº 1-2009 "
            End
            Begin VB.Menu iso442bb 
               Caption         =   "Informe de Auditoria Interna Nº 2-2010 "
            End
            Begin VB.Menu iso442c 
               Caption         =   "Lista de Documentos Externos "
            End
            Begin VB.Menu iso442d 
               Caption         =   "Control del Estado de ODM"
            End
            Begin VB.Menu iso442e 
               Caption         =   "Informe de auditoria interna Nº 3 - 2011"
            End
         End
         Begin VB.Menu iso443 
            Caption         =   "Gestion Comercial"
            Begin VB.Menu iso443a 
               Caption         =   "Encuesta de Satisfaccion del Cliente 2008"
            End
            Begin VB.Menu iso443b 
               Caption         =   "Encuesta de Satisfaccion del Cliente 2009"
            End
            Begin VB.Menu iso443c 
               Caption         =   "Encuesta de Satisfaccion del Cliente 2010"
            End
         End
         Begin VB.Menu iso445 
            Caption         =   "Gestion de Competencias "
            Begin VB.Menu iso445a 
               Caption         =   "Resultados de la Evaluacion de Personal 2008"
            End
            Begin VB.Menu iso445b 
               Caption         =   "Resultados de la Evaluacion de Personal 2009"
            End
            Begin VB.Menu iso445c 
               Caption         =   "Resultados de la Evaluacion de Personal 2010"
            End
         End
         Begin VB.Menu iso446 
            Caption         =   "Gestion de Recursos "
            Begin VB.Menu iso446a 
               Caption         =   "Programa de Mantenimiento de Recursos 2009"
            End
            Begin VB.Menu iso446b 
               Caption         =   "Programa de Mantenimiento de Recursos 2010"
            End
            Begin VB.Menu iso446c 
               Caption         =   "Programa de Mantenimiento de Recursos 2011"
            End
         End
      End
      Begin VB.Menu lin4 
         Caption         =   "-"
      End
   End
End
Attribute VB_Name = "MDIForm1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub addproyec_Click()
Load FrmAddP
FrmAddP.Show 1

End Sub

Private Sub EnvioTxt_Click()
Load FrmExpRuc
FrmExpRuc.Show 1
End Sub

Private Sub FAuto_Click()
Load FrmAutorizaciones
FrmAutorizaciones.Show 1
End Sub

Private Sub FilG_Click()
Load FrmBeginRepo
FrmBeginRepo.Show
End Sub

Private Sub gencal_Click()
If UCase(LK_CODUSU) <> "MANAGER" Then
  MsgBox "Solo acceso manager"
  Exit Sub
End If

Load FrmGenCalendario
FrmGenCalendario.Show 1

End Sub

Private Sub MDIForm_Load()
Aplicar_skin Me

lblsede.Caption = GEN!CompnyName

'If LK_TIPOACCESO = 9 Then
    UpArt.Enabled = True
    FAuto.Enabled = True
'ElseIf LK_TIPOACCESO = 1 Then
'    FAuto.Enabled = True
'ElseIf LK_TIPOACCESO = 2 Then

'End If
  
End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
FinConexion
End Sub

Private Sub menuAyudaSistema_Click()
MsgBox "Grupo Abra 2014"
End Sub

Private Sub menuRepoAyuda_Click()
MsgBox "Grupo Abra 2014"
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.Key
  Case "Salir"
       FinConexion
End Select
End Sub

Private Sub top100_Click()
Load FrmTop
FrmTop.Show 1
End Sub

Private Sub UpArt_Click()
Load FrmPreUnidad
FrmPreUnidad.Show
End Sub
