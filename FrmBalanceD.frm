VERSION 5.00
Object = "{90F3D7B3-92E7-44BA-B444-6A8E2A3BC375}#1.0#0"; "actskin4.ocx"
Begin VB.Form FrmBalanceD 
   Caption         =   "Recomendacion para Distribucion de Mercaderia entre Sedes."
   ClientHeight    =   7200
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   9420
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   ScaleHeight     =   7200
   ScaleWidth      =   9420
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox txtMaxTN 
      Height          =   285
      Left            =   1200
      TabIndex        =   5
      Text            =   "0"
      Top             =   1080
      Width           =   975
   End
   Begin VB.ComboBox CmbSdestino 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   3
      Top             =   600
      Width           =   1455
   End
   Begin VB.ComboBox CmbSorigen 
      Height          =   315
      Left            =   1200
      Style           =   2  'Dropdown List
      TabIndex        =   2
      Top             =   120
      Width           =   1455
   End
   Begin ACTIVESKINLibCtl.SkinLabel SEtiq 
      Height          =   255
      Index           =   0
      Left            =   120
      OleObjectBlob   =   "FrmBalanceD.frx":0000
      TabIndex        =   0
      Top             =   120
      Width           =   1335
   End
   Begin ACTIVESKINLibCtl.SkinLabel SEtiq 
      Height          =   255
      Index           =   1
      Left            =   120
      OleObjectBlob   =   "FrmBalanceD.frx":0076
      TabIndex        =   1
      Top             =   600
      Width           =   1335
   End
   Begin ACTIVESKINLibCtl.SkinLabel SEtiq 
      Height          =   255
      Index           =   2
      Left            =   120
      OleObjectBlob   =   "FrmBalanceD.frx":00EE
      TabIndex        =   4
      Top             =   1080
      Width           =   975
   End
End
Attribute VB_Name = "FrmBalanceD"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
