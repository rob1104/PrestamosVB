VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form MBMenuPrincipal 
   AutoRedraw      =   -1  'True
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - Sistema de Casas de Empeño"
   ClientHeight    =   10425
   ClientLeft      =   150
   ClientTop       =   375
   ClientWidth     =   14850
   Icon            =   "SisCasaEmpeño0000.frx":0000
   LockControls    =   -1  'True
   Moveable        =   0   'False
   ScaleHeight     =   10425
   ScaleWidth      =   14850
   StartUpPosition =   1  'CenterOwner
   WindowState     =   2  'Maximized
   Begin VB.Frame FrameBotones 
      Height          =   1095
      Left            =   0
      TabIndex        =   23
      Top             =   0
      Width           =   14715
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   13
         Left            =   12060
         Picture         =   "SisCasaEmpeño0000.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   13
         ToolTipText     =   "Ctrl-H - Historial del Cliente"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   14
         Left            =   12780
         Picture         =   "SisCasaEmpeño0000.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   14
         ToolTipText     =   "Ctrl-D - Cierre Diario"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   15
         Left            =   13500
         Picture         =   "SisCasaEmpeño0000.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   15
         ToolTipText     =   "Ctrl-X - Salir del Sistema"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   12
         Left            =   11340
         Picture         =   "SisCasaEmpeño0000.frx":0C28
         Style           =   1  'Graphical
         TabIndex        =   12
         ToolTipText     =   "Ctrl-M - Módulo de Oro y Plata"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   4
         Left            =   5580
         Picture         =   "SisCasaEmpeño0000.frx":0F32
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "F4 - Movimientos de Pagos"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   2
         Left            =   4140
         Picture         =   "SisCasaEmpeño0000.frx":17FC
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "F2 - Préstamos en Pagos"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   11
         Left            =   10620
         Picture         =   "SisCasaEmpeño0000.frx":1B06
         Style           =   1  'Graphical
         TabIndex        =   11
         ToolTipText     =   "Ctrl-S - Módulo de Servicios"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   8
         Left            =   8460
         Picture         =   "SisCasaEmpeño0000.frx":23D0
         Style           =   1  'Graphical
         TabIndex        =   8
         ToolTipText     =   "Ctrl-B - Módulo de Boletas"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   10
         Left            =   9900
         Picture         =   "SisCasaEmpeño0000.frx":2C9A
         Style           =   1  'Graphical
         TabIndex        =   10
         ToolTipText     =   "Ctrl-E - Módulo de Electrónicos"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   6
         Left            =   7020
         Picture         =   "SisCasaEmpeño0000.frx":3564
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "F6 - Venta de Joyería"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   5
         Left            =   6300
         Picture         =   "SisCasaEmpeño0000.frx":386E
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "F5 - Dólares"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   3
         Left            =   4860
         Picture         =   "SisCasaEmpeño0000.frx":3B78
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "F3 - Movimientos de Tradicional"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   1
         Left            =   3420
         Picture         =   "SisCasaEmpeño0000.frx":4442
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "F1 - Préstamos Tradicionales"
         Top             =   240
         Width           =   675
      End
      Begin VB.TextBox Campo 
         Height          =   315
         Index           =   0
         Left            =   2040
         TabIndex        =   0
         ToolTipText     =   "Captura de Transacciones"
         Top             =   240
         Width           =   1275
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   7
         Left            =   7740
         Picture         =   "SisCasaEmpeño0000.frx":4D0C
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "F7 - Venta de Electrónicos"
         Top             =   240
         Width           =   675
      End
      Begin VB.CommandButton Boton 
         Height          =   675
         Index           =   9
         Left            =   9180
         Picture         =   "SisCasaEmpeño0000.frx":55D6
         Style           =   1  'Graphical
         TabIndex        =   9
         ToolTipText     =   "Ctrl-J - Módulo de Joyería"
         Top             =   240
         Width           =   675
      End
      Begin VB.Image Image1 
         Height          =   585
         Left            =   180
         Picture         =   "SisCasaEmpeño0000.frx":5EA0
         Top             =   300
         Width           =   1650
      End
   End
   Begin VB.Timer Timer4 
      Interval        =   50000
      Left            =   600
      Top             =   3420
   End
   Begin MSComctlLib.ImageList ImageList4 
      Left            =   2880
      Top             =   3360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   22
      ImageHeight     =   22
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":62A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":65BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":68D8
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":6BF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":6F0C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":7226
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":7540
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":7E1A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":8134
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList2 
      Left            =   3480
      Top             =   3360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":8E0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":9128
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":9442
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":975C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":9A76
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":9D90
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":A0AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":A984
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":AC9E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   315
      Left            =   0
      TabIndex        =   16
      Top             =   10110
      Visible         =   0   'False
      Width           =   14850
      _ExtentX        =   26194
      _ExtentY        =   556
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   9
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   2469
            MinWidth        =   2469
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Object.Width           =   5292
            MinWidth        =   5292
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   3087
            MinWidth        =   3087
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1235
            MinWidth        =   1235
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1852
            MinWidth        =   1852
         EndProperty
         BeginProperty Panel7 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   4410
            MinWidth        =   4410
         EndProperty
         BeginProperty Panel8 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1940
            MinWidth        =   1940
         EndProperty
         BeginProperty Panel9 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            Object.Width           =   1764
            MinWidth        =   1764
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList3 
      Left            =   2280
      Top             =   3360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   48
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":B978
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":C252
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":C56C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":C886
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":CBA0
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":CEBA
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":D1D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":D4EE
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":D808
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":DB22
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":DE3C
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":E156
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":E470
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":E78A
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":F064
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":F93E
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":FC58
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":FF72
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1028C
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":10B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage21 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":10E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage22 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1119A
            Key             =   ""
         EndProperty
         BeginProperty ListImage23 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":11E74
            Key             =   ""
         EndProperty
         BeginProperty ListImage24 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1218E
            Key             =   ""
         EndProperty
         BeginProperty ListImage25 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":124A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage26 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":127C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage27 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":12ADC
            Key             =   ""
         EndProperty
         BeginProperty ListImage28 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":12DF6
            Key             =   ""
         EndProperty
         BeginProperty ListImage29 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":13110
            Key             =   ""
         EndProperty
         BeginProperty ListImage30 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1342A
            Key             =   ""
         EndProperty
         BeginProperty ListImage31 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":13744
            Key             =   ""
         EndProperty
         BeginProperty ListImage32 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":13A5E
            Key             =   ""
         EndProperty
         BeginProperty ListImage33 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":13D78
            Key             =   ""
         EndProperty
         BeginProperty ListImage34 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":14092
            Key             =   ""
         EndProperty
         BeginProperty ListImage35 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":143AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage36 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":146C6
            Key             =   ""
         EndProperty
         BeginProperty ListImage37 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":149E0
            Key             =   ""
         EndProperty
         BeginProperty ListImage38 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":14CFA
            Key             =   ""
         EndProperty
         BeginProperty ListImage39 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":15014
            Key             =   ""
         EndProperty
         BeginProperty ListImage40 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1532E
            Key             =   ""
         EndProperty
         BeginProperty ListImage41 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":15648
            Key             =   ""
         EndProperty
         BeginProperty ListImage42 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":15F22
            Key             =   ""
         EndProperty
         BeginProperty ListImage43 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1623C
            Key             =   ""
         EndProperty
         BeginProperty ListImage44 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":16B16
            Key             =   ""
         EndProperty
         BeginProperty ListImage45 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":16E30
            Key             =   ""
         EndProperty
         BeginProperty ListImage46 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1770A
            Key             =   ""
         EndProperty
         BeginProperty ListImage47 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":17A24
            Key             =   ""
         EndProperty
         BeginProperty ListImage48 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":17D3E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   1680
      Top             =   3360
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   8
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":18058
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":18932
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1920C
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":19526
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":19840
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":19B5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1A434
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0000.frx":1A74E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox Cerrar 
      BackColor       =   &H000080FF&
      Height          =   1035
      Left            =   600
      ScaleHeight     =   975
      ScaleWidth      =   4035
      TabIndex        =   18
      Top             =   2220
      Visible         =   0   'False
      Width           =   4095
      Begin VB.Label Label1 
         Alignment       =   2  'Center
         BackColor       =   &H000080FF&
         Caption         =   "Cerrando Archivos"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   18
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FFFFFF&
         Height          =   495
         Left            =   120
         TabIndex        =   19
         Top             =   240
         Width           =   3795
      End
   End
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   555
      Left            =   600
      ScaleHeight     =   555
      ScaleWidth      =   435
      TabIndex        =   17
      Top             =   4020
      Visible         =   0   'False
      Width           =   435
   End
   Begin VB.Timer Timer1 
      Interval        =   500
      Left            =   1080
      Top             =   3420
   End
   Begin MSComctlLib.TreeView ArbolJoyeria 
      Height          =   1335
      Left            =   4800
      TabIndex        =   20
      Top             =   4320
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   2355
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   1235
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "ImageList3"
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.TreeView ArbolElectronicos 
      Height          =   1335
      Left            =   4800
      TabIndex        =   21
      Top             =   2820
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   2355
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   1235
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "ImageList3"
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.TreeView ArbolBoletas 
      Height          =   1335
      Left            =   4800
      TabIndex        =   22
      Top             =   1380
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   2355
      _Version        =   393217
      Indentation     =   1235
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "ImageList3"
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.TreeView ArbolServicios 
      Height          =   1335
      Left            =   4800
      TabIndex        =   24
      Top             =   5700
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   2355
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   1235
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "ImageList3"
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MSComctlLib.TreeView ArbolOroPlata 
      Height          =   1335
      Left            =   4800
      TabIndex        =   25
      Top             =   7140
      Visible         =   0   'False
      Width           =   2955
      _ExtentX        =   5212
      _ExtentY        =   2355
      _Version        =   393217
      HideSelection   =   0   'False
      Indentation     =   1235
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "ImageList3"
      BorderStyle     =   1
      Appearance      =   1
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Arial"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Label Titulo 
      Alignment       =   2  'Center
      BackColor       =   &H000080FF&
      BorderStyle     =   1  'Fixed Single
      Caption         =   "RESPALDANDO SISTEMA DE BOLETAS [ S I C A E ]"
      BeginProperty Font 
         Name            =   "Arial Black"
         Size            =   24
         Charset         =   0
         Weight          =   900
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FFFFFF&
      Height          =   2175
      Left            =   7980
      TabIndex        =   26
      Top             =   1860
      Visible         =   0   'False
      Width           =   6135
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Sesión"
      Index           =   1
      Begin VB.Menu Sesiones 
         Caption         =   "Abrir"
         Index           =   1
         Shortcut        =   ^A
      End
      Begin VB.Menu Sesiones 
         Caption         =   "Cerrar"
         Index           =   2
         Shortcut        =   ^C
      End
      Begin VB.Menu Sesiones 
         Caption         =   "-"
         Index           =   3
      End
      Begin VB.Menu Sesiones 
         Caption         =   "Salir del Sistema"
         Index           =   4
         Shortcut        =   ^X
      End
      Begin VB.Menu Sesiones 
         Caption         =   "Registro"
         Index           =   5
         Shortcut        =   ^R
      End
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Index           =   2
      Begin VB.Menu Opciones 
         Caption         =   "Préstamos Tradicional"
         Index           =   1
         Shortcut        =   {F1}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Préstamos en Pagos"
         Index           =   2
         Shortcut        =   {F2}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Movimientos de Tradicional"
         Index           =   3
         Shortcut        =   {F3}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Movimientos de Pagos"
         Index           =   4
         Shortcut        =   {F4}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Dólares"
         Index           =   5
         Shortcut        =   {F5}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Venta de Joyería"
         Index           =   6
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Venta de Electrónicos"
         Index           =   7
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Módulo de Boletas"
         Index           =   8
         Shortcut        =   ^B
      End
      Begin VB.Menu Opciones 
         Caption         =   "Módulo de Joyería"
         Index           =   9
         Shortcut        =   ^J
      End
      Begin VB.Menu Opciones 
         Caption         =   "Módulo de Electrónoicos"
         Index           =   10
         Shortcut        =   ^E
      End
      Begin VB.Menu Opciones 
         Caption         =   "Módulo de Servicios"
         Index           =   11
         Shortcut        =   ^S
      End
      Begin VB.Menu Opciones 
         Caption         =   "Módulo de Oro y Plata"
         Index           =   12
         Shortcut        =   ^O
      End
      Begin VB.Menu Opciones 
         Caption         =   "Historial del Cliente"
         Index           =   13
         Shortcut        =   ^H
      End
      Begin VB.Menu Opciones 
         Caption         =   "Cierre Diario"
         Index           =   14
         Shortcut        =   ^D
      End
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Configuración"
      Index           =   3
      Begin VB.Menu Configuracion 
         Caption         =   "Impresora de &Ticket"
         Index           =   1
         Begin VB.Menu Ticket 
            Caption         =   "1"
            Index           =   1
         End
         Begin VB.Menu Ticket 
            Caption         =   "2"
            Index           =   2
         End
         Begin VB.Menu Ticket 
            Caption         =   "3"
            Index           =   3
         End
         Begin VB.Menu Ticket 
            Caption         =   "4"
            Index           =   4
         End
         Begin VB.Menu Ticket 
            Caption         =   "5"
            Index           =   5
         End
         Begin VB.Menu Ticket 
            Caption         =   "6"
            Index           =   6
         End
         Begin VB.Menu Ticket 
            Caption         =   "7"
            Index           =   7
         End
         Begin VB.Menu Ticket 
            Caption         =   "8"
            Index           =   8
         End
         Begin VB.Menu Ticket 
            Caption         =   "9"
            Index           =   9
         End
         Begin VB.Menu Ticket 
            Caption         =   "10"
            Index           =   10
         End
         Begin VB.Menu Ticket 
            Caption         =   "11"
            Index           =   11
         End
         Begin VB.Menu Ticket 
            Caption         =   "12"
            Index           =   12
         End
         Begin VB.Menu Ticket 
            Caption         =   "13"
            Index           =   13
         End
         Begin VB.Menu Ticket 
            Caption         =   "14"
            Index           =   14
         End
         Begin VB.Menu Ticket 
            Caption         =   "15"
            Index           =   15
         End
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Corte de Ticket"
         Index           =   2
         Begin VB.Menu CorteTicket 
            Caption         =   "Sí"
            Index           =   1
         End
         Begin VB.Menu CorteTicket 
            Caption         =   "No"
            Index           =   2
         End
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Imprimir Tickets"
         Index           =   3
         Begin VB.Menu ImpresionTicket 
            Caption         =   "Sí"
            Index           =   1
         End
         Begin VB.Menu ImpresionTicket 
            Caption         =   "No"
            Index           =   2
         End
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Módulo de Venta"
         Index           =   4
         Begin VB.Menu Venta 
            Caption         =   "Caja"
            Checked         =   -1  'True
            Index           =   1
         End
         Begin VB.Menu Venta 
            Caption         =   "Mostrador"
            Index           =   2
         End
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Herramientas"
         Index           =   5
         Begin VB.Menu Herramientas 
            Caption         =   "Calculadora"
            Index           =   1
         End
         Begin VB.Menu Herramientas 
            Caption         =   "Arqueo de Moneda Nacional"
            Index           =   2
         End
         Begin VB.Menu Herramientas 
            Caption         =   "Cálculo de Pagos a Futuro"
            Index           =   4
         End
         Begin VB.Menu Herramientas 
            Caption         =   "Abrir Carpeta de EXPORTADOS en EXPLORADOR de Windows"
            Index           =   5
         End
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Soporte Administrativo"
         Index           =   6
         Begin VB.Menu SoporteAdministrativo 
            Caption         =   "Regresar Cierre Diario"
            Index           =   1
         End
         Begin VB.Menu SoporteAdministrativo 
            Caption         =   "Reconstruir Saldos de Cartera"
            Index           =   2
         End
         Begin VB.Menu SoporteAdministrativo 
            Caption         =   "Reconstruir Saldos de Moneda Nacional"
            Index           =   3
         End
         Begin VB.Menu SoporteAdministrativo 
            Caption         =   "Reconstruir Saldos de Dólares"
            Index           =   4
         End
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Respaldo de Base de Datos"
         Index           =   7
      End
      Begin VB.Menu Configuracion 
         Caption         =   "Modificar Base de Datos"
         Index           =   8
      End
   End
End
Attribute VB_Name = "MBMenuPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'**********************************************************************************************
'
'   FORMA       : MenuPrincipal
'   ARCHIVO     : SisCasaEmpeño0000.frm
'   FUNCION     : OPCIONES: BOLETAS: MENU PRINCIPAL DEL SISTEMA DE CASAS DE EMPEÑO
'                 SICAE Versión 4.02.21
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 21-FEB-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'**********************************************************************************************
Option Explicit
Dim SwInicio As Integer
Dim TipoPantalla As Integer, Graduado As Integer
Dim GradColor1 As Long, GradColor2 As Long
Dim Imagen As String, Logotipo As String
Dim VVolumen As Long
Dim VName As String
Dim NumeroImpresora As String
Dim NodX As Node
Dim mNode As Node
Dim NumeroRESPALDO As Integer
Dim ArchivoORIGEN As String
Dim ArchivoDESTINO As String
Private Sub ArbolBoletas_DblClick()
    '------ Menú de BOLETAS
    Select Case ArbolBoletas.SelectedItem.Key
           '*****************************
           '*                           *
           '*     U T I L E R I A S     *
           '*                           *
           '*****************************
           Case Is = "Nodo010101"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010101 Copiar un Nuevo Folio
                MBUtileriasFoliosCopiar.Show 1
           Case Is = "Nodo010102"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010102 Incrementar Número de Folio
                MBUtileriasFoliosIncrementar.Show 1
           Case Is = "Nodo010201"
                '----- 0208010201 Captura
                MBUtileriasPlazosCaptura.Show 1
           Case Is = "Nodo010202"
                '----- 0208010202 Cancelación
                MBUtileriasPlazosCancelacion.Show 1
           Case Is = "Nodo010203"
                '----- 0208010203 Verificar Plazos
                MBUtileriasPlazosVerificar.Show 1
           Case Is = "Nodo010204"
                '----- 0208010204 Cambio de Usuarios
                MBUtileriasPlazosCambioUsuarios.Show 1
           Case Is = "Nodo010205"
                '----- 0208010205 Reimpresión de Plazos
                MBUtileriasPlazosReimpresion.Show 1
           Case Is = "Nodo010301"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010301 Manual
                MBUtileriasAdjudicacionManual.Show 1
           Case Is = "Nodo010302"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010302 Automática
                MBUtileriasAdjudicacionAutomatica.Show 1
           Case Is = "Nodo010303"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010303 Habilitación
                MBUtileriasAdjudicacionHabilitacion.Show 1
           Case Is = "Nodo010304"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010304 Recuperación de Adjudicadas
                MBUtileriasAdjudicacionRecuperacion.Show 1
           Case Is = "Nodo010305"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010305 Cancelación de Recuperación
                MBUtileriasAdjudicacionCancelacionRecuperacion.Show 1
           Case Is = "Nodo010306"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010306 Habilitación de Separado
                MBUtileriasAdjudicacionHabilitacionSeparado.Show 1
           Case Is = "Nodo010307"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010307 Extemporáneas
                MBUtileriasAdjudicacionExtemporaneas.Show 1
           Case Is = "Nodo010308"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010308 Cancelación de Extemporáneas
                MBUtileriasAdjudicacionCancelacionExtemporaneas.Show 1
           Case Is = "Nodo010309"
                '----- 0208010309 Proveedores de Adjudicaciones
                MBUtileriasAdjudicacionProveedores.Show 1
           Case Is = "Nodo010310"
                '----- 0208010310 Recuperación de Extemporaneas
                MBUtileriasAdjudicacionRecuperacionExtemporaneas.Show 1
           Case Is = "Nodo010401"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010401 Moneda Nacional
                MBUtileriasFlujoMonedaNacional.Show 1
           Case Is = "Nodo010402"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010402 Dólares
                MBUtileriasFlujoDolares.Show 1
           Case Is = "Nodo010403"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010403 Entradas a Caja
                MBUtileriasFlujoEntradasCaja.Show 1
           Case Is = "Nodo010404"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010404 Salidas de Caja
                MBUtileriasFlujoSalidasCaja.Show 1
           Case Is = "Nodo010405"
                '----- 0208010405 Catálogo de Conceptos de Flujo de Caja
                MBUtileriasFlujoConceptosFlujoCaja.Show 1
           Case Is = "Nodo010406"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010406 Gastos Generales
                MBUtileriasFlujoGastosGenerales.Show 1
           Case Is = "Nodo010407"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010407 Cancelación de Gastos por Comprobar
                MBUtileriasFlujoCancelacionGastosComprobar.Show 1
           Case Is = "Nodo010408"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010408 Entrada a Inventario de BILLETE/MONEDA
                CantidadImportePASO = 0
                CambioPASO = 0
                MensajePASO = "SI"
                NoCajaPASO = NumeroCAJA
                ProvienePASO = "ENTRADA A INVENTARIO BILLETES/MONEDA"
                TipoPASO = "ENTRADA"
                SignoPASO = "+"
                FolioMovimientoPASO = 0
                PagoPASO = 0
                MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                MBCapturaDenominacion.LImporte.Caption = ""
                MBCapturaDenominacion.Show 1
           Case Is = "Nodo010409"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010409 Salida de Inventario de BILLETE/MONEDA
                CantidadImportePASO = 0
                CambioPASO = 0
                MensajePASO = "SI"
                NoCajaPASO = NumeroCAJA
                ProvienePASO = "SALIDA DE INVENTARIO BILLETES/MONEDA"
                TipoPASO = "SALIDA"
                SignoPASO = "-"
                FolioMovimientoPASO = 0
                PagoPASO = 0
                MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                MBCapturaDenominacion.LImporte.Caption = ""
                MBCapturaDenominacion.Show 1
           Case Is = "Nodo010410"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010410 Pagos Múltiples
                MBUtileriasFlujoPagosMultiples.Show 1
           Case Is = "Nodo010501"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010501 Usuarios de Boletas
                MBUtileriasCorreccionesUsuariosBoletas.Show 1
           Case Is = "Nodo010502"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010502 Usuarios de Dólares
                MBUtileriasCorreccionesUsuariosDolares.Show 1
           Case Is = "Nodo010503"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010503 Usuarios de Reportes de Extravío
                MBUtileriasCorreccionesUsuariosReportesExtravio.Show 1
           Case Is = "Nodo010504"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010504 Correcciones de Boletas
                MBUtileriasCorreccionesBoletas.Show 1
           Case Is = "Nodo010505"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010505 Usuarios de Notas de Crédito
                MBUtileriasCorreccionesUsuariosNotasCredito.Show 1
           Case Is = "Nodo010506"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010506 Usuarios de Cambio de Plan de Pagos
                MBUtileriasCorreccionesUsuariosCambioPlan.Show 1
           Case Is = "Nodo010507"
                '----- 0208010507 Pago Fácil Express
                MBUtileriasCorreccionesPagoFacilExpress.Show 1
           Case Is = "Nodo010601"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010601 Movimientos
                MBUtileriasCancelacionesMovimientos.Show 1
           Case Is = "Nodo010602"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010602 Cancelaciones de Boletas
                MBUtileriasCancelacionesBoletas.Show 1
           Case Is = "Nodo010603"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010603 Reportes de Extravío
                MBUtileriasCancelacionesExtravio.Show 1
           Case Is = "Nodo010604"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010604 Aportaciones y Retiros Moneda Nacional
                MBUtileriasCancelacionesMonedaNacional.Show 1
           Case Is = "Nodo010605"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010605 Aportaciones y Retiros Dólares
                MBUtileriasCancelacionesDolares.Show 1
           Case Is = "Nodo010606"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010606 Entradas a Caja
                MBUtileriasCancelacionesEntradas.Show 1
           Case Is = "Nodo010607"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010607 Salidas de Caja
                MBUtileriasCancelacionesSalidas.Show 1
           Case Is = "Nodo010608"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010608 Dólares
                MBUtileriasCancelacionesMovimientosDolares.Show 1
           Case Is = "Nodo010609"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010609 Movimientos Especiales TRADICIONAL
                MBUtileriasCancelacionesMovimientosEspecialesTradicional.Show 1
           Case Is = "Nodo010610"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010610 Movimientos Especiales PAGOS
                MBUtileriasCancelacionesMovimientosEspecialesPagos.Show 1
           Case Is = "Nodo010611"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010611 Boletas Recuperadas
                MBUtileriasCancelacionesBoletasRecuperadas.Show 1
           Case Is = "Nodo010612"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010612 Gastos Generales
                MBUtileriasCancelacionesGastosGenerales.Show 1
           Case Is = "Nodo010613"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010613 Notas de Crédito
                MBUtileriasCancelacionesNotasCredito.Show 1
           Case Is = "Nodo010614"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010614 Abonitos APLICADOS
                MBUtileriasCancelacionesAbonitosAplicados.Show 1
           Case Is = "Nodo010615"
                '----- 0208010615 Abonitos NO APLICADOS
                MBUtileriasCancelacionesAbonitosNOAplicados.Show 1
           Case Is = "Nodo010701"
                '----- 0208010701 Movimientos Tradicional
                MBUtileriasReimpresionMovimientosTradicional.Show 1
           Case Is = "Nodo010702"
                '----- 0208010702 Dólares
                MBUtileriasReimpresionMovimientosDolares.Show 1
           Case Is = "Nodo010703"
                '----- 0208010703 Reportes de Extravío
                MBUtileriasReimpresionReportesExtravio.Show 1
           Case Is = "Nodo010704"
                '----- 0208010704 Aportaciones y Retiros de Moneda Nacional
                MBUtileriasReimpresionMonedaNacional.Show 1
           Case Is = "Nodo010705"
                '----- 0208010705 Aportaciones y Retiros de Dólares
                MBUtileriasReimpresionDolares.Show 1
           Case Is = "Nodo010706"
                '----- 0208010706 Entradas a Caja
                MBUtileriasReimpresionEntradasCaja.Show 1
           Case Is = "Nodo010707"
                '----- 0208010707 Salidas de Caja
                MBUtileriasReimpresionSalidasCaja.Show 1
           Case Is = "Nodo010708"
                '----- 0208010708 Identificación de Aparatos
                MBUtileriasReimpresionIdentificacionAparatos.Show 1
           Case Is = "Nodo010709"
                '----- 0208010709 Movimientos Pagos
                MBUtileriasReimpresionMovimientosPagos.Show 1
           Case Is = "Nodo010710"
                '----- 0208010710 Notas de Crédito
                MBUtileriasReimpresionNotasCredito.Show 1
           Case Is = "Nodo010711"
                '----- 0208010711 Vencimientos de Boletas de Pagos
                MBUtileriasReimpresionVencimientosPagos.Show 1
           Case Is = "Nodo010712"
                '----- 0208010712 Gastos Generales
                MBUtileriasReimpresionGastosGenerales.Show 1
           Case Is = "Nodo010713"
                '----- 0208010713 Compra de Oro, Plata y Aparatos
                MBUtileriasReimpresionTicketsCompra.Show 1
           Case Is = "Nodo010714"
                '----- 0208010714 Préstamo Tradicional
                MBUtileriasReimpresionPrestamoTradicional.Show 1
           Case Is = "Nodo010715"
                '----- 0208010715 Abonitos
                MBUtileriasReimpresionAbonitos.Show 1
           Case Is = "Nodo010716"
                '----- 0208010716 Extemporáneas Recuperadas
                MBUtileriasReimpresionExtemporaneasRecuperadas.Show 1
           Case Is = "Nodo010717"
                '----- 0208010717 Adjudicadas Recuperadas
                MBUtileriasReimpresionAdjudicadasRecuperadas.Show 1
           Case Is = "Nodo010801"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010801 Reportes de Extravío
                MBUtileriasProcesosReporteExtravio.Show 1
           Case Is = "Nodo010802"
                '----- 0208010802 Historial del Cliente
                MBUtileriasProcesosHistorialCliente.Show 1
           Case Is = "Nodo010803"
                '----- 0208010803 Perfiles de Usuarios
                MBUtileriasProcesosPerfilesUsuarios.Show 1
           Case Is = "Nodo010804"
                '----- 0208010804 Bloqueo de Boletas
                MBUtileriasProcesosBloqueoBoletas.Show 1
           Case Is = "Nodo010805"
                '----- 0208010805 Saldos
                MBUtileriasProcesosSaldos.Show 1
           Case Is = "Nodo010806"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010806 Notas de Crédito
                MBUtileriasProcesosNotasCredito.Show 1
           Case Is = "Nodo010807"
                '----- 0208010807 Cierre Diario
                MBUtileriasProcesosCierreDiario.Show 1
           Case Is = "Nodo010808"
                '----- 0208010808 Clientes Boletinados
                MBUtileriasProcesosClientesBoletinados.Show 1
           Case Is = "Nodo010901"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010901 Captura de Cheques de la Federación
                MBUtileriasChequesCaptura.Show 1
           Case Is = "Nodo010902"
                '----- 0208010902 Listado de Cheques
                MBUtileriasChequesListado.Show 1
           Case Is = "Nodo010903"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0208010903 Cancelación de Cheques
                MBUtileriasChequesCancelacion.Show 1
           Case Is = "Nodo010904"
                '----- 0208010904 Reimpresión de Tickets de Cheques
                MBUtileriasChequesReimpresionTicket.Show 1
           '***************************
           '*                         *
           '*     R E P O R T E S     *
           '*                         *
           '***************************
           Case Is = "Nodo020101"
                '----- 0208020101 Movimientos
                MBReportesDiariosMovimientos.Show 1
           Case Is = "Nodo020102"
                '----- 0208020102 Flujo de Caja
                MBReportesDiariosFlujoCaja.Show 1
           Case Is = "Nodo020103"
                '----- 0208020103 Cartera
                MBReportesDiariosCartera.Show 1
           Case Is = "Nodo020104"
                '----- 0208020104 Plazos
                MBReportesDiariosPlazos.Show 1
           Case Is = "Nodo020105"
                '----- 0208020105 Reportes de Extravío
                MBReportesDiariosReportesExtravio.Show 1
           Case Is = "Nodo020106"
                '----- 0208020106 Cartera Acumulada
                MBReportesDiariosCarteraAcumulada.Show 1
           Case Is = "Nodo020107"
                '----- 0208020107 Cartera por Categoría
                MBReportesDiariosCarteraCategoria.Show 1
           Case Is = "Nodo020108"
                '----- 0208020108 Gastos Generales Pendientes de Pago
                MBReportesDiariosGastosPendientes.Show 1
           Case Is = "Nodo020109"
                '----- 0208020109 Resumen de Movimientos por Caja
                MBReportesDiariosResumenMovimientos.Show 1
           Case Is = "Nodo020110"
                '----- 0208020110 Relación de Pagos para Depósito
                MBReportesDiariosPagosDeposito.Show 1
           Case Is = "Nodo020111"
                '----- 0208020111 Relación de Refrendos para Depósito
                MBReportesDiariosRefrendosDeposito.Show 1
           Case Is = "Nodo020112"
                '----- 0208020112 Relación de Boletas Diarias
                MBReportesDiariosBoletasDiariasDeposito.Show 1
           Case Is = "Nodo020113"
                '----- 0208020113 Inventario de Cartera por Boleta
                MBReportesDiariosInventarioCarteraBoleta.Show 1
           Case Is = "Nodo020114"
                '----- 0208020114 Saldos de Boletas
                MBReportesDiariosSaldosBoletas.Show 1
           Case Is = "Nodo020115"
                '----- 0208020115 Entradas de Préstamos por Pagar
                MBReportesDiariosEntradasPrestamosPorPagar.Show 1
           Case Is = "Nodo020116"
                '----- 0208020116 Movimientos en EXCEL
                MBReportesDiariosMovimientosExcel.Show 1
           Case Is = "Nodo020117"
                '----- 0208020117 Préstamos Vigentes por Usuario
                MBReportesDiariosPrestamosVigentesPorUsuario.Show 1
           Case Is = "Nodo020118"
                '----- 0208020118 Relación de Bonificaciones
                MBReportesDiariosRelacionBonificaciones.Show 1
           Case Is = "Nodo020119"
                '----- 0208020119 Relación de Abonitos NO Aplicados
                MBReportesDiariosRelacionAbonitosNOAplicados.Show 1
           Case Is = "Nodo020120"
                '----- 0208020120 Gastos Realizados
                MBReportesDiariosGastosRealizados.Show 1
           Case Is = "Nodo020121"
                '----- 0208020121 Acumulado de Clientes
                MBReportesDiariosAcumuladoClientes.Show 1
           Case Is = "Nodo020122"
                '----- 0208020122 Préstamos Nuevos por Tipo de Préstamo
                MBReportesDiariosPrestamosTipoPrestamo.Show 1
           Case Is = "Nodo020123"
                '----- 0208020123 Boletas Extemporáneas por Tipo de Préstamo
                MBReportesDiariosBoletasExtemporaneasTipoPrestamo.Show 1
           Case Is = "Nodo020201"
                '----- 0208020201 Adjudicaciones
                MBReportesAdjudicacionAdjudicaciones.Show 1
           Case Is = "Nodo020202"
                '----- 0208020202 Boletas Vencidas
                MBReportesAdjudicacionBoletasVencidas.Show 1
           Case Is = "Nodo020203"
                '----- 0208020203 Extemporáneas
                MBReportesAdjudicacionExtemporaneas.Show 1
           Case Is = "Nodo020204"
                '----- 0208020204 Facturas de Adjudicaciones
                MBReportesAdjudicacionFacturas.Show 1
           Case Is = "Nodo020205"
                '----- 0208020205 Extemporáneas Recuperadas
                MBReportesAdjudicacionExtemporaneasRecuperadas.Show 1
           Case Is = "Nodo020206"
                '----- 0208020206 Adjudicaciones y Extemporáneas con Precio de Venta
                MBReportesAdjudicacionAdjudicacionesExtemporaneasPrecioVenta.Show 1
           Case Is = "Nodo020301"
                '----- 0208020301 Inventario Desglosado
                MBReportesAuditoriaInventarioDesglosado.Show 1
           Case Is = "Nodo020302"
                '----- 0208020302 Historia de Cliente
                MBReportesAuditoriaHistorialCliente.Show 1
           Case Is = "Nodo020303"
                '----- 0208020303 Préstamos Mayores
                MBReportesAuditoriaPrestamosMayores.Show 1
           Case Is = "Nodo020304"
                '----- 0208020304 Boletas Vigentes con Cotización
                MBReportesAuditoriaBoletasVigentesCotizacion.Show 1
           Case Is = "Nodo020305"
                '----- 0208020305 Liquidaciones
                MBReportesAuditoriaLiquidaciones.Show 1
           Case Is = "Nodo020306"
                '----- 0208020306 Tasa Preferencial
                MBReportesAuditoriaTasaPreferencial.Show 1
           Case Is = "Nodo020307"
                '----- 0208020307 Listado de Préstamos para Auditoría
                MBReportesAuditoriaListadoPrestamos.Show 1
           Case Is = "Nodo020308"
                '----- 0208020308 Boletas Adjudicadas y Extemporáneas con Historial
                MBReportesAuditoriaBoletasAdjudicadasHistorial.Show 1
           Case Is = "Nodo020401"
                '----- 0208020401 Inventario
                MBReportesOperativosInventario.Show 1
           Case Is = "Nodo020402"
                '----- 0208020402 Vencimiento de Boletas
                MBReportesOperativosVencimientosBoletas.Show 1
           Case Is = "Nodo020403"
                '----- 0208020403 Capital Refrendado
                MBReportesOperativosCapitalRefrendado.Show 1
           Case Is = "Nodo020404"
                '----- 0208020404 Cálculo de Utilidad Cambiaria
                MBReportesOperativosCalculoUtilidadCambiaria.Show 1
           Case Is = "Nodo020405"
                '----- 0208020405 Promociones por Boleta
                MBReportesOperativosPromocionesBoleta.Show 1
           Case Is = "Nodo020406"
                '----- 0208020406 Promociones por Usuario
                MBReportesOperativosPromocionesUsuario.Show 1
           Case Is = "Nodo020407"
                '----- 0208020407 Cotización de Oro
                MBReportesOperativosCotizacionOro.Show 1
           Case Is = "Nodo020408"
                '----- 0208020408 Cotización de Plata
                MBReportesOperativosCotizacionPlata.Show 1
           '*****************************
           '*                           *
           '*     C A T A L O G O S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0301"
                '----- 02080301 Usuarios
                MBCatalogosUsuarios.Show 1
           Case Is = "Nodo0302"
                '----- 02080302 Días Festivos
                MBCatalogosDiasFestivos.Show 1
           Case Is = "Nodo0303"
                '----- 02080303 Clientes
                ClienteEDICION = False
                AltaClienteNUEVO = False
                NombreClienteNUEVO = ""
                NumeroClienteEDICION = 0
                MBCatalogosClientes.Show 1
           Case Is = "Nodo0304"
                '----- 02080304 Configuración Parámetros
                MBCatalogosConfiguracionParametros.Show 1
           Case Is = "Nodo0305"
                '----- 02080305 Cotización de Oro
                MBCatalogosCotizacionOro.Show 1
           Case Is = "Nodo0306"
                '----- 02080306 Clasificación de Aparatos
                MBCatalogosClasificacionAparatos.Show 1
           Case Is = "Nodo0307"
                '----- 02080307 Cotización del Dólar
                MBCatalogosCotizacionDolar.Show 1
           Case Is = "Nodo0308"
                '----- 02080308 Sucursales
                MBCatalogosSucursales.Show 1
           Case Is = "Nodo0309"
                '----- 02080309 Socios
                MBCatalogosSocios.Show 1
           Case Is = "Nodo0310"
                '----- 02080310 Promociones
                MBCatalogosPromociones.Show 1
           Case Is = "Nodo0311"
                '----- 02080311 Cotización de Plata
                MBCatalogosCotizacionPlata.Show 1
           Case Is = "Nodo0312"
                '----- 02080312 Cajas
                MBCatalogosCajas.Show 1
    End Select
End Sub
Private Sub ArbolBoletas_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       ArbolBoletas_DblClick
       Exit Sub
    End If
End Sub
Private Sub ArbolElectronicos_DblClick()
    Select Case ArbolElectronicos.SelectedItem.Key
           '****************************************************
           '*                                                  *
           '*     O P C I O N E S    P R I N C I P A L E S     *
           '*                                                  *
           '****************************************************
           Case Is = "Nodo01"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 021001 Entrada a Inventario
                MECapturaEntradasInventario.Show 1
           Case Is = "Nodo02"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 021002 Salidas de Inventario
                MECapturaSalidasInventario.Show 1
           Case Is = "Nodo03"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 021003 Devoluciones de Inventario
                MECapturaDevolucionesInventario.Show 1
           Case Is = "Nodo04"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 021004 Inventario Físico
                MECapturaInventarioFisico.Show 1
           '*****************************
           '*                           *
           '*     U T I L E R I A S     *
           '*                           *
           '*****************************
           Case Is = "Nodo050101"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0210050101 Revaluación de Precios
                MEUtileriasInventarioRevaluacionPrecios.Show 1
           Case Is = "Nodo050102"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0210050102 Restauración de Inventario
                MEUtileriasInventarioRestauracion.Show 1
           Case Is = "Nodo050103"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0210050103 Cambio de Código de Producto
                MEUtileriasInventarioCambioCodigosProductos.Show 1
           Case Is = "Nodo050104"
                '----- 0210050104 Cancelación de Separados
                MEUtileriasInventarioCancelacionSeparados.Show 1
           Case Is = "Nodo050201"
                '----- 0210050201 Exportación de Salidas
                MEUtileriasInterfasesExportacionSalidas.Show 1
           Case Is = "Nodo050202"
                '----- 0210050202 Importación de Entradas
                MEUtileriasInterfasesImportacionEntradas.Show 1
           Case Is = "Nodo050301"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0210050301 Cancelación de Ventas de Electrónicos
                MEUtileriasVentasElectronicosCancelacion.Show 1
           Case Is = "Nodo050302"
                '----- 0210050302 Reimpresión de Ticket de Ventas de Electrónicos
                MEUtileriasVentasElectronicosReimpresionTicket.Show 1
           Case Is = "Nodo050303"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0210050303 Corrección de Usuarios de Ventas de Electrócnios
                MEUtileriasVentasElectronicosCorreccionUsuario.Show 1
           Case Is = "Nodo050304"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0210050304 Activación de Notas de Mostrador
                MEUtileriasVentasElectronicosActivacionNota.Show 1
           Case Is = "Nodo050305"
                '----- 0210050305 Depuración de Notas de Mostrador
                MEUtileriasVentasElectronicosDepuracionNota.Show 1
           Case Is = "Nodo050306"
                '----- 0210050306 Reimpresión de Nota de Mostrador
                MEUtileriasVentasElectronicosReimpresionNota.Show 1
           Case Is = "Nodo050307"
                '----- 0210050307 Hitorial de Ventas de Electrónicos
                MEUtileriasVentasElectronicosHistorial.Show 1
           '***************************
           '*                         *
           '*     R E P O R T E S     *
           '*                         *
           '***************************
           Case Is = "Nodo060101"
                '----- 0210060101 Catálogo de Empresas
                MEReportesCatalogoEmpresas.Show 1
           Case Is = "Nodo060102"
                '----- 0210060102 Catálogo de Clasificaciones
                MEReportesCatalogoClasificaciones.Show 1
           Case Is = "Nodo060103"
                '----- 0210060103 Catálogo de Sub Clasificaciones
                MEReportesCatalogoSubClasificaciones.Show 1
           Case Is = "Nodo060104"
                '----- 0210060104 Catálogo de Proveedores
                MEReportesCatalogoProveedores.Show 1
           Case Is = "Nodo060105"
                '----- 0210060105 Catálogo de Unidades de Medida
                MEReportesCatalogoUnidadesMedida.Show 1
           Case Is = "Nodo060106"
                '----- 0210060106 Catálogo de Productos
                MEReportesCatalogoProductos.Show 1
           Case Is = "Nodo060201"
                '----- 0210060201 Inventario de Mostrador
                MEReportesOperativosInventarioMostrador.Show 1
           Case Is = "Nodo060202"
                '----- 0210060202 Inventario Real VS Físico
                MEReportesOperativosInventarioRealVSFisico.Show 1
           Case Is = "Nodo060203"
                '----- 0210060203 Consumo Detallado
                MEReportesOperativosConsumosDetallado.Show 1
           Case Is = "Nodo060204"
                '----- 0210060204 Consumo Consolidado
                MEReportesOperativosConsumosConsolidado.Show 1
           Case Is = "Nodo060205"
                '----- 0210060205 Listado de Pre-Inventario
                MEReportesOperativosListadoPreInventario.Show 1
           Case Is = "Nodo060206"
                '----- 0210060206 Listado de Entradas a Inventario
                MEReportesOperativosEntradasInventario.Show 1
           Case Is = "Nodo060207"
                '----- 0210060207 Listado de Salidas de Inventario
                MEReportesOperativosSalidasInventario.Show 1
           Case Is = "Nodo060208"
                '----- 0210060208 Listado de Devoluciones de Inventario
                MEReportesOperativosDevolucionesInventario.Show 1
           Case Is = "Nodo060209"
                '----- 0210060209 Consumo por Producto
                MEReportesOperativosConsumoProducto.Show 1
           Case Is = "Nodo060210"
                '----- 0210060210 Revaluación de Precios
                MEReportesOperativosRevaluacionPrecios.Show 1
           Case Is = "Nodo060211"
                '----- 0210060211 Listado de Separados
                MEReportesOperativosListadoSeparados.Show 1
           Case Is = "Nodo060301"
                '----- 0210060301 Detalle de Ventas de Electrónicos
                MEReportesVentasDetalle.Show 1
           Case Is = "Nodo060302"
                '----- 0210060302 Ventas de Electrónicos por Vendedor
                MEReportesVentasVendedor.Show 1
           '*****************************
           '*                           *
           '*     C A T A L O G O S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0701"
                '----- 02100701 Clasificaciones
                MECatalogosClasificaciones.Show 1
           Case Is = "Nodo0702"
                '----- 02100702 Sub Clasificaciones
                MECatalogosSubClasificaciones.Show 1
           Case Is = "Nodo0703"
                '----- 02100703 Proveedores
                MECatalogosProveedores.Show 1
           Case Is = "Nodo0704"
                '----- 02100704 Unidades de Medida
                MECatalogosUnidadesMedida.Show 1
           Case Is = "Nodo0705"
                '----- 02100705 Productos
                MECatalogosProductos.Show 1
           Case Is = "Nodo0706"
                '----- 02100706 Empresas
                MECatalogosEmpresas.Show 1
           Case Is = "Nodo0707"
                '----- Clientes
                ClienteEDICION = False
                AltaClienteNUEVO = False
                NombreClienteNUEVO = ""
                NumeroClienteEDICION = 0
                MBCatalogosClientes.Show 1
           Case Is = "Nodo0708"
                '----- Usuarios
                MBCatalogosUsuarios.Show 1
           Case Is = "Nodo0709"
                '----- Vendedores
                MJCatalogosVendedores.Show 1
    End Select
End Sub
Private Sub ArbolElectronicos_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       ArbolElectronicos_DblClick
       Exit Sub
    End If
End Sub
Private Sub ArbolJoyeria_DblClick()
    '------ Menú de VENTAS DE JOYERIA
    Select Case ArbolJoyeria.SelectedItem.Key
           '*****************************
           '*                           *
           '*     U T I L E R I A S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0101"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02090101 Entradas
                TipoMovimientoGLOBAL = "ENTRADA"
                MJUtileriasVentasEntradasSalidas.Show 1
           Case Is = "Nodo0102"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02090102 Salidas
                TipoMovimientoGLOBAL = "SALIDA"
                MJUtileriasVentasEntradasSalidas.Show 1
           Case Is = "Nodo0103"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02090103 Inventario Físico
                MJUtileriasVentasInventarioFisico.Show 1
           Case Is = "Nodo0104"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02090104 Restauración de Inventario
                MJUtileriasVentasRestauracionInventario.Show 1
           Case Is = "Nodo0105"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02090105 Cancelaciones
                MJUtileriasVentasCancelaciones.Show 1
           Case Is = "Nodo0106"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02090106 Correcciones de Usuarios
                MJUtileriasVentasCorreccionesUsuarios.Show 1
           Case Is = "Nodo0107"
                '----- 02090107 Reimpresión de Tickets
                MJUtileriasVentasReimpresionTickets.Show 1
           Case Is = "Nodo0108"
                '----- 02090108 Historial
                MJUtileriasVentasHistorial.Show 1
           '***************************
           '*                         *
           '*     R E P O R T E S     *
           '*                         *
           '***************************
           Case Is = "Nodo020101"
                '----- 0209020101 Ventas por Categoría y Clasificación
                MJReportesVentasCategoriaClasificacion.Show 1
           Case Is = "Nodo020102"
                '----- 0209020102 Ventas por Vendedor
                MJReportesVentasVendedor.Show 1
           Case Is = "Nodo020103"
                '----- 0209020103 Inventario Real
                MJReportesVentasInventarioReal.Show 1
           Case Is = "Nodo020104"
                '----- 0209020104 Inventario Real contra Físico
                MJReportesVentasInventarioRealContraFisico.Show 1
           Case Is = "Nodo020105"
                '----- 0209020105 Entradas a Inventario
                MJReportesVentasEntradasInventario.Show 1
           Case Is = "Nodo020106"
                '----- 0209020106 Salidas de Inventario
                MJReportesVentasSalidasInventario.Show 1
           '*****************************
           '*                           *
           '*     C A T A L O G O S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0301"
                '----- 02090301 Categorías de Venta
                MJCatalogosCategoriasVenta.Show 1
           Case Is = "Nodo0302"
                '----- 02090302 Clasificación de Venta
                MJCatalogosClasificacionesVenta.Show 1
           Case Is = "Nodo0303"
               '----- 02090303 Cotización de Venta
                MJCatalogosCotizacionVenta.Show 1
           Case Is = "Nodo0304"
                '----- 02090304 Vendedores
                MJCatalogosVendedores.Show 1
    End Select
End Sub
Private Sub ArbolJoyeria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       ArbolJoyeria_DblClick
       Exit Sub
    End If
End Sub
Private Sub ArbolOroPlata_DblClick()
    Select Case ArbolOroPlata.SelectedItem.Key
           '*********************************************
           '*                                           *
           '*     O P C I O N    P R I N C I P A L      *
           '*                                           *
           '*********************************************
           Case Is = "Nodo01"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 021201 Compra de Oro y Plata
                MMCapturaCompraOroPlata.Show 1
           '*****************************
           '*                           *
           '*     U T I L E R I A S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0201"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02120201 Cancelación de Compra de Oro y Plata
                MMUtileriasOroPlataCancelaciones.Show 1
           Case Is = "Nodo0202"
                '----- 02120202 Reimpresión de Tickets
                MMUtileriasOroPlataReimpresionTickets.Show 1
           Case Is = "Nodo0203"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02120203 Corrección de Usuarios
                MMUtileriasOroPlataCorreccionUsuarios.Show 1
           '***************************
           '*                         *
           '*     R E P O R T E S     *
           '*                         *
           '***************************
           Case Is = "Nodo0301"
                '----- 02120301 Reporte de Oro y Plata Vigentes
                MMReportesOroPlataVigentes.Show 1
           Case Is = "Nodo0302"
                '----- 02120302 Reprote de Salidas de Oro y Plata
                MMReportesOroPlataSalidas.Show 1
           '***************************
           '*                         *
           '*     P R O C E S O S     *
           '*                         *
           '***************************
           Case Is = "Nodo0401"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02120401 Salidas de Oro y Plata
                MMProcesosOroPlataSalidas.Show 1
           '*****************************
           '*                           *
           '*     C A T A L O G O S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0501"
                '----- 02120501 Catálogo de Oro y Plata
                MMCatalogosOroPlata.Show 1
    End Select
End Sub
Private Sub ArbolOroPlata_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       ArbolOroPlata_DblClick
       Exit Sub
    End If
End Sub
Private Sub ArbolServicios_DblClick()
    Select Case ArbolServicios.SelectedItem.Key
           '**********************************************
           '*                                            *
           '*     O P C I O N     P R I N C I P A L      *
           '*                                            *
           '**********************************************
           Case Is = "Nodo01"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 021101 Captura de Servicios
                MSCapturaServicios.Show 1
           '*****************************
           '*                           *
           '*     U T I L E R I A S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0201"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02110201 Cancelación de Notas de Servicio
                MSUtileriasServiciosCancelaciones.Show 1
           Case Is = "Nodo0202"
                '----- 02110202 Reimpresión de Tickets
                MSUtileriasServiciosReimpresionTickets.Show 1
           Case Is = "Nodo0203"
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 02110203 Corrección de Usuarios
                MSUtileriasServiciosCorreccionUsuarios.Show 1
           '***************************
           '*                         *
           '*     R E P O R T E S     *
           '*                         *
           '***************************
           Case Is = "Nodo030101"
                '----- 02110301 Movimientos de Servicios
                MSReportesServiciosMovimientos.Show 1
           Case Is = "Nodo030102"
                '----- 02110302 Cancelaciones de Servicios
                MSReportesServiciosCancelaciones.Show 1
           '*****************************
           '*                           *
           '*     C A T A L O G O S     *
           '*                           *
           '*****************************
           Case Is = "Nodo0401"
                '----- 02110401 Servicios
                MSCatalogosServicios.Show 1
    End Select
End Sub
Private Sub ArbolServicios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       KeyCode = 0
       ArbolServicios_DblClick
       Exit Sub
    End If
End Sub
Private Sub Boton_Click(Index As Integer)
    '----- Valido que se haya abierto una sesión
    If NoUsuarioGLOBAL = 0 And (Index >= 1 And Index <= 13) Then
       MensajeError "Para Entrar a esta Opción debe de abrir una Sesión de Trabajo"
       Exit Sub
    End If
    Select Case Index
           Case Is = 1
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0201 Préstamos Tradicionales
                MBCapturaPrestamosTradicional.Show 1
           Case Is = 2
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0202 Préstamos de Pagos
                MBCapturaPrestamosPagos.Show 1
           Case Is = 3
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0203 Movimeintos de Tradicional
                MBCapturaMovimientosTradicional.Show 1
           Case Is = 4
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0204 Movimeintos de Pagos
                MBCapturaMovimientosPagos.Show 1
           Case Is = 5
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0205 Dólares
                MBCapturaDolares.Show 1
           Case Is = 6
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0206 Venta de Joyería
                MJCapturaVentasJoyeria.Show 1
           Case Is = 7
                '----- Valido CIERRE DIARIO
                If PrimerCierre() = "NO" Then
                   If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                      Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                   If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                      Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                      Exit Sub
                   End If
                End If
                '----- 0207 Venta de Electrónicos
                MECapturaVentasElectronicos.Show 1
           Case Is = 8
                '----- Muestra Menú de Módulo de Boletas
                MuestraMenu "BOLETAS"
           Case Is = 9
                '----- Muestra Menú de Módulo de Joyería
                MuestraMenu "JOYERIA"
           Case Is = 10
                '----- Muestra Menú de Módulo de Electrónicos
                MuestraMenu "ELECTRONICOS"
           Case Is = 11
                '----- Muestra Menú de Módulo de Servicios
                MuestraMenu "SERVICIOS"
           Case Is = 12
                '----- Muestra Menú de Módulo de Oro y Plata
                MuestraMenu "OROYPLATA"
           Case Is = 13
                '----- 0208010802 Historial del Cliente
                MBUtileriasProcesosHistorialCliente.Show 1
           Case Is = 14
                '----- 0208010807 Cierre Diario
                MBUtileriasProcesosCierreDiario.Show 1
           Case Is = 15
                '----- Salir del Sistema
                Unload Me
    End Select
End Sub
Private Sub Campo_GotFocus(Index As Integer)
    Campo(Index).BackColor = YELLOW
    Campo(Index).SelStart = 0
    Campo(Index).SelLength = Len(Campo(Index).Text)
    ValorFirst = Campo(Index).Text
End Sub
Private Sub Campo_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Campo(Index).Text = ValorFirst
    End If
End Sub
Private Sub Campo_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If Index = 0 Then
          '----- Valido que se haya abierto una sesión
          If NoUsuarioGLOBAL = 0 And Trim(Campo(0).Text) <> "EXIT" Then
             MensajeError "Para Entrar a esta Opción debe de abrir una Sesión de Trabajo"
             Exit Sub
          End If
          Select Case Trim(Campo(0).Text)
                 Case Is = "PTRA"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0201 Préstamos Tradicionales
                      MBCapturaPrestamosTradicional.Show 1
                 Case Is = "PPAG"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0202 Préstamos de Pagos
                      MBCapturaPrestamosPagos.Show 1
                 Case Is = "MTRA"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0203 Movimeintos de Tradicional
                      MBCapturaMovimientosTradicional.Show 1
                 Case Is = "MPAG"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0204 Movimeintos de Pagos
                      MBCapturaMovimientosPagos.Show 1
                 Case Is = "DOL"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0205 Dólares
                      MBCapturaDolares.Show 1
                 Case Is = "VJOY"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0206 Venta de Joyería
                      MJCapturaVentasJoyeria.Show 1
                 Case Is = "VELE"
                      '----- Valido CIERRE DIARIO
                      If PrimerCierre() = "NO" Then
                         If ValidaCierre(Format(FechaSISTEMACierre, "yyyymmdd")) = "NO" Then
                            Mensaje "Fecha de Sistema NO CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                         If ValidaCierre(Format(FechaSISTEMA, "yyyymmdd")) = "SI" Then
                            Mensaje "Fecha de Sistema CERRADA, movimiento NO Procede"
                            Exit Sub
                         End If
                      End If
                      '----- 0207 Venta de Electrónicos
                      MECapturaVentasElectronicos.Show 1
                 Case Is = "BOL"
                      '----- Muestra Menú de Módulo de Boletas
                      MuestraMenu "BOLETAS"
                 Case Is = "JOY"
                      '----- Muestra Menú de Módulo de Joyería
                      MuestraMenu "JOYERIA"
                 Case Is = "ELE"
                      '----- Muestra Menú de Módulo de Electrónicos
                      MuestraMenu "ELECTRONICOS"
                 Case Is = "SER"
                      '----- Muestra Menú de Módulo de Servicios
                      MuestraMenu "SERVICIOS"
                 Case Is = "OYP"
                      '----- Muestra Menú de Módulo de Oro y Plata
                      MuestraMenu "OROYPLATA"
                 Case Is = "EXIT"
                      '----- Salir del Sistema
                      Unload Me
          End Select
          Campo(0).Text = ""
       End If
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Configuracion_Click(Index As Integer)
    On Error GoTo ErrorRespaldo
    If Index = 7 Then
       If PlataformaDATOS = "ACCESS" Then
          '----- Mensaje de AVISO
          Mensaje "Para EJECUTAR ésta opción debe de asegurarse que la Memoria" & Salto & _
                  "USB de Respaldo esta conectada a éste Equipo y que ningún" & Salto & _
                  "Usuario tenga abierto el sistema en algún otro Equipo"
          '----- Inicializo Variables
          L1 = "": L2 = "": L3 = "": L4 = ""
          '----- Verifico que exista Configuración de RESPLADOS
          If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO.TXT") = "" Then
             SwESCAPE = True
             MBConfiguracionRespaldo.Show 1
          End If
          '------ Obtengo Rutas de Respaldo
          Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO.TXT" For Input As #5
          Input #5, L1
          Input #5, L2
          Input #5, L3
          Input #5, L4
          Close #5
          '----- Defino Rutas
          RutaOrigenBASEDATOS = L1
          RutaRespaldo01BASEDATOS = L2
          RutaRespaldo02BASEDATOS = L3
          RutaRespaldo03BASEDATOS = L4
          '----- Verifico en que Respaldo Voy
          If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO-CONTROL.TXT") = "" Then
             NumeroRESPALDO = 0
          Else
             L0 = ""
             Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO-CONTROL.TXT" For Input As #10
             Input #10, L0
             Close #10
             NumeroRESPALDO = Val(L0)
          End If
          '----- Siguiente Respaldo
          NumeroRESPALDO = NumeroRESPALDO + 1
          '----- Verfico que solo haya 7 Respaldos Máximo
          If NumeroRESPALDO > 7 Then
             '----- Comienzo de Nuevo en UNO
             NumeroRESPALDO = 1
          End If
          '----- Despliego Mensaje
          Titulo.Left = (Me.width - Titulo.width) / 2
          Titulo.Top = (Me.height - Titulo.height) / 2
          Titulo.Visible = True
          DoEvents
          Screen.MousePointer = 11
          '----- Cierro BASE DE DATOS
          SCONEXION.Close
          Delay 3
          '****************************************************
          '*                                                  *
          '*     ARCHIVO DE DATOS BASEDATOSCASAEMPENO.MDB     *
          '*                                                  *
          '****************************************************
          '*             R E S P A L D O    U N O             *
          '****************************************************
          '----- Genero Archivos
          ArchivoDESTINO = RutaRespaldo01BASEDATOS + "BACKUP" + Format(NumeroRESPALDO, "00") + "BASEDATOSCASAEMPENO.MDB"
          ArchivoORIGEN = RutaOrigenBASEDATOS + "BASEDATOSCASAEMPENO.MDB"
          '----- Verifico si ya existe el archivo a respaldar
          If Dir(ArchivoDESTINO) <> "" Then
             Kill ArchivoDESTINO
          End If
          '----- Hago respaldo de Archivo de Origen
          FileCopy ArchivoORIGEN, ArchivoDESTINO
          '----- Guardo Log del Resplado
          Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO-LOG.TXT" For Append As #10
          Write #10, String(70, "=")
          Write #10, "R E S P A L D O    U N O    BASEDATOSCASAEMPENO.MDF"
          Write #10, String(70, "=")
          Write #10, "Archivo Origen: " + ArchivoORIGEN
          Write #10, "Archivo Destino: " + ArchivoDESTINO
          Write #10, "Respaldado Correctamente el día: " + Format(Now(), "dd/mmm/yyyy") + " a las " + Format(Now(), "hh:mm:ss ampm")
          Close #10
          '****************************************************
          '*                                                  *
          '*     ARCHIVO DE DATOS BASEDATOSCASAEMPENO.MDB     *
          '*                                                  *
          '****************************************************
          '*             R E S P A L D O    D O S             *
          '****************************************************
          If Vacio(RutaRespaldo02BASEDATOS) = "N" Then
             '----- Genero Archivos
             ArchivoDESTINO = RutaRespaldo02BASEDATOS + "BACKUP" + Format(NumeroRESPALDO, "00") + "BASEDATOSCASAEMPENO.MDB"
             ArchivoORIGEN = RutaOrigenBASEDATOS + "BASEDATOSCASAEMPENO.MDB"
             '----- Verifico si ya existe el archivo a respaldar
             If Dir(ArchivoDESTINO) <> "" Then
                Kill ArchivoDESTINO
             End If
             '----- Hago respaldo de Archivo de Origen
             FileCopy ArchivoORIGEN, ArchivoDESTINO
             '----- Guardo Log del Resplado
             Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO-LOG.TXT" For Append As #10
             Write #10, String(70, "=")
             Write #10, "R E S P A L D O    D O S     BASEDATOSCASAEMPENO.MDF"
             Write #10, String(70, "=")
             Write #10, "Archivo Origen: " + ArchivoORIGEN
             Write #10, "Archivo Destino: " + ArchivoDESTINO
             Write #10, "Respaldado Correctamente el día: " + Format(Now(), "dd/mmm/yyyy") + " a las " + Format(Now(), "hh:mm:ss ampm")
             Close #10
          End If
          '****************************************************
          '*                                                  *
          '*     ARCHIVO DE DATOS BASEDATOSCASAEMPENO.MDB     *
          '*                                                  *
          '****************************************************
          '*            R E S P A L D O    T R E S            *
          '****************************************************
          If Vacio(RutaRespaldo03BASEDATOS) = "N" Then
             '----- Genero Archivos
             ArchivoDESTINO = RutaRespaldo03BASEDATOS + "BACKUP" + Format(NumeroRESPALDO, "00") + "BASEDATOSCASAEMPENO.MDB"
             ArchivoORIGEN = RutaOrigenBASEDATOS + "BASEDATOSCASAEMPENO.MDB"
             '----- Verifico si ya existe el archivo a respaldar
             If Dir(ArchivoDESTINO) <> "" Then
                Kill ArchivoDESTINO
             End If
             '----- Hago respaldo de Archivo de Origen
             FileCopy ArchivoORIGEN, ArchivoDESTINO
             '----- Guardo Log del Resplado
             Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-RESPALDO-LOG.TXT" For Append As #10
             Write #10, String(70, "=")
             Write #10, "R E S P A L D O    T R E S    BASEDATOSCASAEMPENO.MDF"
             Write #10, String(70, "=")
             Write #10, "Archivo Origen: " + ArchivoORIGEN
             Write #10, "Archivo Destino: " + ArchivoDESTINO
             Write #10, "Respaldado Correctamente el día: " + Format(Now(), "dd/mmm/yyyy") + " a las " + Format(Now(), "hh:mm:ss ampm")
             Close #10
          End If
          Screen.MousePointer = 0
          Mensaje "RESPALDO de la Base de Datos Realizado con Éxito"
          Close
          End
       Else
          Mensaje "ESTA OPCION SOLO ESTA ACTIVA PARA LA PLATAFORMA DE DATOS DE ACCESS 2000"
          Exit Sub
       End If
    End If
    If Index = 8 Then
       '----- Modificar Base de Datos
       MBConfiguracionModificacionBaseDatos.Show 1
    End If
    Exit Sub
ErrorRespaldo:
    If Err.Number = 70 Then
       MensajeError "La Base de DATOS está abierta por otro Usuario, resplado NO Procede"
       Titulo.Visible = False
       Close
       End
    End If
    If Err.Number = 76 Then
       MensajeError "La Memoria USB NO se encuentra conectada al Equipo, resplado NO Procede"
       Titulo.Visible = False
       Close
       End
    End If
    Mensaje "ERROR: " & Err.Number & Salto & "DESCRIPCION: " & Err.Description
End Sub
Private Sub CorteTicket_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Parámetro de Corte de Ticket SI
                CorteTicket(1).CHECKED = True
                CorteTicket(2).CHECKED = False
                '----- Grabo Parámetro
                If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT") <> "" Then
                   Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT"
                End If
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT" For Output As #5
                CorteTicketGLOBAL = "SI"
                Write #5, CorteTicketGLOBAL
                Close #5
                
           Case Is = 2
                '----- Parámetro de Corte de Ticket NO
                CorteTicket(1).CHECKED = False
                CorteTicket(2).CHECKED = True
                '----- Grabo Parámetro
                If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT") <> "" Then
                   Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT"
                End If
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT" For Output As #5
                CorteTicketGLOBAL = "NO"
                Write #5, CorteTicketGLOBAL
                Close #5
    End Select
End Sub
Private Sub Form_Activate()
    On Error GoTo ErrorAct
    If SwInicio = 1 Then
       '----- Despliego Fondo
       DoEvents
       DespliegaFondo
       DoEvents
       '----- Despliego Fecha Actual
       StatusBar1.Panels(8).Text = Format(FechaSISTEMA, "dd-mmm-yyyy")
       '----- Despliego la Primera Fecha
       StatusBar1.Panels(9).Text = Format(DeterminaHoraServidor(), "hh:mm:ss")
       '----- Despliego Plataforma de Datos
       If PlataformaDATOS = "ACCESS" Then
          StatusBar1.Panels(7) = NombreDATABASE
          StatusBar1.Panels(7).ToolTipText = Format(DatabaseNOMBRE, "<")
       Else
          StatusBar1.Panels(7) = NombreDATABASE
          StatusBar1.Panels(7).ToolTipText = ServidorDATABASE
       End If
       '----- Despliego Número de Caja
       StatusBar1.Panels(5) = "Caja: " & NumeroCAJA
       '----- Despliego si el Sistema tiene Ticket o No
       If ConTICKET = "SI" Then
          StatusBar1.Panels(6) = "Con TICKET"
       Else
          StatusBar1.Panels(6) = "Sin TICKET"
       End If
       VerificaCatalogos
       '----- Capturo Usuario
       SWAcceso = "PRINCIPAL"
       MBCapturaUsuario.Show 1
       '----- Habilito Menú
       HabilitaMenuPrincipal
       '----- Despliego Nombre de Usuario
       If Vacio(CambioCajaGLOBAL) = "N" Then
          StatusBar1.Panels(3) = NombreUsuarioGLOBAL + " - " + IIf(CambioCajaGLOBAL = "SI", "Sin CAJA", "Con CAJA")
       End If
       StatusBar1.Panels(4) = IIf(Vacio(PerfilGLOBAL) = "S", "", "PERFIL: " & PerfilGLOBAL)
       SwInicio = 0
       '----- Valido Registro del Sistema
       If NumeroRegistroSISTEMA = "NO" Then
          MBRegistroSistema.Show 1
          VerificaRegistroSistema NoSucursalGLOBAL
          Exit Sub
       End If
       '----- Valido Soporte Administrativo
       If Format(PerfilGLOBAL, ">") = "ADMINISTRADOR" Or UsuarioGLOBAL = "ADMINISTRADOR" Then
          Configuracion(6).Enabled = True
          Configuracion(8).Enabled = True
          SoporteAdministrativo(1).Enabled = True
          SoporteAdministrativo(2).Enabled = True
          SoporteAdministrativo(3).Enabled = True
          SoporteAdministrativo(4).Enabled = True
       Else
          Configuracion(6).Enabled = False
          Configuracion(8).Enabled = False
          SoporteAdministrativo(1).Enabled = False
          SoporteAdministrativo(2).Enabled = False
          SoporteAdministrativo(3).Enabled = False
          SoporteAdministrativo(4).Enabled = False
       End If
    End If
    If SwInicio = 2 Then
       '----- ERROR: Ya existe en ejecución el Módulo
       Mensaje "Ya EXISTE en Ejecución el Sistema de Casas de Empeño SICAE." + Salto + "Favor de buscarlo en la Barra de Menú de su Windows" + Salto + "Gracias"
       Unload Me
    End If
    If SwInicio = 3 Then
       '----- ERROR: Falta Archivo de Configuración
       Mensaje "No se localiza el Archivo de Configuración del Sistema de Casas de Empeño SICAE." + Salto + "Favor de comunicarse con el Proveedor de su Sistem" + Salto + "Gracias"
       Unload Me
    End If
    If SwInicio = 4 Then
       '----- ERROR: No se Localizo la Base de Datos
       Mensaje "No se localiza la Base de Datos del Sistema de Casa de Empeño SICAE." + Salto + "Favor de comunicarse con el Proveedor de su Sistema" + Salto + "Gracias"
       Unload Me
    End If
    If SwInicio = 5 Then
       '----- ERROR: Salida sin mensaje
       Unload Me
    End If
    If SwInicio = 6 Then
       '----- ERROR: No hay Impresoras Instaladas
       Mensaje "No hay ninguna Impresora Instalada." + Salto + "Favor de comunicarse con el Proveedor de su Sistema" + Salto + "Gracias"
       Unload Me
    End If
    Exit Sub
ErrorAct:
    If Err = 52 Then
       DisplayIt
       Unload Me
    End If
    If Err = 340 Then
       DisplayIt
       Unload Me
    End If
    Mensaje "Error: " & Err.Number & Salto & "Descripción: " & Err.Description
    SwInicio = 5
End Sub
Private Sub Form_Load()
    On Error GoTo ErrorLoad
    '----- Activo Actualización de Fecha por Timer (cada 1 minuto)
    SWFechaCambio = True
    '----- Agrega Impresoras a Menú
    SwESCAPE = False
    AgregaImpresoras
    If SwESCAPE = True Then
       SwInicio = 6
       Exit Sub
    End If
    '----- Cargo Meses
    Meses(1) = "ENERO"
    Meses(2) = "FEBRERO"
    Meses(3) = "MARZO"
    Meses(4) = "ABRIL"
    Meses(5) = "MAYO"
    Meses(6) = "JUNIO"
    Meses(7) = "JULIO"
    Meses(8) = "AGOSTO"
    Meses(9) = "SEPTIEMBRE"
    Meses(10) = "OCTUBRE"
    Meses(11) = "NOVIEMBRE"
    Meses(12) = "DICIEMBRE"
    '----- Definición Inicial
    Salto = Chr(13) + "" + Chr(10)
    SwInicio = 1
    FileError = "C:\CONFIGURACION SICAE\ErrorSICAE.txt"
    NoUsuarioGLOBAL = 0
    NombreUsuarioGLOBAL = ""
    UsuarioGLOBAL = ""
    ExtensionFOTO = "JPG"
    Timer1.Enabled = False
    Timer4.Enabled = False
    Campo(0).MaxLength = 5
    '----- Verifico si no hay una ejecución del sistema previa
    If App.PrevInstance = True Then
       SwInicio = 2
       Exit Sub
    End If
    '----- Verifico que exista archivo de control
    If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT") = "" Then
       SwESCAPE = True
       MBConfiguracionInicial.Show 1
    End If
    '----- Obtengo rutas de acceso
    Screen.MousePointer = 11
VuelveLEER:
    L0 = "": L1 = "": L2 = "": L3 = "": L4 = "": L5 = "": L6 = "": L7 = "": L8 = "": L9 = "": L10 = "": L11 = "": L12 = "": L13 = ""
    Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT" For Input As #5
    Input #5, L0
    Input #5, L1
    Input #5, L2
    Input #5, L3
    Input #5, L4
    Input #5, L5
    Input #5, L6
    Input #5, L7
    Input #5, L13
    Input #5, L8
    Input #5, L9
    Input #5, L10
    Input #5, L11
    Input #5, L12
    Close #5
    '----- Defino Rutas y Datos Principales del Sistema de Casas de Empeño SICAE
    RutaEJECUTABLES = L0
    DatabaseNOMBRE = L1 + L9 + ".mdb"
    DatabaseNOMBRETemp = L1 + L9 + "TEMP.mdb"
    RutaREPORTES = L2
    RutaBUFFER = L3 + "Buffer.mdb"
    RutaBUFFERTemp = L3 + "BufferTEMP.mdb"
    RutaAPARATOS = L1 + "BASEDATOSAPARATOS.mdb"
    RutaEXPORTADOS = L4
    RutaCALCULADORA = L5
    ConTICKET = L6
    NumeroCAJA = L7
    RutaFOTOSClientes = L13
    PlataformaDATOS = L8
    NombreDATABASE = L9
    ServidorDATABASE = L10
    UsuarioDATABASE = L11
    PasswordDATABASE = L12
    NombreDATABASEAPARATOS = "BASEDATOSAPARATOS"
    '----- Abro Base de Datos Principal
    If PlataformaDATOS = "ACCESS" Then
       '*************************
       '*                       *
       '*      A C C E S S      *
       '*                       *
       '*************************
       Set SCONEXION = New ADODB.Connection
       ConexionSTRING = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & DatabaseNOMBRE
       SCONEXION.ConnectionString = ConexionSTRING
       SCONEXION.CursorLocation = adUseClient
       SCONEXION.CommandTimeout = 120
       SCONEXION.Open
       '*******************************************************
       '*                                                     *
       '*      C A T A L O G O    D E    A P A R A T O S      *
       '*                                                     *
       '*******************************************************
       Set SAPARATOS = New ADODB.Connection
       ConexionSTRING = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & RutaAPARATOS
       SAPARATOS.ConnectionString = ConexionSTRING
       SAPARATOS.CursorLocation = adUseClient
       SAPARATOS.CommandTimeout = 120
       SAPARATOS.Open
    Else
       '**********************************
       '*                                *
       '*      S Q L    S E R V E R      *
       '*                                *
       '**********************************
       Set SCONEXION = New ADODB.Connection
       ConexionSTRING = "driver={SQL Server};server=" & ServidorDATABASE & ";uid=" & UsuarioDATABASE & ";pwd=" & PasswordDATABASE & ";database=" & NombreDATABASE
       SCONEXION.ConnectionString = ConexionSTRING
       SCONEXION.CursorLocation = adUseClient
       SCONEXION.CommandTimeout = 120
       SCONEXION.Open
       '*****************************************************
       '*                                                   *
       '*      S Q L    S E R V E R    A P A R A T O S      *
       '*                                                   *
       '*****************************************************
       Set SAPARATOS = New ADODB.Connection
       ConexionSTRING = "driver={SQL Server};server=" & ServidorDATABASE & ";uid=" & UsuarioDATABASE & ";pwd=" & PasswordDATABASE & ";database=" & NombreDATABASEAPARATOS
       SAPARATOS.ConnectionString = ConexionSTRING
       SAPARATOS.CursorLocation = adUseClient
       SAPARATOS.CommandTimeout = 120
       SAPARATOS.Open
    End If
    '*************************
    '*                       *
    '*      B U F F E R      *
    '*                       *
    '*************************
    Set SBUFFER = New ADODB.Connection
    ConexionSTRING = "Provider=Microsoft.Jet.OLEDB.4.0;Data Source=" & RutaBUFFER
    SBUFFER.ConnectionString = ConexionSTRING
    SBUFFER.CursorLocation = adUseClient
    SBUFFER.CommandTimeout = 120
    SBUFFER.Open
    '----- Habilito Timers
    Timer1.Enabled = True
    Timer4.Enabled = True
    '----- Obtengo Fecha de Sistema
    FechaSISTEMA = Format(DeterminaFechaServidor(), "dd/mm/yyyy")
    FechaSISTEMACierre = Format(CDate(FechaSISTEMA) - 1, "dd/mm/yyyy")
    '----- Cargo Días de Meses
    DiasMeses(1) = 31
    DiasMeses(2) = IIf(Val(Mid(FechaSISTEMA, 7, 4)) Mod 4 = 0, 29, 28)
    DiasMeses(3) = 31
    DiasMeses(4) = 30
    DiasMeses(5) = 31
    DiasMeses(6) = 30
    DiasMeses(7) = 31
    DiasMeses(8) = 31
    DiasMeses(9) = 30
    DiasMeses(10) = 31
    DiasMeses(11) = 30
    DiasMeses(12) = 31
    Screen.MousePointer = 0
    '----- Obtengo Parámetros del Sistema
    ObtengoParametros
    '----- Registro del Sistema de Casas de Empeño SICAE
    If Dir("C:\CONFIGURACION SICAE\SICAE.DLL") = "" Then
       MBRegistroSistema.Show 1
    End If
    '----- Valido Registro
    If NoSucursalGLOBAL <> 0 Then
       VerificaRegistroSistema NoSucursalGLOBAL
    End If
    '----- Despliego Sucursal
    Me.Caption = "    SICAE - Sistema de Casas de Empeño  - 4.02.21 -   Sucursal   " & NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL + " [" + Format(NoSucursalGLOBAL, "00") + "]     Fecha de Cierre: " & Format(DameFechaUltimoCierre(NoSucursalGLOBAL), "dd-mmm-yyyy")
    TituloUsuarioGLOBAL = "@+@+@   Febrero 2014, Versión 4.02.21   @+@+@"
    '----- Verifico las Impresoras
    VerificaImpresoras
    '----- Obtengo Clave Dinámica Global del Password de Administrador
    If NoSucursalGLOBAL <> 0 Then
       ClaveDinamicaGLOBAL = ClaveDinamica(Format(FechaSISTEMA, "yyyymmdd"), Format(NoSucursalGLOBAL, "000"))
    Else
       ClaveDinamicaGLOBAL = "NIMDA"
    End If
    '----- Construyo Password Administrador
    PasswordADMINISTRADOR = "ADMIN" + Format(FechaSISTEMA, "dd") + Format(FechaSISTEMA, "mm") + Format(FechaSISTEMA, "yyyy")
    '----- Quito Botones
    For I = 1 To 14: Boton(I).Enabled = False: Next I
    Opciones(1).Enabled = False
    Opciones(2).Enabled = False
    Opciones(3).Enabled = False
    Opciones(4).Enabled = False
    Opciones(5).Enabled = False
    Opciones(6).Enabled = False
    Opciones(7).Enabled = False
    Opciones(8).Enabled = False
    Opciones(9).Enabled = False
    Opciones(10).Enabled = False
    Opciones(11).Enabled = False
    Opciones(12).Enabled = False
    Opciones(13).Enabled = False
    Opciones(14).Enabled = False
    '----- Determino Caracter de Búsqueda
    If PlataformaDATOS = "ACCESS" Then
       CaracterBUSQUEDA = "%"
    Else
       CaracterBUSQUEDA = "%"
    End If
    Exit Sub
ErrorLoad:
    If Err.Number = 52 Then
       DisplayIt
       SwInicio = 4
       Exit Sub
    End If
    If Err.Number = 62 Then
       Close #5
       Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT"
       Close
       End
    End If
    If Err.Number = -2147467259 Then
       Mensaje "Falló la Conexión de la Base de Datos, favor de contactar al Proveedor de su Sistema" + Salto + Salto + ConexionSTRING
       SwInicio = 5
       Exit Sub
    End If
    Mensaje "Error: " & Err.Number & Salto & "Descripción: " & Err.Description
    SwInicio = 5
End Sub
Private Sub Form_Unload(Cancel As Integer)
    If SwInicio = 0 Then
       If Siono("Desea Salir del Sistema de Casas de Empeño SICAE ? ") = False Then
          Cancel = True
          Exit Sub
       End If
    End If
    '----- Salir del Sistema
    CierraBaseDeDatos
End Sub
Private Sub Herramientas_Click(Index As Integer)
    '----- Valido que se haya abierto una sesión
    If NoUsuarioGLOBAL = 0 Then
       MensajeError "Para Entrar a esta Opción debe de abrir una Sesión de Trabajo"
       Exit Sub
    End If
    Select Case Index
           Case Is = 1
                '----- Calculadora de Windows
                Dim retVal
                If RutaCALCULADORA <> "NO ACTIVA" Then
                   retVal = Shell(RutaCALCULADORA, 1)
                Else
                   Mensaje "La Calculadora NO está Activa"
                End If
           Case Is = 2
                '----- Corte de Billete de Moneda Nacional
                MBHerramientasArqueoMonedaNacional.Show 1
           Case Is = 4
                '----- Cálculo de Pagos a Futuro
                MBHerramientasCalculoPagosFuturo.Show 1
           Case Is = 5
                '----- Abrir EXPORTADOS de BOLETAS
                retVal = Shell("Explorer " + RutaEXPORTADOS, 1)
    End Select
End Sub
Private Sub ImpresionTicket_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Con Impresión de Ticket
                ImpresionTicket(1).CHECKED = True
                ImpresionTicket(2).CHECKED = False
                '----- Leo Configuración Principal del Sistema
                L0 = "": L1 = "": L2 = "": L3 = "": L4 = "": L5 = "": L6 = "": L7 = "": L8 = "": L9 = "": L10 = "": L11 = "": L12 = "": L13 = ""
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT" For Input As #5
                Input #5, L0
                Input #5, L1
                Input #5, L2
                Input #5, L3
                Input #5, L4
                Input #5, L5
                Input #5, L6
                Input #5, L7
                Input #5, L13
                Input #5, L8
                Input #5, L9
                Input #5, L10
                Input #5, L11
                Input #5, L12
                Close #5
                '----- Guardo Configuración Principal del Sistema
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT" For Output As #5
                Write #5, L0
                Write #5, L1
                Write #5, L2
                Write #5, L3
                Write #5, L4
                Write #5, L5
                Write #5, "SI"
                Write #5, L7
                Write #5, L13
                Write #5, L8
                Write #5, L9
                Write #5, L10
                Write #5, L11
                Write #5, L12
                Close #5
                '----- Redefino Variable Global
                ConTICKET = "SI"
                
           Case Is = 2
                '----- Sin Impresión de Ticket
                ImpresionTicket(1).CHECKED = False
                ImpresionTicket(2).CHECKED = True
                '----- Leo Configuración Principal del Sistema
                L0 = "": L1 = "": L2 = "": L3 = "": L4 = "": L5 = "": L6 = "": L7 = "": L8 = "": L9 = "": L10 = "": L11 = "": L12 = "": L13 = ""
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT" For Input As #5
                Input #5, L0
                Input #5, L1
                Input #5, L2
                Input #5, L3
                Input #5, L4
                Input #5, L5
                Input #5, L6
                Input #5, L7
                Input #5, L13
                Input #5, L8
                Input #5, L9
                Input #5, L10
                Input #5, L11
                Input #5, L12
                Close #5
                '----- Guardo Configuración Principal del Sistema
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE.TXT" For Output As #5
                Write #5, L0
                Write #5, L1
                Write #5, L2
                Write #5, L3
                Write #5, L4
                Write #5, L5
                Write #5, "NO"
                Write #5, L7
                Write #5, L13
                Write #5, L8
                Write #5, L9
                Write #5, L10
                Write #5, L11
                Write #5, L12
                Close #5
                '----- Redefino Variable Global
                ConTICKET = "NO"
    End Select
    '----- Despliego si el Sistema tiene Ticket o No
    If ConTICKET = "SI" Then
       StatusBar1.Panels(6) = "Con TICKET"
    Else
       StatusBar1.Panels(6) = "Sin TICKET"
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    '----- Valido que se haya abierto una sesión
    If NoUsuarioGLOBAL = 0 And (Index >= 0 And Index <= 7) Then
       MensajeError "Para Entrar a esta Opción debe de abrir una Sesión de Trabajo"
       Exit Sub
    End If
    Boton_Click Index
End Sub
Private Sub Sesiones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Abrir Sesión de Trabajo
                If NoUsuarioGLOBAL <> 0 Then
                   Mensaje "Ya existe una Sesión de Trabajo previamente abierta, favor de cerrarla para cambiar de Usuario"
                Else
                   '----- Capturo Usuario
                   SWAcceso = "PRINCIPAL"
                   MBCapturaUsuario.Show 1
                   '----- Habilito Menú
                   HabilitaMenuPrincipal
                   '----- Despliego Nombre de Usuario
                   If Vacio(CambioCajaGLOBAL) = "N" Then
                      StatusBar1.Panels(3) = NombreUsuarioGLOBAL + " - " + IIf(CambioCajaGLOBAL = "SI", "Sin CAJA", "Con CAJA")
                   End If
                   StatusBar1.Panels(4) = "PERFIL: " & PerfilGLOBAL
                   '----- Valido Soporte Administrativo
                   If Format(PerfilGLOBAL, ">") = "ADMINISTRADOR" Or UsuarioGLOBAL = "ADMINISTRADOR" Then
                      Configuracion(6).Enabled = True
                      Configuracion(8).Enabled = True
                      SoporteAdministrativo(1).Enabled = True
                      SoporteAdministrativo(2).Enabled = True
                      SoporteAdministrativo(3).Enabled = True
                      SoporteAdministrativo(4).Enabled = True
                   Else
                      Configuracion(6).Enabled = False
                      Configuracion(8).Enabled = False
                      SoporteAdministrativo(1).Enabled = False
                      SoporteAdministrativo(2).Enabled = False
                      SoporteAdministrativo(3).Enabled = False
                      SoporteAdministrativo(4).Enabled = False
                   End If
                End If
                
           Case Is = 2
                '----- Cerrar Sesión de Trabajo
                If NoUsuarioGLOBAL <> 0 Then
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                   NoUsuarioGLOBAL = 0
                   NombreUsuarioGLOBAL = ""
                   UsuarioGLOBAL = ""
                   PerfilGLOBAL = ""
                   CambioCajaGLOBAL = ""
                   StatusBar1.Panels(3) = ""
                   StatusBar1.Panels(4) = ""
                   '----- Quito Botones
                   For I = 1 To 14: Boton(I).Enabled = False: Next I
                   Opciones(1).Enabled = False
                   Opciones(2).Enabled = False
                   Opciones(3).Enabled = False
                   Opciones(4).Enabled = False
                   Opciones(5).Enabled = False
                   Opciones(6).Enabled = False
                   Opciones(7).Enabled = False
                   Opciones(8).Enabled = False
                   Opciones(9).Enabled = False
                   Opciones(10).Enabled = False
                   Opciones(11).Enabled = False
                   Opciones(12).Enabled = False
                   Opciones(13).Enabled = False
                   Opciones(14).Enabled = False
                   Configuracion(6).Enabled = False
                   Configuracion(8).Enabled = False
                   SoporteAdministrativo(1).Enabled = False
                   SoporteAdministrativo(2).Enabled = False
                   SoporteAdministrativo(3).Enabled = False
                   SoporteAdministrativo(4).Enabled = False
                   Mensaje "Sesión Cerrada con Exito"
                End If
                
           Case Is = 4
                '----- Salir del Sistema
                Unload Me
                Exit Sub
                
           Case Is = 5
                '----- Registro del Sistema
                MBRegistroSistema.Show 1
                '----- Valido Registro
                VerificaRegistroSistema NoSucursalGLOBAL
                Exit Sub
    End Select
End Sub
Private Sub SoporteAdministrativo_Click(Index As Integer)
    '----- Soporte Administrativo
    Select Case Index
           Case Is = 1
                '----- Regreso de Cierre Diario
                MBSoporteAdministrativoRegresoCierreDiario.Show 1
           Case Is = 2
                '----- Reconstruir Saldos de Cartera
                MBSoporteAdministrativoReconstruirCartera.Show 1
           Case Is = 3
                '----- Reconstruir Saldos de Moneda Nacional
                MBSoporteAdministrativoReconstruirMonedaNacional.Show 1
           Case Is = 4
                '----- Reconstruir Saldos de Dólares
                MBSoporteAdministrativoReconstruirDoalres.Show 1
    End Select
End Sub
Private Sub StatusBar1_PanelDblClick(ByVal Panel As MSComctlLib.Panel)
    If Panel.Index = 2 Then
       Mensaje "Fecha de Vencimiento de Licencia de Software: " & Format(FechaVencimientoSISTEMA, "dd-mmm-yyyy")
    End If
    If Panel.Index = 7 Then
       Mensaje "Base de Datos: " & Salto & Salto & StatusBar1.Panels(7).ToolTipText
    End If
End Sub
Private Sub Ticket_Click(Index As Integer)
    '----- Marco Impresora
    Ticket(Index).CHECKED = True
    ImpresoraTicketGLOBAL = Ticket.Item(Index).Caption
    NumeroImpresora = Index
    '----- Desmarco Impresora
    For I = 1 To 15
        If I <> Index Then Ticket(I).CHECKED = False
    Next I
    '----- Grabo Parámetro
    If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT") <> "" Then
       Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT"
    End If
    Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT" For Output As #5
    Write #5, ImpresoraTicketGLOBAL
    Write #5, NumeroImpresora
    Close #5
    AsignoImpresora ImpresoraTicketGLOBAL
End Sub
Private Sub Timer1_Timer()
    '----- Despliego Hora
    StatusBar1.Panels(9).Text = Format(DeterminaHoraServidor(), "hh:mm:ss")
End Sub
Private Sub Timer4_Timer()
    If SWFechaCambio = True Then
       '----- Restablezco la Fecha del Sistema
       FechaSISTEMA = Format(DeterminaFechaServidor(), "dd/mm/yyyy")
       'FechaSISTEMA = "25/05/2011"
       FechaSISTEMACierre = Format(CDate(FechaSISTEMA) - 1, "dd/mm/yyyy")
       'FechaSISTEMACierre = "15/04/2011"
       '----- Despliego Fecha Actual
       StatusBar1.Panels(8).Text = Format(FechaSISTEMA, "dd-mmm-yyyy")
       '----- Cargo Días de Meses
       DiasMeses(1) = 31
       DiasMeses(2) = IIf(Val(Mid(FechaSISTEMA, 7, 4)) Mod 4 = 0, 29, 28)
       DiasMeses(3) = 31
       DiasMeses(4) = 30
       DiasMeses(5) = 31
       DiasMeses(6) = 30
       DiasMeses(7) = 31
       DiasMeses(8) = 31
       DiasMeses(9) = 30
       DiasMeses(10) = 31
       DiasMeses(11) = 30
       DiasMeses(12) = 31
    End If
End Sub
Private Sub Venta_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Módulo de Venta de CAJA
                Venta(1).CHECKED = True
                Venta(2).CHECKED = False
                '----- Grabo Parámetro de Módulo de Joyería
                If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT") <> "" Then
                   Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT"
                End If
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT" For Output As #5
                TipoVentaGLOBAL = "CAJA"
                Write #5, TipoVentaGLOBAL
                Close #5
                
           Case Is = 2
                '----- Módulo de Venta de MOSTRADOR
                Venta(1).CHECKED = False
                Venta(2).CHECKED = True
                '----- Grabo Parámetro de Módulo de Joyería
                If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT") <> "" Then
                   Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT"
                End If
                Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT" For Output As #5
                TipoVentaGLOBAL = "MOSTRADOR"
                Write #5, TipoVentaGLOBAL
                Close #5
    End Select
End Sub
Function ValidaIntegridadRutas()
    On Error GoTo ErrorValida
    '---- Verifico que exista la Bases de Datos del Buffer
    If Dir(RutaBUFFER) = "" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    '----- Verifico Ruta de Ejecutables
    If Vacio(RutaEJECUTABLES) = "S" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    If ValidoRuta(RutaEJECUTABLES) = "N" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    '----- Verifico Ruta de Reportes
    If Vacio(RutaREPORTES) = "S" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    If ValidoRuta(RutaREPORTES) = "N" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    '----- Verifico Ruta de Datos Exportados
    If Vacio(RutaEXPORTADOS) = "S" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    If ValidoRuta(RutaEXPORTADOS) = "N" Then
       ValidaIntegridadRutas = "N"
       Exit Function
    End If
    ValidaIntegridadRutas = "S"
    Exit Function
ErrorValida:
    ValidaIntegridadRutas = "N"
    If Err = 52 Then
       DisplayIt
       Resume
       Unload Me
    End If
End Function
Private Sub DespliegaFondo()
    '----- Defino Variables
    Screen.MousePointer = 11
    TipoPantalla = 0: Graduado = 0: GradColor1 = 0: GradColor2 = 0: Logotipo = "": Imagen = ""
    '----- Verifico si existe Archivo de Configuración de Pantalla
    If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-LOGO.TXT") = "" Then
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-LOGO.TXT" For Output As #5
       Write #5, 1, 0, 128, 64, "N", "C:\CONFIGURACION SICAE\LogoSICAE.jpg"
       Close #5
    End If
    '----- Leo Parametros de Pantalla y Colores
    Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-LOGO.TXT" For Input As #5
    Input #5, TipoPantalla, Graduado, GradColor1, GradColor2, Logotipo, Imagen
    Close #5
    Select Case TipoPantalla
           Case Is = 1
                If Dir(Imagen) <> "" Then
                   If Len(Trim(Imagen)) <> 0 Then
                      Picture1.Picture = LoadPicture(Imagen)
                      TileWallpaper Dest:=Me, Src:=Picture1
                   End If
                Else
                   MensajeError "NO se encontró la Imagen BMP determinada en el archivo de Configuración"
                End If
                
           Case Is = 2
                GradateBackGround DestObj:=Me, BackColor:=GradColor1, ForeColor:=GradColor2, GradStyle:=Graduado, X:=Me.ScaleWidth * 0.25, Y:=Me.ScaleHeight * 0.25
    End Select
    '----- Defino Tamaño del Status Bar
    StatusBar1.Panels(3).width = Me.width - StatusBar1.Panels(1).width - StatusBar1.Panels(2).width - StatusBar1.Panels(4).width - StatusBar1.Panels(5).width - StatusBar1.Panels(6).width - StatusBar1.Panels(7).width - StatusBar1.Panels(8).width - StatusBar1.Panels(9).width - 100
    FrameBotones.width = Me.width - 50
    StatusBar1.Visible = True
    DoEvents
    Screen.MousePointer = 0
End Sub
Private Sub CierraBaseDeDatos()
    On Error GoTo Fuera
    Screen.MousePointer = 11
    '----- Despliego Mensaje
    Cerrar.Left = (Me.width - Cerrar.width) / 2
    Cerrar.Top = (Me.height - Cerrar.height) / 2
    Cerrar.Visible = True
    DoEvents
    '----- Limpio Buffer
    SBUFFER.Execute ("DELETE FROM AbonitosBUFFER")
    SBUFFER.Execute ("DELETE FROM AjusteVentasBUFFER")
    SBUFFER.Execute ("DELETE FROM CargaElectronicosBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoCategoriasJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoCategoriasPrestamoBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoClasificacionesBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoClasificacionesJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoClientesBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoCotizacionJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoCotizacionOroBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoDiasFestivosBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoEmpresasBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoProductosBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoProveedoresBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoSubClasificacionesBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoSucursalesBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoSucursalesTablaBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoTiposAparatosBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoTiposGastosBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoTiposMonedasBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoUnidadesMedidaBUFFER")
    SBUFFER.Execute ("DELETE FROM CatalogoVendedoresBUFFER")
    SBUFFER.Execute ("DELETE FROM ClienteBUFFER")
    SBUFFER.Execute ("DELETE FROM CompraMonedasBUFFER")
    SBUFFER.Execute ("DELETE FROM ConsumoConsolidadoBUFFER")
    SBUFFER.Execute ("DELETE FROM ConsumoDetalleBUFFER")
    SBUFFER.Execute ("DELETE FROM CorteDolaresBilleteBUFFER")
    SBUFFER.Execute ("DELETE FROM CorteDolaresBilleteTotalesBUFFER")
    SBUFFER.Execute ("DELETE FROM DetallesElectronicosBUFFER")
    SBUFFER.Execute ("DELETE FROM DetallesJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM DetalleTransmisionBUFFER")
    SBUFFER.Execute ("DELETE FROM DolaresBUFFER")
    SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
    SBUFFER.Execute ("DELETE FROM EnajenacionSeparadoBUFFER")
    SBUFFER.Execute ("DELETE FROM EntradasInventarioBUFFER")
    SBUFFER.Execute ("DELETE FROM EntradasSalidasInventarioBUFFER")
    SBUFFER.Execute ("DELETE FROM FacturaBUFFER")
    SBUFFER.Execute ("DELETE FROM ImprimeBoletaBUFFER")
    SBUFFER.Execute ("DELETE FROM InventarioRealJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM InventarioRealVSFisicoBUFFER")
    SBUFFER.Execute ("DELETE FROM LiquidacionesBUFFER")
    SBUFFER.Execute ("DELETE FROM ModificacionSalidasBUFFER")
    SBUFFER.Execute ("DELETE FROM MovimientosBUFFER")
    SBUFFER.Execute ("DELETE FROM OpcionesBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosElectronicosBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosElectronicosHistorialBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosEnajenacionBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosJoyeriaBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosJoyeriaHistorialBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosMultiplesBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosPendientesBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosPendientesPrevioBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
    SBUFFER.Execute ("DELETE FROM PromocionCambiateBUFFER")
    SBUFFER.Execute ("DELETE FROM PuntoReordenBUFFER")
    SBUFFER.Execute ("DELETE FROM RecuperacionBoletasBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteBoletasVencidasBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteCalculoUtilidadBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteCarteraBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteCarteraClienteBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteCorteDiarioBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteCorteDiarioServiciosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteDepositosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteEnajenacionesUsuarioBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteEntradasSalidasPagosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteEstatusBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteGastosPendientesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteHistoriaClienteBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteInventarioBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteInventarioPasoBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosCajaBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosClienteBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteMovimientosServiciosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReportePagosCanceladosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReportePrestamosMayoresBUFFER")
    SBUFFER.Execute ("DELETE FROM ReportePromocionCambiateDesglosadaBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteProrrogasBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteReportadasBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteResumenMovimientosMesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteSaldosMonedaNacionalBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteServiciosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteTasaPreferencialBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteVencimientoBoletaBUFFER")
    SBUFFER.Execute ("DELETE FROM RevaluacionPreciosBUFFER")
    SBUFFER.Execute ("DELETE FROM SaldosBoletasBUFFER")
    SBUFFER.Execute ("DELETE FROM SalidasInventarioBUFFER")
    SBUFFER.Execute ("DELETE FROM SalidasMonedasBUFFER")
    SBUFFER.Execute ("DELETE FROM SeparadoBUFFER")
    SBUFFER.Execute ("DELETE FROM ValuacionInventarioBUFFER")
    SBUFFER.Execute ("DELETE FROM VentasCategoriaClasificacionBUFFER")
    SBUFFER.Execute ("DELETE FROM VentasClasificacionSubClasificacionBUFFER")
    SBUFFER.Execute ("DELETE FROM VentasVendedorAcumuladasBUFFER")
    SBUFFER.Execute ("DELETE FROM VentasVendedorBUFFER")
    SBUFFER.Execute ("DELETE FROM VerificacionTransmisionBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteSeparadosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReportePrestamosVigentesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteBonificacionesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteAbonitosBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteCapitalTrabajoBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteGastosRealizadosBUFFER")
    SBUFFER.Execute ("DELETE FROM ChequesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteChequesBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteDescripcionBUFFER")
    SBUFFER.Execute ("DELETE FROM AdjudicacionesExtemporaneasBUFFER")
    SBUFFER.Execute ("DELETE FROM ReporteAcumuladoClientesBUFFER")
    '----- Cierro Base de Datos
    SBUFFER.Close
    DoEvents
    '----- Compacto las bases de datos reparadas
    DBEngine.CompactDatabase RutaBUFFER, RutaBUFFERTemp
    '----- Elimino los respaldos temporales
    Kill RutaBUFFER
    '----- Renombro bases de datos compactadas
    Name RutaBUFFERTemp As RutaBUFFER
    Screen.MousePointer = 0
    Exit Sub
Fuera:
    'Mensaje "ERROR: " & Err.Number & Salto & Err.Description
    Exit Sub
End Sub
Function HabilitaMenuPrincipal()
    On Error GoTo ErrorMenu
    '----- Habilito Menú Principal en base al Password de Entrada
    Screen.MousePointer = 11
    ArbolBoletas.Nodes.Clear
    ArbolBoletas.LineStyle = tvwRootLines
    Set NodX = ArbolBoletas.Nodes.Add(, , "Raiz1", "M O D U L O    D E    B O L E T A S", 48)
    NodX.Expanded = True
    ArbolElectronicos.Nodes.Clear
    ArbolElectronicos.LineStyle = tvwRootLines
    Set NodX = ArbolElectronicos.Nodes.Add(, , "Raiz2", "M O D U L O    D E    E L E C T R O N I C O S", 43)
    NodX.Expanded = True
    ArbolJoyeria.Nodes.Clear
    ArbolJoyeria.LineStyle = tvwRootLines
    Set NodX = ArbolJoyeria.Nodes.Add(, , "Raiz3", "M O D U L O    D E    J O Y E R I A", 46)
    NodX.Expanded = True
    ArbolServicios.Nodes.Clear
    ArbolServicios.LineStyle = tvwRootLines
    Set NodX = ArbolServicios.Nodes.Add(, , "Raiz4", "M O D U L O    D E    S E R V I C I O S", 6)
    NodX.Expanded = True
    ArbolOroPlata.Nodes.Clear
    ArbolOroPlata.LineStyle = tvwRootLines
    Set NodX = ArbolOroPlata.Nodes.Add(, , "Raiz5", "M O D U L O    D E    O R O    Y    P L A T A", 47)
    NodX.Expanded = True
    '----- Obtengo las Opciones Autorizadas para el Usuario
    Sql = "SELECT * FROM SICAECatalogoUsuariosDetalle WHERE NoUsuario = " & NoUsuarioGLOBAL & " AND " & _
                                                           "Sistema = 1 " & _
                                                     "ORDER BY Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             Select Case D0!SOpcion
                    Case Is = 1
                         '----- PRESTAMOS TRADICIONAL
                         If D0!Marca = "S" Then
                            Opciones(1).Enabled = True
                            Boton(1).Enabled = True
                         Else
                            Opciones(1).Enabled = False
                            Boton(1).Enabled = False
                         End If
                    
                    Case Is = 2
                         '----- PRESTAMOS DE PAGOS
                         If D0!Marca = "S" Then
                            Opciones(2).Enabled = True
                            Boton(2).Enabled = True
                         Else
                            Opciones(2).Enabled = False
                            Boton(2).Enabled = False
                         End If
                         
                    Case Is = 3
                         '----- MOVIMIENTOS TRADICIONAL
                         If D0!Marca = "S" Then
                            Opciones(3).Enabled = True
                            Boton(3).Enabled = True
                         Else
                            Opciones(3).Enabled = False
                            Boton(3).Enabled = False
                         End If

                    Case Is = 4
                         '----- MOVIMIENTOS DE PAGOS
                         If D0!Marca = "S" Then
                            Opciones(4).Enabled = True
                            Boton(4).Enabled = True
                         Else
                            Opciones(4).Enabled = False
                            Boton(4).Enabled = False
                         End If

                    Case Is = 5
                         '----- DOLARES
                         If D0!Marca = "S" Then
                            Opciones(5).Enabled = True
                            Boton(5).Enabled = True
                         Else
                            Opciones(5).Enabled = False
                            Boton(5).Enabled = False
                         End If
                    
                    Case Is = 6
                         '----- VENTA DE JOYERIA
                         If D0!Marca = "S" Then
                            Opciones(6).Enabled = True
                            Boton(6).Enabled = True
                         Else
                            Opciones(6).Enabled = False
                            Boton(6).Enabled = False
                         End If
 
                    Case Is = 7
                         '----- VENTA DE ELECTRONICOS
                         If D0!Marca = "S" Then
                            Opciones(7).Enabled = True
                            Boton(7).Enabled = True
                         Else
                            Opciones(7).Enabled = False
                            Boton(7).Enabled = False
                         End If
                     
                    Case Is = 8
                         '----- MODULO DE BOLETAS
                         Opciones(8).Enabled = True
                         Boton(8).Enabled = True
                         Select Case D0!SSOpcion
                                '----- UTILERIAS
                                Case Is = 1
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolBoletas.Nodes.Add("Raiz1", tvwChild, "Nodo01", "Utilerías", 21, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- FOLIOS
                                               Case Is = 1
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0101", "Folios", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0101", tvwChild, "Nodo010101", "Copiar un Nuevo Folio", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0101", tvwChild, "Nodo010102", "Incrementar Nuevo Folio", 23, 20)
                                                                   End If
                                                       
                                                       End Select
                                                    End If
                                               
                                               '----- PLAZOS
                                               Case Is = 2
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0102", "Plazos", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0102", tvwChild, "Nodo010201", "Captura", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0102", tvwChild, "Nodo010202", "Cancelación", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0102", tvwChild, "Nodo010203", "Verificar Plazos", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0102", tvwChild, "Nodo010204", "Cambio de Usuarios", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0102", tvwChild, "Nodo010205", "Reimpresión de Plazos", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- ADJUDICACION
                                               Case Is = 3
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0103", "Adjudicación", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010301", "Manual", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010302", "Automática", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010303", "Habilitación", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010304", "Recuperación de Adjudicadas", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010305", "Cancelación de Recuperación", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010306", "Habilitación de Separado", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010307", "Extemporáneas", 23, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010308", "Cancelación de Extemporáneas", 23, 20)
                                                                   End If
                                                              Case Is = 9
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010309", "Proveedores de Adjudicaciones", 23, 20)
                                                                   End If
                                                              Case Is = 10
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0103", tvwChild, "Nodo010310", "Recuperación de Extemporáneas", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                                                              
                                               '----- FLUJO DE CAJA
                                               Case Is = 4
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0104", "Flujo de Caja", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010401", "Moneda Nacional", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010402", "Dólares", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010403", "Entradas a Caja", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010404", "Salidas de Caja", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010405", "Catálogo de Conceptos de Flujo de Caja", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010406", "Gastos Generales", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010407", "Cancelación de Gastos por Comprobar", 23, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010408", "Entrada a Inventario de Billete/Moneda", 23, 20)
                                                                   End If
                                                              Case Is = 9
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010409", "Salida a Inventario de Billete/Moneda", 23, 20)
                                                                   End If
                                                              Case Is = 10
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0104", tvwChild, "Nodo010410", "Pagos Múltiples", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- CORRECCIONES
                                               Case Is = 5
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0105", "Correcciones", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010501", "Usuarios de Boletas", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010502", "Usuarios de Dólares", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010503", "Usuarios de Reportes de Extravío", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010504", "Boletas", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010505", "Usuarios de Notas de Crédito", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010506", "Usuarios de Cambio de Plan de Pagos", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0105", tvwChild, "Nodo010507", "Pago Fácil Express", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- CANCELACIONES
                                               Case Is = 6
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0106", "Cancelaciones", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010601", "Movimientos", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010602", "Boletas", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010603", "Reportes de Extravio", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010604", "Flujo de Moneda Nacional", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010605", "Flujo de Dólares", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010606", "Flujo de Entradas a Caja", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010607", "Flujo de Salidas de Caja", 23, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010608", "Dólares", 23, 20)
                                                                   End If
                                                              Case Is = 9
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010609", "Movimientos Especiales TRADICIONAL", 23, 20)
                                                                   End If
                                                              Case Is = 10
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010610", "Movimientos Especiales PAGOS", 23, 20)
                                                                   End If
                                                              Case Is = 11
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010611", "Cancelaciones de Boletas Recuperadas", 23, 20)
                                                                   End If
                                                              Case Is = 12
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010612", "Flujo de Gastos Generales", 23, 20)
                                                                   End If
                                                              Case Is = 13
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010613", "Notas de Crédito", 23, 20)
                                                                   End If
                                                              Case Is = 14
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010614", "Abonitos Aplicados", 23, 20)
                                                                   End If
                                                              Case Is = 15
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0106", tvwChild, "Nodo010615", "Abonitos NO Aplicados", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- REIMPRESION DE TICKETS
                                               Case Is = 7
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0107", "Reimpresión de Tickets", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010701", "Movimientos Tradicional", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010702", "Dólares", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010703", "Reportes de Extravio", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010704", "Flujo de Moneda Nacional", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010705", "Flujo de Dólares", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010706", "Flujo de Entradas a Caja", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010707", "Flujo de Salidas de Caja", 23, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010708", "Identificación de Aparatos", 23, 20)
                                                                   End If
                                                              Case Is = 9
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010709", "Movimientos Pagos", 23, 20)
                                                                   End If
                                                              Case Is = 10
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010710", "Notas de Crédito", 23, 20)
                                                                   End If
                                                              Case Is = 11
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010711", "Vencimientos de Boletas de Pagos", 23, 20)
                                                                   End If
                                                              Case Is = 12
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010712", "Flujo de Gastos Generales", 23, 20)
                                                                   End If
                                                              Case Is = 13
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010713", "Compra de Oro, Plata y Aparatos", 23, 20)
                                                                   End If
                                                              Case Is = 14
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010714", "Préstamo Tradicional", 23, 20)
                                                                   End If
                                                              Case Is = 15
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010715", "Abonitos", 23, 20)
                                                                   End If
                                                              Case Is = 16
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010716", "Extemporáneas Recuperadas", 23, 20)
                                                                   End If
                                                              Case Is = 17
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0107", tvwChild, "Nodo010717", "Adjudicadas Recuperadas", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- PROCESOS
                                               Case Is = 8
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0108", "Procesos", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010801", "Reportes de Extravío", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010802", "Historial del Cliente", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010803", "Perfiles de Usuario", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010804", "Bloqueo de Boletas", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010805", "Saldos", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010806", "Notas de Crédito", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010807", "Cierre Diario", 23, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0108", tvwChild, "Nodo010808", "Clientes Boletinados", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                                    
                                               '----- CHEQUES DE LA FEDERACION
                                               Case Is = 9
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo01", tvwChild, "Nodo0109", "Cheques de la Federación", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0109", tvwChild, "Nodo010901", "Captura", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0109", tvwChild, "Nodo010902", "Listado de Cheques", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0109", tvwChild, "Nodo010903", "Cancelación", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0109", tvwChild, "Nodo010904", "Reimpresión de Tickets", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        End Select
                                     End If
                                        
                                '----- REPORTES
                                Case Is = 2
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolBoletas.Nodes.Add("Raiz1", tvwChild, "Nodo02", "Reportes", 28, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- REPORTES DIARIOS
                                               Case Is = 1
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo02", tvwChild, "Nodo0201", "Reportes Diarios", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020101", "Movimientos", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020102", "Flujo de Caja", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020103", "Cartera", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020104", "Plazos", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020105", "Reportes de Extravío", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020106", "Cartera Acumulada", 24, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020107", "Cartera por Categoría", 24, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020108", "Gastos Generales Pendientes de Pago", 24, 20)
                                                                   End If
                                                              Case Is = 9
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020109", "Resumen de Movimientos por Caja", 24, 20)
                                                                   End If
                                                              Case Is = 10
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020110", "Relación de Pagos para Depósito", 24, 20)
                                                                   End If
                                                              Case Is = 11
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020111", "Relación de Refrendos para Depósito", 24, 20)
                                                                   End If
                                                              Case Is = 12
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020112", "Relación de Boletas Diarias", 24, 20)
                                                                   End If
                                                              Case Is = 13
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020113", "Inventario de Cartera por Boletas", 24, 20)
                                                                   End If
                                                              Case Is = 14
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020114", "Saldos de Boletas", 24, 20)
                                                                   End If
                                                              Case Is = 15
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020115", "Entradas de Préstamos por Pagar", 24, 20)
                                                                   End If
                                                              Case Is = 16
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020116", "Movimientos en EXCEL", 24, 20)
                                                                   End If
                                                              Case Is = 17
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020117", "Préstamos Vigentes por Usuario", 24, 20)
                                                                   End If
                                                              Case Is = 18
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020118", "Relación de Bonificaciones", 24, 20)
                                                                   End If
                                                              Case Is = 19
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020119", "Relación de Abonitos NO Aplicados", 24, 20)
                                                                   End If
                                                              Case Is = 20
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020120", "Gastos Realizados", 24, 20)
                                                                   End If
                                                              Case Is = 21
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020121", "Acumulado de Clientes", 24, 20)
                                                                   End If
                                                              Case Is = 22
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020122", "Préstamos Nuevos por Tipo de Préstamo", 24, 20)
                                                                   End If
                                                              Case Is = 23
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0201", tvwChild, "Nodo020123", "Boletas Extemporáneas por Tipo de Préstamo", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                     
                                               '----- REPORTES DE ADJUDICACION
                                               Case Is = 2
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo02", tvwChild, "Nodo0202", "Reportes de Adjudicación", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0202", tvwChild, "Nodo020201", "Adjudicaciones", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0202", tvwChild, "Nodo020202", "Boletas Vencidas", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0202", tvwChild, "Nodo020203", "Extemporáneas", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0202", tvwChild, "Nodo020204", "Facturas de Adjudicaciones", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0202", tvwChild, "Nodo020205", "Extemporáneas Recuperadas", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0202", tvwChild, "Nodo020206", "Adjudicaciones y Extemporáneas con Precio de Venta", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                
                                               '----- REPORTES DE AUDITORIA
                                               Case Is = 3
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo02", tvwChild, "Nodo0203", "Reporte de Auditoría", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020301", "Inventario Desglosado", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020302", "Historial del Cliente", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020303", "Préstamos Mayores", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020304", "Boletas Vigentes con Cotización", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020305", "Liquidaciones", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020306", "Tasa Preferencial", 24, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020307", "Listado de Préstamos para Auditoría", 24, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0203", tvwChild, "Nodo020308", "Boletas Adjudicadas y Extemporáneas con Historial", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                
                                               '----- REPORTES OPERATIVOS
                                               Case Is = 4
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolBoletas.Nodes.Add("Nodo02", tvwChild, "Nodo0204", "Reportes Operativos", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020401", "Inventario de Boletas", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020402", "Vencimiento de Boletas", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020403", "Capital Refrendado", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020404", "Cálculo de Utilidad Cambiaria", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020405", "Promociones por Boleta", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020406", "Promociones por Usuario", 24, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020407", "Cotización Oro", 24, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolBoletas.Nodes.Add("Nodo0204", tvwChild, "Nodo020408", "Cotización Plata", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        End Select
                                     End If
                                
                                '----- CATALOGOS
                                Case Is = 3
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolBoletas.Nodes.Add("Raiz1", tvwChild, "Nodo03", "Catálogos", 7, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- OPCIONES DE CATALOGOS
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0301", "Usuarios", 29, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0302", "Días Festivos", 30, 20)
                                                    End If
                                               Case Is = 3
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0303", "Clientes", 31, 20)
                                                    End If
                                               Case Is = 4
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0304", "Configuración de Parámetros", 32, 20)
                                                    End If
                                               Case Is = 5
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0305", "Cotización de Oro", 33, 20)
                                                    End If
                                               Case Is = 6
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0306", "Clasificación de Aparatos", 34, 20)
                                                    End If
                                               Case Is = 7
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0307", "Cotización de Dólares", 35, 20)
                                                    End If
                                               Case Is = 8
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0308", "Sucursales", 36, 20)
                                                    End If
                                               Case Is = 9
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0309", "Socios", 37, 20)
                                                    End If
                                               Case Is = 10
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0310", "Promociones", 38, 20)
                                                    End If
                                               Case Is = 11
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0311", "Cotización de Plata", 39, 20)
                                                    End If
                                               Case Is = 12
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolBoletas.Nodes.Add("Nodo03", tvwChild, "Nodo0312", "Cajas", 40, 20)
                                                    End If
                                        End Select
                                     End If
                         End Select
                         
                    Case Is = 9
                         '----- MODULO DE JOYERIA
                         Opciones(9).Enabled = True
                         Boton(9).Enabled = True
                         Select Case D0!SSOpcion
                                '----- UTILERIAS
                                Case Is = 1
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolJoyeria.Nodes.Add("Raiz3", tvwChild, "Nodo01", "Utilerías", 21, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0101", "Entradas", 23, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0102", "Salidas", 23, 20)
                                                    End If
                                               Case Is = 3
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0103", "Inventario Físico", 23, 20)
                                                    End If
                                               Case Is = 4
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0104", "Restauración de Inventario", 23, 20)
                                                    End If
                                               Case Is = 5
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0105", "Cancelación", 23, 20)
                                                    End If
                                               Case Is = 6
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0106", "Corrección de Usuarios", 23, 20)
                                                    End If
                                               Case Is = 7
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0107", "Reimpresión de Tickets", 23, 20)
                                                    End If
                                               Case Is = 8
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo01", tvwChild, "Nodo0108", "Historial", 23, 20)
                                                    End If
                                        End Select
                                     End If
                                
                                '----- REPORTES
                                Case Is = 2
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolJoyeria.Nodes.Add("Raiz3", tvwChild, "Nodo02", "Reportes", 28, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- REPORTES DE VENTAS DE JOYERIA
                                               Case Is = 1
                                                    If D0!SSSSOpcion = 0 Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo02", tvwChild, "Nodo0201", "Reportes de Ventas de Joyería", 24, 20)
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolJoyeria.Nodes.Add("Nodo0201", tvwChild, "Nodo020101", "Ventas por Categoría y Clasificación", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolJoyeria.Nodes.Add("Nodo0201", tvwChild, "Nodo020102", "Ventas por Vendedor", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolJoyeria.Nodes.Add("Nodo0201", tvwChild, "Nodo020103", "Inventario Real", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolJoyeria.Nodes.Add("Nodo0201", tvwChild, "Nodo020104", "Inventario Real contra Físico", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolJoyeria.Nodes.Add("Nodo0201", tvwChild, "Nodo020105", "Entradas a Inventario", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolJoyeria.Nodes.Add("Nodo0201", tvwChild, "Nodo020106", "Salidas de Inventario", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        End Select
                                     End If
                                                    
                                '----- CATALOGOS
                                Case Is = 3
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolJoyeria.Nodes.Add("Raiz3", tvwChild, "Nodo03", "Catálogos", 7, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- OPCIONES DE CATALOGOS
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo03", tvwChild, "Nodo0301", "Categorías de Ventas", 29, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo03", tvwChild, "Nodo0302", "Clasificaciones de Ventas", 30, 20)
                                                    End If
                                               Case Is = 3
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo03", tvwChild, "Nodo0303", "Cotización de Ventas", 31, 20)
                                                    End If
                                               Case Is = 4
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolJoyeria.Nodes.Add("Nodo03", tvwChild, "Nodo0304", "Vendedores", 32, 20)
                                                    End If
                                        End Select
                                     End If
                         End Select
              
                    Case Is = 10
                         '----- MODULO DE ELECTRONICOS
                         Opciones(10).Enabled = True
                         Boton(10).Enabled = True
                         Select Case D0!SSOpcion
                                '----- ENTRADAS A INVENTARIO
                                Case Is = 1
                                     If D0!Marca = "S" Then
                                        Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo01", "Entradas a Inventario", 25, 20)
                                     End If
                                '----- SALIDAS DE INVENTARIO
                                Case Is = 2
                                     If D0!Marca = "S" Then
                                        Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo02", "Salidas de Inventario", 25, 20)
                                     End If
                                '----- DEVOLUCIONES DE INVENTARIO
                                Case Is = 3
                                     If D0!Marca = "S" Then
                                        Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo03", "Devoluciones de Inventario", 25, 20)
                                     End If
                                '----- INVENTARIO FISICO
                                Case Is = 4
                                     If D0!Marca = "S" Then
                                        Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo04", "Inventario Físico", 25, 20)
                                     End If
                                '----- UTILERIAS
                                Case Is = 5
                                     If D0!SSSOpcion = 0 Then
                                        Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo05", "Utilerías", 21, 20)
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- INVENTARIO
                                               Case Is = 1
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolElectronicos.Nodes.Add("Nodo05", tvwChild, "Nodo0501", "Inventario", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0501", tvwChild, "Nodo050101", "Revaluación de Precios", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0501", tvwChild, "Nodo050102", "Restauración", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0501", tvwChild, "Nodo050103", "Cambios de Códigos de Producto", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0501", tvwChild, "Nodo050104", "Cancelación de Separados", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        
                                               '----- INTERFACES
                                               Case Is = 2
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolElectronicos.Nodes.Add("Nodo05", tvwChild, "Nodo0502", "Interfaces", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0502", tvwChild, "Nodo050201", "Exportación de Salidas a Inventario", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0502", tvwChild, "Nodo050202", "Importación de Entradas a Inventario", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If

                                               '----- VENTAS DE ELECTRONICOS
                                               Case Is = 3
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolElectronicos.Nodes.Add("Nodo05", tvwChild, "Nodo0503", "Ventas de Electrónicos", 23, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050301", "Cancelación de Ventas", 23, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050302", "Reimpresión de Tickets de Ventas", 23, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050303", "Corrección de Usuarios de Ventas", 23, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050304", "Activación de Notas de Mostrador", 23, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050305", "Depuración de Notas de Mostrador", 23, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050306", "Reimpresión de Notas de Mostrador", 23, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0503", tvwChild, "Nodo050307", "Historial de Ventas", 23, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        End Select
                                     End If
                                     
                                '----- REPORTES
                                Case Is = 6
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo06", "Reportes", 28, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- REPORTES DE CATALOGOS
                                               Case Is = 1
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolElectronicos.Nodes.Add("Nodo06", tvwChild, "Nodo0601", "Reportes de Catálogos", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0601", tvwChild, "Nodo060101", "Empresas", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0601", tvwChild, "Nodo060102", "Clasificaciones", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0601", tvwChild, "Nodo060103", "Sub Clasificaciones", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0601", tvwChild, "Nodo060104", "Proveedores", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0601", tvwChild, "Nodo060105", "Unidades de Medida", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0601", tvwChild, "Nodo060106", "Productos", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- REPORTES OPERATIVOS
                                               Case Is = 2
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolElectronicos.Nodes.Add("Nodo06", tvwChild, "Nodo0602", "Reportes Operativos", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060201", "Inventario de Mostrador", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060202", "Inventario Real .vs. Físico", 24, 20)
                                                                   End If
                                                              Case Is = 3
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060203", "Consumo Detallado", 24, 20)
                                                                   End If
                                                              Case Is = 4
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060204", "Consumo Consolidado", 24, 20)
                                                                   End If
                                                              Case Is = 5
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060205", "Listado de Pre-Inventario", 24, 20)
                                                                   End If
                                                              Case Is = 6
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060206", "Listado de Entradas a Inventario", 24, 20)
                                                                   End If
                                                              Case Is = 7
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060207", "Listado de Salidas de Inventario", 24, 20)
                                                                   End If
                                                              Case Is = 8
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060208", "Listado de Devoluciones de Inventario", 24, 20)
                                                                   End If
                                                              Case Is = 9
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060209", "Consumo por Producto", 24, 20)
                                                                   End If
                                                              Case Is = 10
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060210", "Revaluación de Inventario", 24, 20)
                                                                   End If
                                                              Case Is = 11
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0602", tvwChild, "Nodo060211", "Listado de Separados", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                               
                                               '----- REPORTES DE VENTAS DE ELECTRONICOS
                                               Case Is = 3
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolElectronicos.Nodes.Add("Nodo06", tvwChild, "Nodo0603", "Reportes de Ventas de Electrónicos", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0603", tvwChild, "Nodo060301", "Detalle de Ventas", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolElectronicos.Nodes.Add("Nodo0603", tvwChild, "Nodo060302", "Ventas por Vendedor", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        
                                        End Select
                                     End If
                                
                                '----- CATALOGOS
                                Case Is = 7
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolElectronicos.Nodes.Add("Raiz2", tvwChild, "Nodo07", "Catálogos", 7, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- OPCIONES DE CATALOGOS
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0701", "Clasificaciones", 29, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0702", "Sub Clasificaciones", 30, 20)
                                                    End If
                                               Case Is = 3
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0703", "Proveedores", 31, 20)
                                                    End If
                                               Case Is = 4
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0704", "Unidades de Medida", 32, 20)
                                                    End If
                                               Case Is = 5
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0705", "Productos", 33, 20)
                                                    End If
                                               Case Is = 6
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0706", "Empresas", 34, 20)
                                                    End If
                                               Case Is = 7
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0707", "Clientes", 35, 20)
                                                    End If
                                               Case Is = 8
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0708", "Usuarios", 36, 20)
                                                    End If
                                               Case Is = 9
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolElectronicos.Nodes.Add("Nodo07", tvwChild, "Nodo0709", "Vendedores", 37, 20)
                                                    End If
                                        End Select
                                     End If
                         End Select
                         
                    Case Is = 11
                         '----- MODULO DE SERVICIOS
                         Opciones(11).Enabled = True
                         Boton(11).Enabled = True
                         Select Case D0!SSOpcion
                                '----- CAPTURA DE SERVICIOS
                                Case Is = 1
                                     If D0!Marca = "S" Then
                                        Set NodX = ArbolServicios.Nodes.Add("Raiz4", tvwChild, "Nodo01", "Captura de Servicios", 25, 20)
                                     End If
                                
                                '----- UTILERIAS
                                Case Is = 2
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolServicios.Nodes.Add("Raiz4", tvwChild, "Nodo02", "Utilerías", 21, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolServicios.Nodes.Add("Nodo02", tvwChild, "Nodo0201", "Cancelación de Notas de Servicio", 23, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolServicios.Nodes.Add("Nodo02", tvwChild, "Nodo0202", "Reimpresión de Tickets", 23, 20)
                                                    End If
                                               Case Is = 3
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolServicios.Nodes.Add("Nodo02", tvwChild, "Nodo0203", "Corrección de Usuarios", 23, 20)
                                                    End If
                                        End Select
                                     End If
                                
                                '----- REPORTES
                                Case Is = 3
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolServicios.Nodes.Add("Raiz4", tvwChild, "Nodo03", "Reportes", 28, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- REPORTES DE SERVICIOS
                                               Case Is = 1
                                                    If D0!SSSSOpcion = 0 Then
                                                       If D0!Marca = "S" Then
                                                          Set NodX = ArbolServicios.Nodes.Add("Nodo03", tvwChild, "Nodo0301", "Reportes de Servicios", 24, 20)
                                                       End If
                                                    Else
                                                       Select Case D0!SSSSOpcion
                                                              Case Is = 1
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolServicios.Nodes.Add("Nodo0301", tvwChild, "Nodo030101", "Movimientos", 24, 20)
                                                                   End If
                                                              Case Is = 2
                                                                   If D0!Marca = "S" Then
                                                                      Set NodX = ArbolServicios.Nodes.Add("Nodo0301", tvwChild, "Nodo030102", "Cancelaciones", 24, 20)
                                                                   End If
                                                       End Select
                                                    End If
                                        End Select
                                     End If
                                                    
                                '----- CATALOGOS
                                Case Is = 4
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolServicios.Nodes.Add("Raiz4", tvwChild, "Nodo04", "Catálogos", 7, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- OPCIONES DE CATALOGOS
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolServicios.Nodes.Add("Nodo04", tvwChild, "Nodo0401", "Servicios", 29, 20)
                                                    End If
                                        End Select
                                     End If
                         End Select
                         
                    Case Is = 12
                         '----- MODULO DE ORO Y PLATA
                         Opciones(12).Enabled = True
                         Boton(12).Enabled = True
                         Select Case D0!SSOpcion
                                '----- COMPRA DE ORO Y PLATA
                                Case Is = 1
                                     If D0!Marca = "S" Then
                                        Set NodX = ArbolOroPlata.Nodes.Add("Raiz5", tvwChild, "Nodo01", "Compra de Oro y Plata", 25, 20)
                                     End If
                                
                                '----- UTILERIAS
                                Case Is = 2
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolOroPlata.Nodes.Add("Raiz5", tvwChild, "Nodo02", "Utilerías", 21, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo02", tvwChild, "Nodo0201", "Cancelación de Compra de Oro y Plata", 23, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo02", tvwChild, "Nodo0202", "Reimpresión de Tickets", 23, 20)
                                                    End If
                                               Case Is = 3
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo02", tvwChild, "Nodo0203", "Corrección de Usuarios", 23, 20)
                                                    End If
                                        End Select
                                     End If
                                 
                                '----- REPORTES
                                Case Is = 3
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolOroPlata.Nodes.Add("Raiz5", tvwChild, "Nodo03", "Reportes", 28, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo03", tvwChild, "Nodo0301", "Reporte de Oro y Plata Vigentes", 24, 20)
                                                    End If
                                               Case Is = 2
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo03", tvwChild, "Nodo0302", "Reporte de Salidas de Oro y Plata", 24, 20)
                                                    End If
                                        End Select
                                     End If
                                
                                '----- PROCESOS
                                Case Is = 4
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolOroPlata.Nodes.Add("Raiz5", tvwChild, "Nodo04", "Procesos", 4, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- OPCIONES DE PROCESOS
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo04", tvwChild, "Nodo0401", "Salidas de Oro y Plata", 26, 20)
                                                    End If
                                        End Select
                                     End If
                         
                                '----- CATALOGOS
                                Case Is = 5
                                     If D0!SSSOpcion = 0 Then
                                        If D0!Marca = "S" Then
                                           Set NodX = ArbolOroPlata.Nodes.Add("Raiz5", tvwChild, "Nodo05", "Catálogos", 7, 20)
                                        End If
                                     Else
                                        Select Case D0!SSSOpcion
                                               '----- OPCIONES DE CATALOGOS
                                               Case Is = 1
                                                    If D0!Marca = "S" Then
                                                       Set NodX = ArbolOroPlata.Nodes.Add("Nodo05", tvwChild, "Nodo0501", "Oro y Plata", 29, 20)
                                                    End If
                                        End Select
                                     End If
                         End Select
                    
                    Case Is = 13
                         '----- HISTORIAL DEL CLIENTE
                         If D0!Marca = "S" Then
                            Opciones(13).Enabled = True
                            Boton(13).Enabled = True
                         Else
                            Opciones(13).Enabled = False
                            Boton(13).Enabled = False
                         End If
             
                    Case Is = 14
                         '----- CIERRE DIARIO DIRECTO
                         If D0!Marca = "S" Then
                            Opciones(14).Enabled = True
                            Boton(14).Enabled = True
                         Else
                            Opciones(14).Enabled = False
                            Boton(14).Enabled = False
                         End If
             End Select
             '----- Siguiente Registro
             D0.MoveNext
       Wend
    End If
    Screen.MousePointer = 0
    Exit Function
ErrorMenu:
    Resume Next
End Function
Private Sub VerificaCatalogos()
    '----- Verifico si hay Opciones dadas de Alta
    VerificaOpcionesSistemas
    '----- Verifico si hay usuarios dados de alta
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoUsuariosGeneral"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto ADMINISTRADOR
       Sql = "INSERT INTO SICAECatalogoUsuariosGeneral(NoUsuario, Usuario, CPassword, NombreUsuario, Perfil, Actividad, CambioCaja, FechaAlta, FechaUM) " & _
             "VALUES(1, 'ADMINISTRADOR', '" & Trim(Encripta("NIMDA", "E")) & "', 'USUARIO ADMINISTRADOR', 8, 1, 0, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       '----- Inserto Detalle ADMINISTRADOR
       Set D3 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoOpcionesSistemas WHERE Sistema = 1"
       D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          While Not D3.EOF
                '----- Cargo Opciones de Tabla
                Sql = "INSERT INTO SICAECatalogoUsuariosDetalle(Sistema, NoUsuario, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Marca) " & _
                      "VALUES(1, 1, " & D3!Opcion & ", " & D3!SOpcion & ", " & D3!SSOpcion & ", " & D3!SSSOpcion & ", " & D3!SSSSOpcion & ", '" & D3!NombreOpcion & "', 'S')"
                SCONEXION.Execute (Sql)
                '----- Siguiente Registro
                D3.MoveNext
          Wend
       End If
       '----- Inserto CORPORATIVO
       Sql = "INSERT INTO SICAECatalogoUsuariosGeneral(NoUsuario, Usuario, CPassword, NombreUsuario, Perfil, Actividad, CambioCaja, FechaAlta, FechaUM) " & _
             "VALUES(2, 'CORPORATIVO', '" & Trim(Encripta("CORP*01", "E")) & "', 'USUARIO CORPORATIVO', 8, 1, 0, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       '----- Inserto Detalle CORPORATIVO
       Set D3 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAECatalogoOpcionesSistemas WHERE Sistema = 1"
       D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D3, "") = False Then
          While Not D3.EOF
                '----- Cargo Opciones de Tabla
                Sql = "INSERT INTO SICAECatalogoUsuariosDetalle(Sistema, NoUsuario, Opcion, SOpcion, SSOpcion, SSSOpcion, SSSSOpcion, NombreOpcion, Marca) " & _
                      "VALUES(1, 2, " & D3!Opcion & ", " & D3!SOpcion & ", " & D3!SSOpcion & ", " & D3!SSSOpcion & ", " & D3!SSSSOpcion & ", '" & D3!NombreOpcion & "', 'N')"
                SCONEXION.Execute (Sql)
                '----- Siguiente Registro
                D3.MoveNext
          Wend
       End If
    End If
    '----- Verifico si hay Categorías de Préstamo
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Categorías
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(1, 'ORO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(2, 'BRILLANTES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(3, 'RELOJES FINOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(4, 'AUTOS Y MOTOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(5, 'APARATOS ELECTRONICOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(6, 'VARIOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasPrestamo(NoCategoria, NombreCategoria, FechaAlta, FechaUM) " & _
             "VALUES(7, 'PLATA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Días Festivos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoDiasFestivos"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Días Festivos
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(1, 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(5, 2, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(21, 3, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(1, 5, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(16, 9, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(20, 11, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoDiasFestivos(Dia, Mes, FechaAlta, FechaUM) " & _
             "VALUES(25, 12, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Promociones
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoPromociones"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Promociones
       Sql = "INSERT INTO SICAECatalogoPromociones(NoPromocion, NombrePromocion, Dias, Porcentaje, NoUsuario, Actividad, FechaAlta, FechaUM, PorcentajeComision) " & _
             "VALUES(0, 'SIN PROMOCION', 0, 0, 1, 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0)"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Cajas
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoCajas"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Cajas
       Sql = "INSERT INTO SICAECatalogoCajas(NoCaja, NombreCaja, FechaAlta, FechaUM) " & _
             "VALUES(1, 'CAJA 1', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCajas(NoCaja, NombreCaja, FechaAlta, FechaUM) " & _
             "VALUES(2, 'CAJA 2', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Categorías de Joyería
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoCategoriasJoyeria"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Categorías de Joyería
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(1, '08K', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(2, '10K', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(3, '14K', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(4, '18K', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(5, '21K', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(6, 'ORO FINO', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(7, 'MEDALLA', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(8, 'MONEDA ORO 2 PESOS', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(9, 'MONEDA ORO 2.5 PESOS', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(10, 'MONEDA ORO 5 PESOS', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(11, 'MONEDA ORO 10 PESOS', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(12, 'MONEDA ORO 20 PESOS', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(13, 'MONEDA ORO 50 PESOS', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(14, 'LEY 500', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(15, 'LEY 720', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(16, 'LEY 900', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(17, 'LEY 925', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(18, 'LEY 999', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoCategoriasJoyeria(NoCategoriaJoyeria, NombreCategoriaJoyeria, AfectaInventario, FechaAlta, FechaUM) " & _
             "VALUES(19, 'JOYERIA 925', 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Tipos de Aparatos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoTiposAparatos"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Tipos de aparatos
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(1, 'CAMARAS DIGITALES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(2, 'CELULARES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(3, 'REPRODUCTORES MUSICALES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(4, 'LAPTOPS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(5, 'TV LCD', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(6, 'TV PLASMA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(7, 'VIDEO JUEGOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(8, 'MODULARES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(9, 'DVD', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(10, 'VIDEOCAMARAS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(11, 'HORNOS DE MICROONDAS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(12, 'HERRAMIENTAS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(13, 'COMPUTADORA DE ESCRITORIO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoTiposAparatos(NoTipoAparato, NombreTipoAparato, FechaAlta, FechaUM) " & _
             "VALUES(999, 'OTROS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Clasificaciones de Aparatos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoClasificaciones"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Clasificaciones de Aparatos
       Sql = "INSERT INTO SICAECatalogoClasificaciones(NoClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 'APARATOS ELECTRONICOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Sub Clasificaciones de Aparatos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoSubClasificaciones"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Sub Clasificaciones de Aparatos
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 1, 'CAMARAS DIGITALES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 2, 'CELULARES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 3, 'REPRODUCTORES MUSICALES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 4, 'LAPTOPS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 5, 'TV LCD', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 6, 'TV PLASMA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 7, 'VIDEO JUEGOS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 8, 'MODULARES', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 9, 'DVD', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 10, 'VIDEOCAMARAS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 11, 'HORNOS DE MICROONDAS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 12, 'HERRAMIENTAS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 13, 'COMPUTADORA DE ESCRITORIO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoSubClasificaciones(NoClasificacion, NoSubClasificacion, Descripcion, FechaAlta, FechaUM) " & _
             "VALUES(1, 999, 'OTROS', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Verifico si hay Conceptos de Flujo de Caja
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECatalogoConceptos"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = True Then
       '----- Inserto Conceptos de Flujo de Caja
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(1, 'GASTOS DE OFICINA', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(2, 'GASTOS FISCALES', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(3, 'INVERSIONISTAS', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(4, 'MOVIMIENTOS DE CAPITAL', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(5, 'NOMINA', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(6, 'PRESTAMOS PERSONALES', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(7, 'PRESTAMOS SUCURSALES', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(8, 'PRESTAMOS ENTRE CAJAS', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(9, 'EXTEMPORANEOS Y PERDIDAS', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(10, 'ADJUDICADOS', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(11, 'FALTANTE', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(12, 'GASTOS DE OFICINA', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(13, 'GASTOS FISCALES', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(14, 'INVERSIONISTAS', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(15, 'MOVIMIENTOS DE CAPITAL', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(16, 'NOMINA', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(17, 'PRESTAMOS PERSONALES', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(18, 'PRESTAMOS SUCURSALES', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(19, 'PRESTAMOS ENTRE CAJAS', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(20, 'EXTEMPORANEOS Y PERDIDAS', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(21, 'ADJUDICADOS', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(22, 'CAMBIO POR CORTE', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(23, 'CAMBIO DE MONEDA', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(24, 'TRASPASO POR CORTE', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(25, 'FALTANTE', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(26, 'PAGO DE INTERES', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(27, 'PAGO DE ALMACENAJE', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(28, 'PAGO RENOVACIONES', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(29, 'PAGO DE RECARGOS', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(30, 'PAGO DE VENTAS', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(31, 'CAMBIO POR CORTE', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(32, 'CAMBIO DE MONEDA', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(33, 'TRASPASO POR CORTE', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(34, 'SOBRANTE', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(35, 'GASTO POR CARTERA FINAL SISTEMA ANTERIOR', 'GASTO', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(36, 'PRESTAMOS POR PAGAR', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(37, 'PAGO DE ABONOS', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(38, 'PAGO A PRESTAMO', 'ENTRADA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
       Sql = "INSERT INTO SICAECatalogoConceptos(NoConcepto, Descripcion, Tipo, FechaAlta, FechaUM) " & _
             "VALUES(39, 'RETIRO DE INVERSIONISTAS', 'SALIDA', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "')"
       SCONEXION.Execute (Sql)
    End If
End Sub
Private Sub ObtengoParametros()
    On Error GoTo ErrorParametros
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       NoSucursalGLOBAL = IIf(IsNull(D0!NoSucursal), 0, D0!NoSucursal)
       NombreSucursalGLOBAL = IIf(IsNull(D0!Sucursal), "", Trim(D0!Sucursal))
       NombreSucursalAdicionalGLOBAL = IIf(IsNull(D0!SucursalAdicional), "", Trim(D0!SucursalAdicional))
       RazonSocialGLOBAL = IIf(IsNull(D0!RazonSocial), "", Trim(D0!RazonSocial))
       DiasEnajenarGLOBAL = IIf(IsNull(D0!DiasEnajenar), 0, D0!DiasEnajenar)
       IvaGLOBAL = IIf(IsNull(D0!Iva), 0, D0!Iva)
       MinimoPagoFacilGLOBAL = IIf(IsNull(D0!MinimoPagoFacil), 0, D0!MinimoPagoFacil)
       TicketGLOBAL = IIf(IsNull(D0!Ticket), "CORTO", Trim(D0!Ticket))
       Dato01 = IIf(IsNull(D0!RazonSocial), "", Trim(D0!RazonSocial))
       Dato02 = IIf(IsNull(D0!Calle), "", Trim(D0!Calle))
       Dato03 = IIf(IsNull(D0!Colonia), "", Trim(D0!Colonia))
       Dato04 = IIf(IsNull(D0!Municipio), "", Trim(D0!Municipio))
       Dato05 = IIf(IsNull(D0!Estado), "", Trim(D0!Estado))
       Dato06 = IIf(IsNull(D0!CodigoPostal), "", Trim(D0!CodigoPostal))
       Dato07 = IIf(IsNull(D0!RFC), "", Trim(D0!RFC))
       Dato08 = IIf(IsNull(D0!LTE01), "", Trim(D0!LTE01))
       Dato09 = IIf(IsNull(D0!LTE02), "", Trim(D0!LTE02))
       Dato10 = IIf(IsNull(D0!LTE03), "", Trim(D0!LTE03))
       Dato11 = IIf(IsNull(D0!LTE04), "", Trim(D0!LTE04))
       Dato12 = IIf(IsNull(D0!LTE05), "", Trim(D0!LTE05))
       CapitalTrabajoGLOBAL = IIf(IsNull(D0!CapitalTrabajo), 0, D0!CapitalTrabajo)
       PorcentajeChequeGLOBAL = IIf(IsNull(D0!PorcentajeCheque), 0, D0!PorcentajeCheque)
       MinimoChequeGLOBAL = IIf(IsNull(D0!MinimoCheque), 0, D0!MinimoCheque)
       ComisionChequeGLOBAL = IIf(IsNull(D0!ComisionCheque), 0, D0!ComisionCheque)
       '----- Construyo Datos del Ticket
       If TicketGLOBAL = "LARGO" Then
          DatosTicketGLOBAL = ""
          DatosTicketGLOBAL = AjustaCentro(Mid(Dato01, 1, 30), 30)
          If Val(Len(Mid(Trim(Dato01), 31, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato01, 31, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato02), 1, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato02, 1, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato02), 31, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato02, 31, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato03), 1, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Dato03, 1, 30), 30)
          End If
          If Val(Len(Mid(Trim(Dato04) + " " + Trim(Dato05) + " " + Trim(Dato06), 1, 30))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro(Mid(Trim(Dato04) + " " + Trim(Dato05) + " " + Trim(Dato06), 1, 30), 30)
          End If
          If Val(Len(Trim(Dato07))) <> 0 Then
             DatosTicketGLOBAL = DatosTicketGLOBAL + Salto + AjustaCentro("R.F.C. " + Trim(Dato07), 30)
          End If
       Else
          DatosTicketGLOBAL = ""
       End If
       '----- Defino Ticket de Electrónicos Global
       TituloElectronicosGLOBAL = Dato08
       TicketElectronicosGLOBAL = AjustaCentro(Dato08, 30) + Salto
       If Vacio(Dato09) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato09, 30)
       End If
       If Vacio(Dato10) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato10, 30)
       End If
       If Vacio(Dato11) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato11, 30)
       End If
       If Vacio(Dato12) = "N" Then
          TicketElectronicosGLOBAL = TicketElectronicosGLOBAL + Salto + AjustaCentro(Dato12, 30)
       End If
    Else
       DatosTicketGLOBAL = ""
       TicketElectronicosGLOBAL = ""
       TituloElectronicosGLOBAL = ""
       TicketGLOBAL = "CORTO"
       NoSucursalGLOBAL = 0
       NombreSucursalGLOBAL = ""
       NombreSucursalAdicionalGLOBAL = ""
       RazonSocialGLOBAL = ""
       DiasEnajenarGLOBAL = 0
       CapitalTrabajoGLOBAL = 0
       PorcentajeChequeGLOBAL = 0
       MinimoChequeGLOBAL = 0
       ComisionChequeGLOBAL = 0
       IvaGLOBAL = 0
       MinimoPagoFacilGLOBAL = 0
    End If
    Exit Sub
ErrorParametros:
    Resume Next
End Sub
Private Sub AgregaImpresoras()
    On Error GoTo ErrorImpresora
    '----- Agrego Todas las Impresoras disponibles en Windows
    Dim P As Printer
    Dim J As Integer
    I = 0
    '----- Cargo Impresoras Disponibles
    For Each P In Printers
        '----- Incremento Número de Impresora
        I = I + 1
        '----- Valido si es mayor de 15
        If I <= 15 Then
           '----- Asigno Nombre de Impresora a Menú
           Ticket.Item(I).Caption = P.DeviceName
        End If
    Next
    '----- Hago no visibles las no Utilizadas
    For J = I + 1 To 15
        Ticket.Item(J).Visible = False
    Next J
    If I = 0 Then SwESCAPE = True
    Exit Sub
ErrorImpresora:
    If Err.Number = 3709 Or Err.Number = 387 Then
       SwESCAPE = True
    End If
End Sub
Private Sub VerificaImpresoras()
    Dim P As Object
    '********************************************
    '*                                          *
    '*     Verifico la Impresora de Tickets     *
    '*                                          *
    '********************************************
    If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT") <> "" Then
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT" For Input As #5
       Input #5, ImpresoraTicketGLOBAL
       Input #5, NumeroImpresora
       Close #5
       Ticket(Val(NumeroImpresora)).CHECKED = True
       AsignoImpresora ImpresoraTicketGLOBAL
    Else
       '----- Marco Primera Impresora
       Ticket(1).CHECKED = True
       ImpresoraTicketGLOBAL = Ticket.Item(1).Caption
       '----- Desmarco Impresora
       For I = 1 To 15
           If I <> 1 Then Ticket(I).CHECKED = False
       Next I
       '----- Grabo Parámetro
       If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT") <> "" Then
          Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT"
       End If
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-IMPRESORATICKET.TXT" For Output As #5
       Write #5, ImpresoraTicketGLOBAL
       Write #5, "1"
       Close #5
       AsignoImpresora ImpresoraTicketGLOBAL
    End If
    '********************************************************
    '*                                                      *
    '*     Verifico el Corte de la Impresora de Tickets     *
    '*                                                      *
    '********************************************************
    If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT") <> "" Then
       '----- Leo Corte de Ticket
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT" For Input As #5
       Input #5, CorteTicketGLOBAL
       Close #5
       '----- Marco Menú
       If CorteTicketGLOBAL = "SI" Then
          CorteTicket(1).CHECKED = True
          CorteTicket(2).CHECKED = False
       Else
          CorteTicket(1).CHECKED = False
          CorteTicket(2).CHECKED = True
       End If
    Else
       '----- Elimino Corte de Ticket
       If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT") <> "" Then
          Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT"
       End If
       '----- Creo Corte de Ticket por Primera Vez
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-CORTETICKET.TXT" For Output As #5
       CorteTicketGLOBAL = "NO"
       Write #5, CorteTicketGLOBAL
       Close #5
       '----- Marco Menú
       CorteTicket(1).CHECKED = False
       CorteTicket(2).CHECKED = True
    End If
    '**************************************************
    '*                                                *
    '*     Verifico si el Sistema Imprime Boletas     *
    '*                                                *
    '**************************************************
    '----- Marco Menú
    If ConTICKET = "SI" Then
       ImpresionTicket(1).CHECKED = True
       ImpresionTicket(2).CHECKED = False
    Else
       ImpresionTicket(1).CHECKED = False
       ImpresionTicket(2).CHECKED = True
    End If
    '*************************************************
    '*                                               *
    '*     Verifico el Tipo de Módulo de Joyería     *
    '*                                               *
    '*************************************************
    If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT") <> "" Then
       '----- Leo Tipo de Módulo de Joyería
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT" For Input As #5
       Input #5, TipoVentaGLOBAL
       Close #5
       '----- Marco Menú
       If TipoVentaGLOBAL = "CAJA" Then
          Venta(1).CHECKED = True
          Venta(2).CHECKED = False
       Else
          Venta(1).CHECKED = False
          Venta(2).CHECKED = True
       End If
    Else
       '----- Determino por Primera Vez el Módulo de Joyería
       If Dir("C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT") <> "" Then
          Kill "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT"
       End If
       '----- Creo Módulo de Joyería por Primera Vez
       Open "C:\CONFIGURACION SICAE\CONFIGURACION-SICAE-VENTAS.TXT" For Output As #5
       TipoVentaGLOBAL = "CAJA"
       Write #5, TipoVentaGLOBAL
       Close #5
       '----- Marco Menú
       Venta(1).CHECKED = True
       Venta(2).CHECKED = False
    End If
End Sub
Private Sub MuestraMenu(NM As String)
    '----- Muestro Menú
    Select Case NM
           Case Is = "BOLETAS"
                If ArbolBoletas.Visible = True Then
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                Else
                   ArbolBoletas.Top = 1100
                   ArbolBoletas.Left = 0
                   ArbolBoletas.height = Me.height - 2000
                   ArbolBoletas.width = Me.width - 100
                   ArbolBoletas.Visible = True
                   ArbolElectronicos.Visible = False
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                   ArbolBoletas.SetFocus
                End If
                
           Case Is = "ELECTRONICOS"
                If ArbolElectronicos.Visible = True Then
                   ArbolElectronicos.Visible = False
                   ArbolBoletas.Visible = False
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                Else
                   ArbolElectronicos.Top = 1100
                   ArbolElectronicos.Left = 0
                   ArbolElectronicos.height = Me.height - 2000
                   ArbolElectronicos.width = Me.width - 100
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = True
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                   ArbolElectronicos.SetFocus
                End If
                
           Case Is = "JOYERIA"
                If ArbolJoyeria.Visible = True Then
                   ArbolJoyeria.Visible = False
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                Else
                   ArbolJoyeria.Top = 1100
                   ArbolJoyeria.Left = 0
                   ArbolJoyeria.height = Me.height - 2000
                   ArbolJoyeria.width = Me.width - 100
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolJoyeria.Visible = True
                   ArbolServicios.Visible = False
                   ArbolOroPlata.Visible = False
                   ArbolJoyeria.SetFocus
                End If
    
           Case Is = "SERVICIOS"
                If ArbolServicios.Visible = True Then
                   ArbolServicios.Visible = False
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolJoyeria.Visible = False
                   ArbolOroPlata.Visible = False
                Else
                   ArbolServicios.Top = 1100
                   ArbolServicios.Left = 0
                   ArbolServicios.height = Me.height - 2000
                   ArbolServicios.width = Me.width - 100
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolServicios.Visible = True
                   ArbolJoyeria.Visible = False
                   ArbolOroPlata.Visible = False
                   ArbolServicios.SetFocus
                End If
    
           Case Is = "OROYPLATA"
                If ArbolOroPlata.Visible = True Then
                   ArbolOroPlata.Visible = False
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                Else
                   ArbolOroPlata.Top = 1100
                   ArbolOroPlata.Left = 0
                   ArbolOroPlata.height = Me.height - 2000
                   ArbolOroPlata.width = Me.width - 100
                   ArbolBoletas.Visible = False
                   ArbolElectronicos.Visible = False
                   ArbolOroPlata.Visible = True
                   ArbolJoyeria.Visible = False
                   ArbolServicios.Visible = False
                   ArbolOroPlata.SetFocus
                End If
    End Select
End Sub


    

