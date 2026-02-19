VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBHerramientasArqueoMonedaNacional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "   SICAE - Configuración: Herramientas: Arqueo de Moneda Nacional"
   ClientHeight    =   6405
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8340
   Icon            =   "SisCasaEmpeño030502.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6405
   ScaleWidth      =   8340
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FDenominacion 
      Height          =   4695
      Left            =   60
      TabIndex        =   18
      Top             =   1680
      Width           =   8235
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   18
         Left            =   5460
         TabIndex        =   13
         Top             =   3120
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   17
         Left            =   5460
         TabIndex        =   12
         Top             =   2760
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   16
         Left            =   5460
         TabIndex        =   11
         Top             =   2400
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   15
         Left            =   5460
         TabIndex        =   10
         Top             =   2040
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   14
         Left            =   5460
         TabIndex        =   9
         Top             =   1680
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   13
         Left            =   5460
         TabIndex        =   8
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   12
         Left            =   5460
         TabIndex        =   7
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   11
         Left            =   5460
         TabIndex        =   6
         Top             =   600
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   7
         Left            =   1320
         TabIndex        =   5
         Top             =   2400
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   6
         Left            =   1320
         TabIndex        =   4
         Top             =   2040
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   5
         Left            =   1320
         TabIndex        =   3
         Top             =   1680
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   4
         Left            =   1320
         TabIndex        =   2
         Top             =   1320
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   3
         Left            =   1320
         TabIndex        =   1
         Top             =   960
         Width           =   915
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   2
         Left            =   1320
         TabIndex        =   0
         Top             =   600
         Width           =   915
      End
      Begin VB.Label LIntento 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   180
         TabIndex        =   52
         Top             =   4260
         Width           =   3735
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.01:"
         Height          =   195
         Index           =   16
         Left            =   4260
         TabIndex        =   49
         Top             =   3180
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   16
         Left            =   6480
         TabIndex        =   48
         Top             =   3120
         Width           =   1575
      End
      Begin VB.Label LBillete 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   675
         Left            =   180
         TabIndex        =   47
         Top             =   2820
         Width           =   3735
      End
      Begin VB.Label LTotal 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   24
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00404040&
         Height          =   675
         Left            =   180
         TabIndex        =   46
         Top             =   3540
         Width           =   3735
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   15
         Left            =   6480
         TabIndex        =   45
         Top             =   2760
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.10:"
         Height          =   195
         Index           =   15
         Left            =   4260
         TabIndex        =   44
         Top             =   2820
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   14
         Left            =   6480
         TabIndex        =   43
         Top             =   2400
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.20:"
         Height          =   195
         Index           =   14
         Left            =   4260
         TabIndex        =   42
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   13
         Left            =   6480
         TabIndex        =   41
         Top             =   2040
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda ¢0.50:"
         Height          =   195
         Index           =   13
         Left            =   4260
         TabIndex        =   40
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   12
         Left            =   6480
         TabIndex        =   39
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $1:"
         Height          =   195
         Index           =   12
         Left            =   4260
         TabIndex        =   38
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   11
         Left            =   6480
         TabIndex        =   37
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $2:"
         Height          =   195
         Index           =   11
         Left            =   4260
         TabIndex        =   36
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   10
         Left            =   6480
         TabIndex        =   35
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $5:"
         Height          =   195
         Index           =   10
         Left            =   4260
         TabIndex        =   34
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   9
         Left            =   6480
         TabIndex        =   33
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Moneda $10:"
         Height          =   195
         Index           =   9
         Left            =   4260
         TabIndex        =   32
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   5
         Left            =   2340
         TabIndex        =   31
         Top             =   2400
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $20:"
         Height          =   195
         Index           =   5
         Left            =   180
         TabIndex        =   30
         Top             =   2460
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   4
         Left            =   2340
         TabIndex        =   29
         Top             =   2040
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $50:"
         Height          =   195
         Index           =   4
         Left            =   180
         TabIndex        =   28
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   3
         Left            =   2340
         TabIndex        =   27
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $100:"
         Height          =   195
         Index           =   3
         Left            =   180
         TabIndex        =   26
         Top             =   1740
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   2
         Left            =   2340
         TabIndex        =   25
         Top             =   1320
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $200:"
         Height          =   195
         Index           =   2
         Left            =   180
         TabIndex        =   24
         Top             =   1380
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   1
         Left            =   2340
         TabIndex        =   23
         Top             =   960
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $500:"
         Height          =   195
         Index           =   1
         Left            =   180
         TabIndex        =   22
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Denominacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Index           =   0
         Left            =   2340
         TabIndex        =   21
         Top             =   600
         Width           =   1575
      End
      Begin VB.Label Titulo 
         Caption         =   "Billete $1,000:"
         Height          =   195
         Index           =   0
         Left            =   180
         TabIndex        =   20
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label7 
         Alignment       =   2  'Center
         Caption         =   "DENOMINACION DE BILLETE/ MONEDA"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   14.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   180
         TabIndex        =   19
         Top             =   180
         Width           =   7875
      End
   End
   Begin VB.Frame FFolio 
      Height          =   795
      Left            =   60
      TabIndex        =   14
      Top             =   900
      Width           =   8235
      Begin VB.Label LCaja 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   5460
         TabIndex        =   51
         Top             =   300
         Width           =   2595
      End
      Begin VB.Label Label1 
         Caption         =   "Caja:"
         Height          =   255
         Left            =   4860
         TabIndex        =   50
         Top             =   360
         Width           =   1095
      End
      Begin VB.Label LFechaPago 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   780
         TabIndex        =   17
         Top             =   300
         Width           =   3855
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   180
         TabIndex        =   15
         Top             =   360
         Width           =   2055
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   16
      Top             =   0
      Width           =   8340
      _ExtentX        =   14711
      _ExtentY        =   1588
      ButtonWidth     =   3281
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "        F6 Confirmar        "
            Object.ToolTipText     =   "Guardar Arqueo de Moneda Nacional"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   18
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   300
      Top             =   7680
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   18
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":0EFE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":1532
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":184C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":1B66
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":1E80
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":219A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":2A74
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":2D8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":3668
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":3982
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":3C9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":4576
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":4890
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":4CE2
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño030502.frx":55BC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu Mnu_Principal 
      Caption         =   "&Opciones"
      Begin VB.Menu Opciones 
         Caption         =   "Confirmar"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   3
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBHerramientasArqueoMonedaNacional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBHerramientasArqueoMonedaNacional
'   ARCHIVO     : SisCasaEmpeño030502.frm
'   FUNCION     : OPCIONES: BOLETAS: CONFIGURACION: HERRAMINETAS: ARQUEO DE MONEDA NACIONAL
'   FECHA INICIO: 27-FEB-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VTotal As Double
Dim VBillete As Double
Dim VTotalReal As Double
Dim VBilleteReal As Double
Dim Vintento As Integer
Dim SWActivo As Boolean
Dim VTotalCaptura As Double
Dim C02 As Double
Dim C03 As Double
Dim C04 As Double
Dim C05 As Double
Dim C06 As Double
Dim C07 As Double
Dim C11 As Double
Dim C12 As Double
Dim C13 As Double
Dim C14 As Double
Dim C15 As Double
Dim C16 As Double
Dim C17 As Double
Dim C18 As Double
Dim D02 As String
Dim D03 As String
Dim D04 As String
Dim D05 As String
Dim D06 As String
Dim D07 As String
Dim D11 As String
Dim D12 As String
Dim D13 As String
Dim D14 As String
Dim D15 As String
Dim D16 As String
Dim D17 As String
Dim D18 As String
Dim VSumaBillete As Long
Dim VSumaTotal As Double
Private Sub Campo_Change(Index As Integer)
    Select Case Index
           Case Is = 2
                Denominacion(0) = Format(Val(Campo(2).Text) * 1000, "$###,###,##0.00")
           Case Is = 3
                Denominacion(1) = Format(Val(Campo(3).Text) * 500, "$###,###,##0.00")
           Case Is = 4
                Denominacion(2) = Format(Val(Campo(4).Text) * 200, "$###,###,##0.00")
           Case Is = 5
                Denominacion(3) = Format(Val(Campo(5).Text) * 100, "$###,###,##0.00")
           Case Is = 6
                Denominacion(4) = Format(Val(Campo(6).Text) * 50, "$###,###,##0.00")
           Case Is = 7
                Denominacion(5) = Format(Val(Campo(7).Text) * 20, "$###,###,##0.00")
           Case Is = 11
                Denominacion(9) = Format(Val(Campo(11).Text) * 10, "$###,###,##0.00")
           Case Is = 12
                Denominacion(10) = Format(Val(Campo(12).Text) * 5, "$###,###,##0.00")
           Case Is = 13
                Denominacion(11) = Format(Val(Campo(13).Text) * 2, "$###,###,##0.00")
           Case Is = 14
                Denominacion(12) = Format(Val(Campo(14).Text) * 1, "$###,###,##0.00")
           Case Is = 15
                Denominacion(13) = Format(Val(Campo(15).Text) * 0.5, "$###,###,##0.00")
           Case Is = 16
                Denominacion(14) = Format(Val(Campo(16).Text) * 0.2, "$###,###,##0.00")
           Case Is = 17
                Denominacion(15) = Format(Val(Campo(17).Text) * 0.1, "$###,###,##0.00")
           Case Is = 18
                Denominacion(16) = Format(Val(Campo(18).Text) * 0.01, "$###,###,##0.00")
    End Select
    '----- Calculo Total
    CalculaTotales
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
       Sendkeys "{Tab}"
    End If
    If Index = 2 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 3 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 4 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 5 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 6 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 7 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 11 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 12 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 13 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 14 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 15 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 16 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 17 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 18 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Despliego Caja
    LCaja.Caption = DameNombreCaja(NumeroCAJA)
    '----- Defino Longitudes de Campos de Captura
    Campo(2).MaxLength = 8
    Campo(3).MaxLength = 8
    Campo(4).MaxLength = 8
    Campo(5).MaxLength = 8
    Campo(6).MaxLength = 8
    Campo(7).MaxLength = 8
    Campo(11).MaxLength = 8
    Campo(12).MaxLength = 8
    Campo(13).MaxLength = 8
    Campo(14).MaxLength = 8
    Campo(15).MaxLength = 8
    Campo(16).MaxLength = 8
    Campo(17).MaxLength = 8
    Campo(18).MaxLength = 8
    '----- Cargo Corte Billete en Caso de Haberlo
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAECortesBilleteMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Fecha = '" & Format(FechaSISTEMA, "yyyymmdd") & "' AND " & _
                                                               "Caja = " & NumeroCAJA
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       C02 = D1!B1000
       C03 = D1!B500
       C04 = D1!B200
       C05 = D1!B100
       C06 = D1!B50
       C07 = D1!B20
       C11 = D1!M10
       C12 = D1!M5
       C13 = D1!M2
       C14 = D1!M1
       C15 = D1!C50
       C16 = D1!C20
       C17 = D1!C10
       C18 = D1!C01
       VSumaBillete = C02 + C03 + C04 + C05 + C06 + C07 + C11 + C12 + C13 + C14 + C15 + C16 + C17 + C18
       D02 = Format(C02 * 1000, "$###,###,##0.00")
       D03 = Format(C03 * 500, "$###,###,##0.00")
       D04 = Format(C04 * 200, "$###,###,##0.00")
       D05 = Format(C05 * 100, "$###,###,##0.00")
       D06 = Format(C06 * 50, "$###,###,##0.00")
       D07 = Format(C07 * 20, "$###,###,##0.00")
       D11 = Format(C11 * 10, "$###,###,##0.00")
       D12 = Format(C12 * 5, "$###,###,##0.00")
       D13 = Format(C13 * 2, "$###,###,##0.00")
       D14 = Format(C14 * 1, "$###,###,##0.00")
       D15 = Format(C15 * 0.5, "$###,###,##0.00")
       D16 = Format(C16 * 0.2, "$###,###,##0.00")
       D17 = Format(C17 * 0.1, "$###,###,##0.00")
       D18 = Format(C18 * 0.01, "$###,###,##0.00")
       VSumaTotal = (C02 * 1000) + _
                    (C03 * 500) + _
                    (C04 * 200) + _
                    (C05 * 100) + _
                    (C06 * 50) + _
                    (C07 * 20) + _
                    (C11 * 10) + _
                    (C12 * 5) + _
                    (C13 * 2) + _
                    (C14 * 1) + _
                    (C15 * 0.5) + _
                    (C16 * 0.2) + _
                    (C17 * 0.1) + _
                    (C18 * 0.01)
       '----- Determino Inventario de Billete/Moneda REAL
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEInventarioBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                "NoCaja = " & NumeroCAJA
       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D2, "") = False Then
          Campo(2).Text = D2!B1000
          Campo(3).Text = D2!B500
          Campo(4).Text = D2!B200
          Campo(5).Text = D2!B100
          Campo(6).Text = D2!B50
          Campo(7).Text = D2!B20
          Campo(11).Text = D2!M10
          Campo(12).Text = D2!M5
          Campo(13).Text = D2!M2
          Campo(14).Text = D2!M1
          Campo(15).Text = D2!C50
          Campo(16).Text = D2!C20
          Campo(17).Text = D2!C10
          Campo(18).Text = D2!C01
          Vintento = D1!Contador + 1
          ActulizaDenominacion
          Campo(2).Enabled = False
          Campo(3).Enabled = False
          Campo(4).Enabled = False
          Campo(5).Enabled = False
          Campo(6).Enabled = False
          Campo(7).Enabled = False
          Campo(11).Enabled = False
          Campo(12).Enabled = False
          Campo(13).Enabled = False
          Campo(14).Enabled = False
          Campo(15).Enabled = False
          Campo(16).Enabled = False
          Campo(17).Enabled = False
          Campo(18).Enabled = False
       End If
    Else
       '----- Inicializo Valores
       Vintento = 1
       Limpiar
    End If
    '----- Despliego Corte
    LIntento.Caption = "Corte No. " & Vintento
End Sub
Private Sub LCaja_Click()
    '----- Verifico Autorización de Activación de Captura de EFECTIVO
    If Format(PerfilGLOBAL, ">") = "ADMINISTRADOR" Or UsuarioGLOBAL = "ADMINISTRADOR" Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Activación de Captura de Efectivo"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO está autorizado para Activar la Captura de Efectivo"
          Exit Sub
       End If
       '----- Retrocedo el INTENTO
       Vintento = Vintento - 1
       '----- Elimino CORTE Anterior
       Sql = "DELETE FROM SICAECortesBilleteMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                "Fecha = '" & Format(FechaSISTEMA, "yyyymmdd") & "' AND " & _
                                                                "Caja = " & NumeroCAJA & " AND " & _
                                                                "Contador = " & Vintento
       SCONEXION.Execute (Sql)
       '----- Limpio Valores
       Denominacion(0).Caption = "$0.00"
       Denominacion(1).Caption = "$0.00"
       Denominacion(2).Caption = "$0.00"
       Denominacion(3).Caption = "$0.00"
       Denominacion(4).Caption = "$0.00"
       Denominacion(5).Caption = "$0.00"
       Denominacion(9).Caption = "$0.00"
       Denominacion(10).Caption = "$0.00"
       Denominacion(11).Caption = "$0.00"
       Denominacion(12).Caption = "$0.00"
       Denominacion(13).Caption = "$0.00"
       Denominacion(14).Caption = "$0.00"
       Denominacion(15).Caption = "$0.00"
       Denominacion(16).Caption = "$0.00"
       Campo(2).Text = "0"
       Campo(3).Text = "0"
       Campo(4).Text = "0"
       Campo(5).Text = "0"
       Campo(6).Text = "0"
       Campo(7).Text = "0"
       Campo(11).Text = "0"
       Campo(12).Text = "0"
       Campo(13).Text = "0"
       Campo(14).Text = "0"
       Campo(15).Text = "0"
       Campo(16).Text = "0"
       Campo(17).Text = "0"
       Campo(18).Text = "0"
       LTotal.Caption = "$0.00"
       LBillete.Caption = "0"
       '----- Activo Campos
       Campo(2).Enabled = True
       Campo(3).Enabled = True
       Campo(4).Enabled = True
       Campo(5).Enabled = True
       Campo(6).Enabled = True
       Campo(7).Enabled = True
       Campo(11).Enabled = True
       Campo(12).Enabled = True
       Campo(13).Enabled = True
       Campo(14).Enabled = True
       Campo(15).Enabled = True
       Campo(16).Enabled = True
       Campo(17).Enabled = True
       Campo(18).Enabled = True
       Campo(2).SetFocus
       '----- Despliego Corte
       LIntento.Caption = "Corte No. " & Vintento
       LIntento.Refresh
       SWActivo = True
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Recalculo Totales
                CalculaTotales
                '----- Confirmar Arqueo de Moneda Nacional
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   Screen.MousePointer = 11
                   '----- Grabo Arqueo de Moneda Nacional
                   Set D1 = New ADODB.Recordset
                   Sql = "SELECT * FROM SICAECortesBilleteMonedaNacional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                              "Fecha = '" & Format(FechaSISTEMA, "yyyymmdd") & "' AND " & _
                                                                              "Caja = " & NumeroCAJA
                   D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = False Then
                      '**********************************
                      '*                                *
                      '*      Se Actualizan VALORES     *
                      '*                                *
                      '**********************************
                      If SWActivo = True Then
                         '***********************************************************
                         '*                                                         *
                         '*      El Administrador ACTIVO la Captura de EFECTIVO     *
                         '*                                                         *
                         '***********************************************************
                         Sql = "UPDATE SICAECortesBilleteMonedaNacional SET Contador = " & Vintento & ", " & _
                                                                           "Importe = " & Val(Format(LTotal.Caption, "0000000000000.00")) & ", " & _
                                                                           "B1000 = " & Val(Campo(2).Text) & ", " & _
                                                                           "B500 = " & Val(Campo(2).Text) & ", " & _
                                                                           "B200 = " & Val(Campo(2).Text) & ", " & _
                                                                           "B100 = " & Val(Campo(2).Text) & ", " & _
                                                                           "B50 = " & Val(Campo(2).Text) & ", " & _
                                                                           "B20 = " & Val(Campo(2).Text) & ", " & _
                                                                           "M10 = " & Val(Campo(2).Text) & ", " & _
                                                                           "M5 = " & Val(Campo(2).Text) & ", " & _
                                                                           "M2 = " & Val(Campo(2).Text) & ", " & _
                                                                           "M1 = " & Val(Campo(2).Text) & ", " & _
                                                                           "C50 = " & Val(Campo(2).Text) & ", " & _
                                                                           "C20 = " & Val(Campo(2).Text) & ", " & _
                                                                           "C10 = " & Val(Campo(2).Text) & ", " & _
                                                                           "C01 = " & Val(Campo(2).Text) & " " & _
                                                                           "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                 "Fecha = '" & Format(FechaSISTEMA, "yyyymmdd") & "' AND " & _
                                                                                 "Caja = " & NumeroCAJA
                      Else
                         '*****************************************
                         '*                                       *
                         '*      Solo se Actualiza el INTENTO     *
                         '*                                       *
                         '*****************************************
                         Sql = "UPDATE SICAECortesBilleteMonedaNacional SET Contador = " & Vintento & " " & _
                                                                       "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                             "Fecha = '" & Format(FechaSISTEMA, "yyyymmdd") & "' AND " & _
                                                                             "Caja = " & NumeroCAJA
                      End If
                      SCONEXION.Execute (Sql)
                   Else
                      '*************************************************
                      '*                                               *
                      '*      Se Guarda el Intento por Primera Vez     *
                      '*                                               *
                      '*************************************************
                      Sql = "INSERT INTO SICAECortesBilleteMonedaNacional(NoSucursal, Fecha, Caja, Contador, NoUsuario, Importe, B1000, B500, B200, B100, B50, B20, M100, M50, M20, M10, M5, M2, M1, C50, C20, C10, C01) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & NumeroCAJA & ", " & Vintento & ", " & NoUsuarioGLOBAL & ", " & Val(Format(LTotal.Caption, "0000000000000.00")) & ", " & _
                            Val(Campo(2).Text) & ", " & Val(Campo(3).Text) & ", " & Val(Campo(4).Text) & ", " & Val(Campo(5).Text) & ", " & Val(Campo(6).Text) & ", " & Val(Campo(7).Text) & ", 0, 0, 0, " & Val(Campo(11).Text) & ", " & _
                            Val(Campo(12).Text) & ", " & Val(Campo(13).Text) & ", " & Val(Campo(14).Text) & ", " & Val(Campo(15).Text) & ", " & Val(Campo(16).Text) & ", " & Val(Campo(17).Text) & ", " & Val(Campo(18).Text) & ")"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Imprimo Ticket de Arqueo de Moneda Nacional
                   If ConTICKET = "SI" Then
                      If Vintento = 1 Then
                         ImprimeTicketArqueoMonedaNacional
                      End If
                      ImprimeTicketArqueoMonedaNacionalREAL
                   End If
                   Screen.MousePointer = 0
                   Unload Me
                   Exit Sub
                End If
           
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                If Campo(2).Enabled = True Then Campo(2).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
    '----- Limpio Campos
    Limpiar
    If Campo(2).Enabled = True Then Campo(2).SetFocus
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Arqueo de Moneda Nacional
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    If Vintento = 1 Then
       Denominacion(0).Caption = "$0.00"
       Denominacion(1).Caption = "$0.00"
       Denominacion(2).Caption = "$0.00"
       Denominacion(3).Caption = "$0.00"
       Denominacion(4).Caption = "$0.00"
       Denominacion(5).Caption = "$0.00"
       Denominacion(9).Caption = "$0.00"
       Denominacion(10).Caption = "$0.00"
       Denominacion(11).Caption = "$0.00"
       Denominacion(12).Caption = "$0.00"
       Denominacion(13).Caption = "$0.00"
       Denominacion(14).Caption = "$0.00"
       Denominacion(15).Caption = "$0.00"
       Denominacion(16).Caption = "$0.00"
       Campo(2).Text = "0"
       Campo(3).Text = "0"
       Campo(4).Text = "0"
       Campo(5).Text = "0"
       Campo(6).Text = "0"
       Campo(7).Text = "0"
       Campo(11).Text = "0"
       Campo(12).Text = "0"
       Campo(13).Text = "0"
       Campo(14).Text = "0"
       Campo(15).Text = "0"
       Campo(16).Text = "0"
       Campo(17).Text = "0"
       Campo(18).Text = "0"
       LTotal.Caption = "$0.00"
       LBillete.Caption = "0"
       SWActivo = False
    End If
End Sub
Private Sub CalculaTotales()
    '----- Calculo Totales de Denominación
    VTotal = 0: VBillete = 0
    '----- Sumo Importe en Pesos
    VTotal = VTotal + Val(Format(Denominacion(0).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(1).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(2).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(3).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(4).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(5).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(9).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(10).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(11).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(12).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(13).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(14).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(15).Caption, "00000000000000.00")) + _
                      Val(Format(Denominacion(16).Caption, "00000000000000.00"))
    '----- Sumo Cantidad de Billetes
    VBillete = VBillete + Val(Campo(2).Text) + _
                          Val(Campo(3).Text) + _
                          Val(Campo(4).Text) + _
                          Val(Campo(5).Text) + _
                          Val(Campo(6).Text) + _
                          Val(Campo(7).Text) + _
                          Val(Campo(11).Text) + _
                          Val(Campo(12).Text) + _
                          Val(Campo(13).Text) + _
                          Val(Campo(14).Text) + _
                          Val(Campo(15).Text) + _
                          Val(Campo(16).Text) + _
                          Val(Campo(17).Text) + _
                          Val(Campo(18).Text)
    '----- Despliego Valores
    LTotal.Caption = Format(VTotal, "$###,###,##0.00")
    LBillete.Caption = Format(VBillete, "###,##0")
End Sub
Private Sub ActulizaDenominacion()
    Denominacion(0) = Format(Val(Campo(2).Text) * 1000, "$###,###,##0.00")
    Denominacion(1) = Format(Val(Campo(3).Text) * 500, "$###,###,##0.00")
    Denominacion(2) = Format(Val(Campo(4).Text) * 200, "$###,###,##0.00")
    Denominacion(3) = Format(Val(Campo(5).Text) * 100, "$###,###,##0.00")
    Denominacion(4) = Format(Val(Campo(6).Text) * 50, "$###,###,##0.00")
    Denominacion(5) = Format(Val(Campo(7).Text) * 20, "$###,###,##0.00")
    Denominacion(9) = Format(Val(Campo(11).Text) * 10, "$###,###,##0.00")
    Denominacion(10) = Format(Val(Campo(12).Text) * 5, "$###,###,##0.00")
    Denominacion(11) = Format(Val(Campo(13).Text) * 2, "$###,###,##0.00")
    Denominacion(12) = Format(Val(Campo(14).Text) * 1, "$###,###,##0.00")
    Denominacion(13) = Format(Val(Campo(15).Text) * 0.5, "$###,###,##0.00")
    Denominacion(14) = Format(Val(Campo(16).Text) * 0.2, "$###,###,##0.00")
    Denominacion(15) = Format(Val(Campo(17).Text) * 0.1, "$###,###,##0.00")
    Denominacion(16) = Format(Val(Campo(18).Text) * 0.01, "$###,###,##0.00")
    '----- Calculo Total
    CalculaTotales
End Sub
Private Sub ImprimeTicketArqueoMonedaNacional()
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + "===================="
    Printer.Print " " + AjustaCentro("A R Q U E O   D E", 20)
    Printer.Print " " + AjustaCentro("MONEDA NACIONAL", 20)
    Printer.Print " " + "===================="
    Printer.FontSize = 5: Printer.Print " "
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " CAJA   : " + Format(NumeroCAJA, "000")
    Printer.Print " IMPORTE: " + Format(Val(Format(LTotal.Caption, "0000000000000.00")), "$###,###,##0.00")
    Printer.Print " CORTE  : " + Format(Vintento, "000")
    Printer.Print " "
    Printer.Print "DENOMINACION BILLETES/MONEDAS "
    Printer.Print " ------ ------- -------------"
    If Vintento = 1 Then
       If Val(Campo(2).Text) <> 0 Then
          Printer.Print " B$1000 " + AjustaDer(Format(Campo(2).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(0).Caption, 13)
       End If
       If Val(Campo(3).Text) <> 0 Then
          Printer.Print " B $500 " + AjustaDer(Format(Campo(3).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(1).Caption, 13)
       End If
       If Val(Campo(4).Text) <> 0 Then
          Printer.Print " B $200 " + AjustaDer(Format(Campo(4).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(2).Caption, 13)
       End If
       If Val(Campo(5).Text) <> 0 Then
          Printer.Print " B $100 " + AjustaDer(Format(Campo(5).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(3).Caption, 13)
       End If
       If Val(Campo(6).Text) <> 0 Then
          Printer.Print " B  $50 " + AjustaDer(Format(Campo(6).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(4).Caption, 13)
       End If
       If Val(Campo(7).Text) <> 0 Then
          Printer.Print " B  $20 " + AjustaDer(Format(Campo(7).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(5).Caption, 13)
       End If
       If Val(Campo(11).Text) <> 0 Then
          Printer.Print " M  $10 " + AjustaDer(Format(Campo(11).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(9).Caption, 13)
       End If
       If Val(Campo(12).Text) <> 0 Then
          Printer.Print " M   $5 " + AjustaDer(Format(Campo(12).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(10).Caption, 13)
       End If
       If Val(Campo(13).Text) <> 0 Then
          Printer.Print " M   $2 " + AjustaDer(Format(Campo(13).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(11).Caption, 13)
       End If
       If Val(Campo(14).Text) <> 0 Then
          Printer.Print " M   $1 " + AjustaDer(Format(Campo(14).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(12).Caption, 13)
       End If
       If Val(Campo(15).Text) <> 0 Then
          Printer.Print " C$0.50 " + AjustaDer(Format(Campo(15).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(13).Caption, 13)
       End If
       If Val(Campo(16).Text) <> 0 Then
          Printer.Print " C$0.20 " + AjustaDer(Format(Campo(16).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(14).Caption, 13)
       End If
       If Val(Campo(17).Text) <> 0 Then
          Printer.Print " C$0.10 " + AjustaDer(Format(Campo(17).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(15).Caption, 13)
       End If
       If Val(Campo(18).Text) <> 0 Then
          Printer.Print " C$0.01 " + AjustaDer(Format(Campo(18).Text, "###,##0"), 7) + " " + AjustaDer(Denominacion(16).Caption, 13)
       End If
       Printer.Print " ------ ------- -------------"
       Printer.Print " TOTAL  " + AjustaDer(Format(VBillete, "###,##0"), 7) + " " + AjustaDer(LTotal.Caption, 13)
    Else
       If C02 <> 0 Then
          Printer.Print " B$1000 " + AjustaDer(Format(C02, "###,##0"), 7) + " " + AjustaDer(D02, 13)
       End If
       If C03 <> 0 Then
          Printer.Print " B $500 " + AjustaDer(Format(C03, "###,##0"), 7) + " " + AjustaDer(D03, 13)
       End If
       If C04 <> 0 Then
          Printer.Print " B $200 " + AjustaDer(Format(C04, "###,##0"), 7) + " " + AjustaDer(D04, 13)
       End If
       If C05 <> 0 Then
          Printer.Print " B $100 " + AjustaDer(Format(C05, "###,##0"), 7) + " " + AjustaDer(D05, 13)
       End If
       If C06 <> 0 Then
          Printer.Print " B  $50 " + AjustaDer(Format(C06, "###,##0"), 7) + " " + AjustaDer(D06, 13)
       End If
       If C07 <> 0 Then
          Printer.Print " B  $20 " + AjustaDer(Format(C07, "###,##0"), 7) + " " + AjustaDer(D07, 13)
       End If
       If C11 <> 0 Then
          Printer.Print " M  $10 " + AjustaDer(Format(C11, "###,##0"), 7) + " " + AjustaDer(D11, 13)
       End If
       If C12 <> 0 Then
          Printer.Print " M   $5 " + AjustaDer(Format(C12, "###,##0"), 7) + " " + AjustaDer(D12, 13)
       End If
       If C13 <> 0 Then
          Printer.Print " M   $2 " + AjustaDer(Format(C13, "###,##0"), 7) + " " + AjustaDer(D13, 13)
       End If
       If C14 <> 0 Then
          Printer.Print " M   $1 " + AjustaDer(Format(C14, "###,##0"), 7) + " " + AjustaDer(D14, 13)
       End If
       If C15 <> 0 Then
          Printer.Print " C$0.50 " + AjustaDer(Format(C15, "###,##0"), 7) + " " + AjustaDer(D15, 13)
       End If
       If C16 <> 0 Then
          Printer.Print " C$0.20 " + AjustaDer(Format(C16, "###,##0"), 7) + " " + AjustaDer(D16, 13)
       End If
       If C17 <> 0 Then
          Printer.Print " C$0.10 " + AjustaDer(Format(C17, "###,##0"), 7) + " " + AjustaDer(D17, 13)
       End If
       If C18 <> 0 Then
          Printer.Print " C$0.01 " + AjustaDer(Format(C18, "###,##0"), 7) + " " + AjustaDer(D18, 13)
       End If
       Printer.Print " ------ ------- -------------"
       Printer.Print " TOTAL  " + AjustaDer(Format(VSumaBillete, "###,##0"), 7) + " " + AjustaDer(Format(VSumaTotal, "$#,###,##0.00"), 13)
    End If
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketArqueoMonedaNacionalREAL()
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + "===================="
    Printer.Print " " + AjustaCentro("INVENTARIO BILLETE", 20)
    Printer.Print " " + AjustaCentro("MONEDA NACIONAL", 20)
    Printer.Print " " + "===================="
    Printer.FontSize = 10
    '----- Obtengo Valor del Arqueo de Caja
    VTotalCaptura = DameArqueoCaja(NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyymmdd"), NumeroCAJA)
    '----- Obtengo Inventario Billete
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEInventarioBilletesMonedas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCaja = " & NumeroCAJA
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VTotalReal = 0
       VTotalReal = VTotalReal + (D1!B1000 * 1000)
       VTotalReal = VTotalReal + (D1!B500 * 500)
       VTotalReal = VTotalReal + (D1!B200 * 200)
       VTotalReal = VTotalReal + (D1!B100 * 100)
       VTotalReal = VTotalReal + (D1!B50 * 50)
       VTotalReal = VTotalReal + (D1!B20 * 20)
       VTotalReal = VTotalReal + (D1!M10 * 10)
       VTotalReal = VTotalReal + (D1!M5 * 5)
       VTotalReal = VTotalReal + (D1!M2 * 2)
       VTotalReal = VTotalReal + (D1!M1 * 1)
       VTotalReal = VTotalReal + (D1!C50 * 0.5)
       VTotalReal = VTotalReal + (D1!C20 * 0.2)
       VTotalReal = VTotalReal + (D1!C10 * 0.1)
       VTotalReal = VTotalReal + (D1!C01 * 0.01)
       VBilleteReal = 0
       VBilleteReal = VBilleteReal + D1!B1000 + D1!B500 + D1!B200 + D1!B100 + D1!B50 + D1!B20 + D1!M10 + D1!M5 + D1!M2 + D1!M1 + D1!C50 + D1!C20 + D1!C10 + D1!C01
       Printer.Print " "
       Printer.Print " CAJA   : " + Format(NumeroCAJA, "000")
       Printer.Print " CORTE  : " + Format(Vintento, "000")
       Printer.Print " "
       Printer.Print " IMPORTE: " + Format(VTotalReal, "$###,###,##0.00")
       Printer.Print " "
       Printer.Print " ARQUEO : " + Format(VTotalCaptura, "$###,###,##0.00")
       Printer.Print " "
       Printer.Print " DENOMINACION BILLETES/MONEDAS "
       Printer.Print " ------- ------- --------------"
       If D1!B1000 <> 0 Then
          Printer.Print " B $1000 " + AjustaDer(Format(D1!B1000, "###,##0"), 7) + " " + AjustaDer(Format(D1!B1000 * 1000, "$##,###,##0.00"), 14)
       End If
       If D1!B500 <> 0 Then
          Printer.Print " B  $500 " + AjustaDer(Format(D1!B500, "###,##0"), 7) + " " + AjustaDer(Format(D1!B500 * 500, "$##,###,##0.00"), 14)
       End If
       If D1!B200 <> 0 Then
          Printer.Print " B  $200 " + AjustaDer(Format(D1!B200, "###,##0"), 7) + " " + AjustaDer(Format(D1!B200 * 200, "$##,###,##0.00"), 14)
       End If
       If D1!B100 <> 0 Then
          Printer.Print " B  $100 " + AjustaDer(Format(D1!B100, "###,##0"), 7) + " " + AjustaDer(Format(D1!B100 * 100, "$##,###,##0.00"), 14)
       End If
       If D1!B50 <> 0 Then
          Printer.Print " B   $50 " + AjustaDer(Format(D1!B50, "###,##0"), 7) + " " + AjustaDer(Format(D1!B50 * 50, "$##,###,##0.00"), 14)
       End If
       If D1!B20 <> 0 Then
          Printer.Print " B   $20 " + AjustaDer(Format(D1!B20, "###,##0"), 7) + " " + AjustaDer(Format(D1!B20 * 20, "$##,###,##0.00"), 14)
       End If
       If D1!M10 <> 0 Then
          Printer.Print " M   $10 " + AjustaDer(Format(D1!M10, "###,##0"), 7) + " " + AjustaDer(Format(D1!M10 * 10, "$##,###,##0.00"), 14)
       End If
       If D1!M5 <> 0 Then
          Printer.Print " M    $5 " + AjustaDer(Format(D1!M5, "###,##0"), 7) + " " + AjustaDer(Format(D1!M5 * 5, "$##,###,##0.00"), 14)
       End If
       If D1!M2 <> 0 Then
          Printer.Print " M    $2 " + AjustaDer(Format(D1!M2, "###,##0"), 7) + " " + AjustaDer(Format(D1!M2 * 2, "$##,###,##0.00"), 14)
       End If
       If D1!M1 <> 0 Then
          Printer.Print " M    $1 " + AjustaDer(Format(D1!M1, "###,##0"), 7) + " " + AjustaDer(Format(D1!M1 * 1, "$##,###,##0.00"), 14)
       End If
       If D1!C50 <> 0 Then
          Printer.Print " C $0.50 " + AjustaDer(Format(D1!C50, "###,##0"), 7) + " " + AjustaDer(Format(D1!C50 * 0.5, "$##,###,##0.00"), 14)
       End If
       If D1!C20 <> 0 Then
          Printer.Print " C $0.20 " + AjustaDer(Format(D1!C20, "###,##0"), 7) + " " + AjustaDer(Format(D1!C20 * 0.2, "$##,###,##0.00"), 14)
       End If
       If D1!C10 <> 0 Then
          Printer.Print " C $0.10 " + AjustaDer(Format(D1!C10, "###,##0"), 7) + " " + AjustaDer(Format(D1!C10 * 0.1, "$##,###,##0.00"), 14)
       End If
       If D1!C01 <> 0 Then
          Printer.Print " C $0.01 " + AjustaDer(Format(D1!C01, "###,##0"), 7) + " " + AjustaDer(Format(D1!C01 * 0.01, "$##,###,##0.00"), 14)
       End If
       Printer.Print " ------- ------- --------------"
       Printer.Print " TOTAL   " + AjustaDer(Format(VBilleteReal, "###,##0"), 7) + " " + AjustaDer(Format(VTotalReal, "$##,###,##0.00"), 14)
    End If
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub



