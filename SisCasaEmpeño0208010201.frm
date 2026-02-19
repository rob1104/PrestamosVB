VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBUtileriasPlazosCaptura 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Plazos: Captura"
   ClientHeight    =   9660
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   8865
   Icon            =   "SisCasaEmpeño0208010201.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9660
   ScaleWidth      =   8865
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   48
      Top             =   8880
      Width           =   8775
      Begin VB.Label LTipoPrestamo 
         Alignment       =   1  'Right Justify
         BeginProperty Font 
            Name            =   "Arial Black"
            Size            =   11.25
            Charset         =   0
            Weight          =   900
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   255
         Left            =   840
         TabIndex        =   49
         Top             =   300
         Width           =   7695
      End
   End
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   5
      Top             =   900
      Width           =   8775
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1200
         TabIndex        =   0
         Top             =   300
         Width           =   1215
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
         Left            =   4260
         TabIndex        =   9
         Top             =   300
         Width           =   4395
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2580
         TabIndex        =   7
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio Boleta:"
         Height          =   195
         Left            =   240
         TabIndex        =   6
         Top             =   360
         Width           =   1335
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   7155
      Left            =   60
      TabIndex        =   4
      Top             =   1740
      Width           =   8775
      Begin VB.CommandButton Previo 
         Caption         =   "&Previo de Pagos"
         Height          =   975
         Left            =   7140
         Picture         =   "SisCasaEmpeño0208010201.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   53
         ToolTipText     =   "Despliega Previo de Pagos"
         Top             =   6060
         Width           =   1455
      End
      Begin VB.TextBox Campo 
         BackColor       =   &H00FFFFFF&
         Height          =   855
         Index           =   1
         Left            =   1260
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   3
         Top             =   3360
         Width           =   7395
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Left            =   4800
         Picture         =   "SisCasaEmpeño0208010201.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   2
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   3000
         Width           =   315
      End
      Begin MSMask.MaskEdBox Fecha 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   ""
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   2058
            SubFormatType   =   0
         EndProperty
         Height          =   315
         Left            =   3540
         TabIndex        =   1
         Top             =   3000
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label Label7 
         Caption         =   "Comentario:"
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
         Left            =   180
         TabIndex        =   52
         Top             =   3420
         Width           =   1335
      End
      Begin VB.Label CodigoPlazo 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   21.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   615
         Left            =   3240
         TabIndex        =   50
         Top             =   4380
         Width           =   3795
      End
      Begin VB.Label Pago 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   3240
         TabIndex        =   46
         Top             =   5700
         Width           =   3795
      End
      Begin VB.Label Liquidacion 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   3240
         TabIndex        =   44
         Top             =   6360
         Width           =   3795
      End
      Begin VB.Label FechaPago 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   20.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   3240
         TabIndex        =   42
         Top             =   5040
         Width           =   3795
      End
      Begin VB.Label DiasVencidos 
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
         Left            =   6900
         TabIndex        =   40
         Top             =   2460
         Width           =   795
      End
      Begin VB.Label DiasPlazo 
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
         Left            =   6900
         TabIndex        =   38
         Top             =   2820
         Width           =   795
      End
      Begin VB.Label LNoPago 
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
         Left            =   3540
         TabIndex        =   36
         Top             =   1740
         Width           =   795
      End
      Begin VB.Label Label5 
         Caption         =   "Fecha hasta donde se dará el Plazo:"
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
         Left            =   180
         TabIndex        =   35
         Top             =   3060
         Width           =   3555
      End
      Begin VB.Label LProximoVencimiento 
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
         Left            =   3540
         TabIndex        =   30
         Top             =   2100
         Width           =   1755
      End
      Begin VB.Label LProximoPago 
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
         Left            =   3540
         TabIndex        =   29
         Top             =   2460
         Width           =   1755
      End
      Begin VB.Label LBoleta 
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
         Left            =   6900
         TabIndex        =   28
         Top             =   1740
         Width           =   1755
      End
      Begin VB.Label LEstatus 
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
         Left            =   6900
         TabIndex        =   27
         Top             =   2100
         Width           =   1755
      End
      Begin VB.Label LFechaBoleta 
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
         Left            =   3540
         TabIndex        =   25
         Top             =   1380
         Width           =   1755
      End
      Begin VB.Label LPrestamo 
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
         Left            =   3540
         TabIndex        =   23
         Top             =   1020
         Width           =   1755
      End
      Begin VB.Label LNoCliente 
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
         Left            =   7500
         TabIndex        =   22
         Top             =   300
         Width           =   1155
      End
      Begin VB.Label LPagos 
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
         Left            =   6900
         TabIndex        =   21
         Top             =   1020
         Width           =   615
      End
      Begin VB.Label LPeriodo 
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
         Left            =   6900
         TabIndex        =   20
         Top             =   1380
         Width           =   1755
      End
      Begin VB.Label LMeses 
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
         Left            =   1260
         TabIndex        =   19
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5460
         TabIndex        =   18
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   17
         Top             =   1440
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5460
         TabIndex        =   16
         Top             =   1080
         Width           =   1335
      End
      Begin VB.Label LBolsa 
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
         Left            =   1260
         TabIndex        =   14
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label LIdentificacion 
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
         Left            =   1260
         TabIndex        =   12
         Top             =   660
         Width           =   7395
      End
      Begin VB.Label LCliente 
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
         Left            =   1260
         TabIndex        =   10
         Top             =   300
         Width           =   6135
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   11
         Top             =   360
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   720
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   15
         Top             =   1080
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2760
         TabIndex        =   24
         Top             =   1080
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2760
         TabIndex        =   26
         Top             =   1440
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha Próximo Vencimiento:"
         Height          =   195
         Index           =   6
         Left            =   1320
         TabIndex        =   31
         Top             =   2160
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Próximo Pago:"
         Height          =   195
         Index           =   7
         Left            =   1320
         TabIndex        =   32
         Top             =   2520
         Width           =   2535
      End
      Begin VB.Label Label9 
         Caption         =   "Boleta:"
         Height          =   195
         Index           =   8
         Left            =   5460
         TabIndex        =   33
         Top             =   1800
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   9
         Left            =   5460
         TabIndex        =   34
         Top             =   2160
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "No. Pago Próximo:"
         Height          =   195
         Index           =   10
         Left            =   1320
         TabIndex        =   37
         Top             =   1800
         Width           =   2595
      End
      Begin VB.Label Label9 
         Caption         =   "Días Vencidos:"
         Height          =   195
         Index           =   11
         Left            =   5460
         TabIndex        =   39
         Top             =   2520
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Días de Plazo:"
         Height          =   195
         Index           =   12
         Left            =   5460
         TabIndex        =   41
         Top             =   2880
         Width           =   1695
      End
      Begin VB.Label Label3 
         Caption         =   "Fecha de Pago:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   43
         Top             =   5100
         Width           =   4035
      End
      Begin VB.Label LTitulo1 
         Caption         =   "Total para Refrendar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   47
         Top             =   5760
         Width           =   4275
      End
      Begin VB.Label Label6 
         Caption         =   "Código del Plazo:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   51
         Top             =   4500
         Width           =   4035
      End
      Begin VB.Label LTitulo2 
         Caption         =   "Total para Liquidar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   435
         Left            =   120
         TabIndex        =   45
         Top             =   6420
         Width           =   4035
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   8
      Top             =   0
      Width           =   8865
      _ExtentX        =   15637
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
            Object.ToolTipText     =   "Guarda Prorroga"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   15
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   10020
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   15
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":091E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":11F8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":1512
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":182C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":1B46
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":1E60
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":217A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":2494
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":27AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":3088
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":33A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":3C7C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":3F96
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":43E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010201.frx":4CC2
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
Attribute VB_Name = "MBUtileriasPlazosCaptura"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasPlazosCaptura
'   ARCHIVO     : SisCasaEmpeño0208010201.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: PLAZOS: CAPTURA
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 27-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VProximoVencimiento As String
Dim VProximoVencimientoFECHA As String
Dim VDiasPlazo As Integer
Dim FolioSiguiente As Long
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
Dim VDiasVencidos As Integer
Dim VDiasComercializacion As Integer
Dim VCategoria As Integer
Dim VPagosTradicional As Integer
Dim VInteresRecargo As Double
Dim VTotalRecargo As Double
Dim Primero As Integer
Dim SwESCAPE As Boolean
Dim VPrestamo As Double
Dim VLiquidacion As Double
Dim VComisionesTOTAL As Double
Dim VPInteres As Double
Dim VRecargos As Double
Dim VPeriodo As Integer
Dim VComisionOriginal As Double
Dim VUsuario As String
Dim VDiaInicio As String
Dim VDiaFinal As String
Dim VCodigoPlazo As String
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
          If Val(Campo(0).Text) <> 0 Then
             '----- Valido si la Boleta ya tiene Plazo
             If ExistePlazo(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                Mensaje "La Boleta ya tiene una PLAZO, por favor Verifique"
                Limpiar
                Campo(0).Text = ""
                Campo(0).SetFocus
                Exit Sub
             End If
             Campo(0).BackColor = WHITE
             '----- Verifico si existe la Boleta
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                    "Folio = " & Val(Campo(0).Text)
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             '----- Cargo Datos de la Boleta
             If Datavacio(D1, "") = False Then
                VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
                VTipoPrestamo = IIf(IsNull(D1!TipoPrestamo), "", Trim(D1!TipoPrestamo))
                VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
                Select Case VEstatusBoleta
                       Case Is = "FI"
                            Mensaje "La Boleta está Liquidada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "FR"
                            Mensaje "La Boleta fue Reestructurada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "FA"
                            Mensaje "La Boleta fue Liquidada Totalmente": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "FC"
                            Mensaje "La Boleta fue cambiada al Sistema Tradicional": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "EN"
                            Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "LI"
                            Mensaje "La Boleta está Liquidada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "RE"
                            Mensaje "La Boleta está Refrendada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "AC"
                            Mensaje "La Boleta está Liquidada por Abono a Capital": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CA"
                            Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CN"
                            Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CI"
                            Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                       Case Is = "CV"
                            Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                            Exit Sub
                End Select
                '----- Despliego Tipo de Prestamo
                If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
                '----- Despliego valores de la Boleta
                LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
                LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                VPInteres = IIf(IsNull(D1!PInteres), 0, D1!PInteres)
                VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
                VPrestamo = IIf(IsNull(D1!Prestamo), 0, D1!Prestamo)
                '----- Separo Letreros de Pagos y Tradicional
                If VTipoPrestamo = "PF" Then
                   '----- Pagos
                   LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                   LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                   '----- Determino Próximo Vencimiento
                   ProximoPago = 0: ProximoImporte = ""
                   VProximoVencimiento = DameProximoVencimiento(NoSucursalGLOBAL, Val(Campo(0).Text))
                   VProximoVencimientoFECHA = Format(VProximoVencimiento, "dd/mm/yyyy")
                   LProximoVencimiento.Caption = VProximoVencimiento
                   LProximoPago.Caption = ProximoImporte
                   LNoPago.Caption = ProximoPago
                   '----- Determino Período
                   Select Case LPeriodo.Caption
                          Case Is = "SEMANAL"
                               VPeriodo = 7
                          Case Is = "QUINCENAL"
                               VPeriodo = 15
                          Case Is = "MENSUAL"
                               VPeriodo = 30
                   End Select
                   LTitulo1.Caption = "Total para Regularizarse:"
                   Previo.Enabled = True
                Else
                   '----- Tradicional
                   ProximoPago = 0
                   VProximoVencimiento = Format(DameFechaVencimientoMetodoTradicional(NoSucursalGLOBAL, Val(Campo(0).Text)), "dd-mmm-yyyy")
                   VProximoVencimientoFECHA = Format(VProximoVencimiento, "dd/mm/yyyy")
                   LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                   LProximoVencimiento.Caption = VProximoVencimiento
                   LProximoPago.Caption = Format(DameProximoPagoTradicional(NoSucursalGLOBAL, Val(Campo(0).Text)), "$###,###,##0.00")
                   LNoPago.Caption = ProximoPago
                   VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
                   LTitulo1.Caption = "Total para Refrendarse:"
                   Previo.Enabled = False
                End If
             Else
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Campo(0).SetFocus
                Exit Sub
             End If
             '----- Calculo Días de Plazo
             VDiasPlazo = CDate(Fecha.Text) - CDate(VProximoVencimiento)
             If VDiasPlazo < 0 Then VDiasPlazo = 0
             DiasPlazo.Caption = VDiasPlazo
             DiasPlazo.Refresh
             '----- Valido si la Boleta está Pagada o NO
             If ExisteReportePagado(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                LEstatus.Caption = "PAGADA"
             Else
                LEstatus.Caption = "NO PAGADA"
             End If
             '----- Valido si ya esta Reportada
             If ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                LBoleta.Caption = "REPORTADA"
             Else
                LBoleta.Caption = "NO REPORTADA"
             End If
             '----- Despliego Días Vencidos
             VDiasVencidos = Round(CDate(FechaSISTEMA) - CDate(VProximoVencimiento), 0)
             If VDiasVencidos > 0 Then
                DiasVencidos.Caption = VDiasVencidos
             Else
                DiasVencidos.Caption = 0
             End If
             DiasVencidos.Refresh
          Else
             Campo(0).SetFocus
             Exit Sub
          End If
          '----- Habilito Fecha
          Campo(0).Enabled = False
          Campo(0).BackColor = WHITE
          Fecha.Enabled = True
          CatFechas.Enabled = True
          Campo(1).Enabled = True
          Fecha.SetFocus
       End If
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
    If Index = 1 Then KeyAscii = SetKey(KeyAscii, "1")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub CatFechas_Click()
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha.Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha.SetFocus
       Exit Sub
    End If
    Fecha.Text = FechaPASO
    '----- Calculo Días de Plazo
    If Val(Campo(0).Text) <> 0 Then
       VDiasPlazo = CDate(Fecha.Text) - CDate(VProximoVencimiento)
       If VDiasPlazo < 0 Then VDiasPlazo = 0
       DiasPlazo.Caption = VDiasPlazo
       DiasPlazo.Refresh
    End If
    '----- Genero Código de Plazo
    VUsuario = Left(DameUsuario(NoUsuarioGLOBAL), 1)
    VDiaInicio = Trim(Format(FechaSISTEMA, "dd"))
    VDiaFinal = Trim(Format(Fecha.Text, "dd"))
    VCodigoPlazo = VUsuario + VDiaInicio + VDiaFinal
    CodigoPlazo.Caption = VCodigoPlazo
    CodigoPlazo.Refresh
    '----- Calculo Valores
    CalculaFuturo
    '----- Determino Focus
    Fecha.SetFocus
    Sendkeys "{Tab}"
End Sub
Private Sub Fecha_GotFocus()
    Fecha.BackColor = YELLOW
    Fecha.SelStart = 0
    Fecha.SelLength = Len(Fecha.Text)
    ValorFirst = Fecha.Text
End Sub
Private Sub Fecha_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha.Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click
    End If
End Sub
Private Sub Fecha_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha.Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha.Text = ValorFirst
          Fecha.SetFocus
          Exit Sub
       End If
       CalculaFuturo
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus()
    Fecha.BackColor = WHITE
    If ValidaFecha(Fecha.Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha.SetFocus
       Fecha.Text = ValorFirst
       Exit Sub
    End If
    '----- Calculo Días de Plazo
    If Val(Campo(0).Text) <> 0 Then
       VDiasPlazo = CDate(Fecha.Text) - CDate(VProximoVencimiento)
       If VDiasPlazo < 0 Then VDiasPlazo = 0
       DiasPlazo.Caption = VDiasPlazo
       DiasPlazo.Refresh
    End If
    '----- Genero Código de Plazo
    VUsuario = Left(DameUsuario(NoUsuarioGLOBAL), 1)
    VDiaInicio = Trim(Format(FechaSISTEMA, "dd"))
    VDiaFinal = Trim(Format(Fecha.Text, "dd"))
    VCodigoPlazo = VUsuario + VDiaInicio + VDiaFinal
    CodigoPlazo.Caption = VCodigoPlazo
    CodigoPlazo.Refresh
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Movimiento
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    Campo(1).MaxLength = 120
    '----- Inicializo Valores
    Limpiar
    '----- Obtengo Parámetros
    ObtengoParametros
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                Fecha.BackColor = WHITE
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que haya Comentario
                If Vacio(Campo(1).Text) = "S" Then
                   MensajeError "Favor de Teclear el Comentario del plazo"
                   Campo(1).SetFocus
                   Exit Sub
                End If
                '----- Calculo Días de Plazo
                VDiasPlazo = CDate(Fecha.Text) - CDate(VProximoVencimiento)
                If VDiasPlazo < 0 Then VDiasPlazo = 0
                DiasPlazo.Caption = VDiasPlazo
                DiasPlazo.Refresh
                '----- Valido que el Plazo no sea mayor de 30 días
                If VDiasPlazo > 30 Then
                   Mensaje "Un Plazo solo puede darse por 30 días más" & Salto & _
                           "a partir de la Fecha de Hoy" & Salto & Salto & _
                           "Por Favor verifique con la persona Responsable de la Sucursal"
                   Fecha.SetFocus
                   Exit Sub
                End If
                '----- Valido que el Plazo Tenga al Menos un día
                If VDiasPlazo = 0 Then
                   Mensaje "El Plazo NO Tiene ningún día" & Salto & Salto & _
                           "Por Favor verifique"
                   Fecha.SetFocus
                   Exit Sub
                End If
                '----- Confirmar Plazo
                If Siono("Desea Confirmar el Plazo ?") = True Then
                   Screen.MousePointer = 11
                   '----- Guardo Plazo
                   FolioSiguiente = DameNumeroFolioSiguientePlazo(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAEBoletasPlazos(NoSucursal, FolioPlazo, FolioBoleta, FechaPlazo, FechaVencida, HoraVencida, Estatus, NoUsuario, FechaCancelacion, HoraCancelacion, NoUsuarioCancelacion, MotivoCancelacion, FechaAlta, CodigoPlazo, Comentario) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & Val(Campo(0).Text) & ", '" & Format(Fecha.Text, "yyyymmdd") & "', ' ', ' ', 'A', " & NoUsuarioGLOBAL & ", ' ', ' ', 0, ' ', '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & CodigoPlazo.Caption & "', '" & Campo(1).Text & "')"
                   SCONEXION.Execute (Sql)
                   '----- Imprimo Ticket
                   If ConTICKET = "SI" Then
                      If Siono("Desea Imprimir el Ticket?") = True Then
                         ImprimeTicketPlazo FolioSiguiente
                      End If
                   End If
                   '----- Mando Mensjae de Número de Folio de Plazo
                   Screen.MousePointer = 0
                   MBMuestraBoleta.LTitulo.Caption = "El Número de Folio asignado al Plazo es"
                   MBMuestraBoleta.LBoleta.Caption = FolioSiguiente
                   MBMuestraBoleta.Show 1
                End If
                '----- Limpio Campos
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 3
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub Previo_Click()
    '----- Despliega Previo de Pagos Fáciles
    MBDespliegaPrevioPagos.LFolio.Caption = Val(Campo(0).Text)
    MBDespliegaPrevioPagos.LCliente.Caption = LCliente.Caption
    MBDespliegaPrevioPagos.TSucursal.Text = NoSucursalGLOBAL
    FechaPREVIO = Fecha.Text
    MBDespliegaPrevioPagos.Show 1
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Plazo
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    LTipoPrestamo.Caption = ""
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LFechaBoleta.Caption = ""
    LProximoVencimiento.Caption = ""
    LProximoPago.Caption = ""
    LBoleta.Caption = ""
    LEstatus.Caption = ""
    DiasVencidos.Caption = ""
    DiasPlazo.Caption = ""
    LNoPago.Caption = ""
    CodigoPlazo.Caption = ""
    Fecha.Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    Campo(0).Text = ""
    Campo(1).Text = ""
    FechaPago.Caption = ""
    Pago.Caption = ""
    Liquidacion.Caption = ""
    LTitulo1.Caption = "Total para Refrendarse:"
    Fecha.Enabled = False
    CatFechas.Enabled = False
    Campo(1).Enabled = False
    Campo(0).Enabled = True
    Campo(0).BackColor = YELLOW
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VDiasComercializacion = IIf(IsNull(D0!DiasComercializacion), 0, D0!DiasComercializacion)
       VComisionOriginal = IIf(IsNull(D0!Interes), 0, D0!Interes)
    Else
       VDiasComercializacion = 0: VComisionOriginal = 0
    End If
End Sub
Private Sub ImprimeTicketPlazo(F As Long)
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
    '----- Imprimo Encabezado del Ticket
    Printer.Print " " + AjustaCentro("====================", 20)
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
    Printer.Print " " + AjustaCentro("====================", 20)
    If TicketGLOBAL = "LARGO" Then
       Printer.FontBold = False: Printer.FontSize = 10
       Printer.Print DatosTicketGLOBAL
       Printer.FontBold = True
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
    Printer.Print " " + AjustaCentro("P L A Z O", 20)
    If VTipoPrestamo = "PF" Then
       Printer.Print " " + AjustaCentro("PAGOS", 20)
    Else
       Printer.Print " " + AjustaCentro("TRADICIONAL", 20)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.FontBold = True: Printer.FontSize = 16
    Printer.Print AjustaCentro("FOLIO BOLETA", 20)
    Printer.Print AjustaCentro(Campo(0).Text, 20)
    Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print " FECHA BOLETA : " + LFechaBoleta.Caption
    Printer.Print " PLAZO        : " + LMeses.Caption
    Printer.Print " TIPO DE PAGO : " + LPeriodo.Caption
    Printer.Print " NUM. DE PAGOS: " + LPagos.Caption
    Printer.Print " PROX. VENC.  : " + LProximoVencimiento.Caption
    Printer.Print " "
    If VTipoPrestamo = "PF" Then
       Printer.Print " TOTAL PARA REGULARIZARSE:"
    Else
       Printer.Print " TOTAL PARA REFRENDAR:"
    End If
    Printer.FontBold = True: Printer.FontSize = 18
    Printer.Print AjustaCentro(Pago.Caption, 17)
    Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print " TOTAL PARA LIQUIDAR:"
    Printer.FontBold = True: Printer.FontSize = 18
    Printer.Print AjustaCentro(Liquidacion.Caption, 17)
    Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print " "
    Printer.Print AjustaCentro("PLAZO HASTA", 30)
    Printer.FontSize = 20: Printer.FontBold = True
    Printer.Print AjustaCentro(Format(Fecha.Text, "dd-mmm-yyyy"), 16)
    Printer.FontSize = 10: Printer.FontBold = False
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " " + AjustaCentro(Trim(LIdentificacion.Caption), 30)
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
Private Sub CalculaFuturo()
    FechaPago.Caption = Format(Fecha.Text, "dd-mmm-yyyy")
    '----- Calculo Pago a Futuro
    If VTipoPrestamo = "PF" Then
       '----- Pagos
       '************************************
       '*                                  *
       '*     P A G O    I M P O R T E     *
       '*                                  *
       '************************************
       SBUFFER.Execute ("DELETE FROM PagosPendientesBUFFER")
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "Estatus = 'PE' " & _
                                                 "ORDER BY NoPago"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          D0.MoveFirst
          While Not D0.EOF
                '----- Calculo Días Vencidos
                VDiasVencidos = DameDiasVencidos(CDate(Format(Fecha.Text, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                '----- Calculo Recargos Normales
                VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                '----- Inserto Pagos en Buffer
                If VDiasVencidos > 0 Then
                   Sql = "INSERT INTO PagosPendientesBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                         "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", 0, " & _
                         D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, '*')"
                   SBUFFER.Execute (Sql)
                End If
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Calculo Pago
       Sql = "SELECT Sum(Importe) AS SImporte, Sum(Recargos) AS SRecargos FROM PagosPendientesBUFFER"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Despliego Recargos
          Pago.Caption = Format(Round(IIf(IsNull(D0!SImporte), 0, D0!SImporte) + _
                                IIf(IsNull(D0!SRecargos), 0, D0!SRecargos)), "$###,###,##0.00")
       Else
          '----- Se dejan Valores en CERO
          Pago.Caption = "$0.00"
       End If
       '*********************************
       '*                               *
       '*     L I Q U I D A C I O N     *
       '*                               *
       '*********************************
       SwESCAPE = False: VComisionesTOTAL = 0
       '----- Valido si la Boleta NO tiene ningún Pago
       If EsBoletaSinPagosFijos(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
          If DameDiasVencimientoPrimero(NoSucursalGLOBAL, Val(Campo(0).Text), Fecha.Text) <= DiasEnajenarGLOBAL Then
             SwESCAPE = True
             VComisionesTOTAL = Round(VPrestamo * (DameComisionTradicional(VCategoria, VPeriodo) / 100), 0)
          End If
       End If
       SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                 "Estatus = 'PE' " & _
                                                 "ORDER BY NoPago"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If SwESCAPE = False Then Primero = 1 Else Primero = 0
       VPagosTradicional = 0
       If Datavacio(D0, "") = False Then
          While Not D0.EOF
                '----- Cuento Cantidad de Pagos
                VPagosTradicional = VPagosTradicional + 1
                '----- Calculo Días Vencidos
                VDiasVencidos = DameDiasVencidos(CDate(Format(Fecha.Text, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                '----- Calculo Recargos Normales
                VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                '----- Verifico el Primer Pago por Realizar
                If Primero = 1 Then
                   If VDiasVencidos = 0 Then
                      '----- Forzo el Primer Vencimiento Pendiente
                      Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                            "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", 0, 0, 0, " & _
                            D0!SaldoInicial & "," & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT')"
                      SBUFFER.Execute (Sql)
                   Else
                      '----- Inserto Pago VENCIDO
                      Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                            "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", 0, " & _
                            D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT')"
                      SBUFFER.Execute (Sql)
                   End If
                   Primero = 0
                Else
                   If VDiasVencidos <> 0 Then
                      '----- Inserto Pago VENCIDO
                      If SwESCAPE = True Then
                         If VPagosTradicional = 1 Then
                            Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje) " & _
                                  "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, " & VDiasVencidos & ", " & VRecargos & ", 0, " & _
                                  D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC', " & D0!PAlmacenaje & ")"
                         Else
                            Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje) " & _
                                  "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, 0, 0, 0, " & _
                                  D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC', " & D0!PAlmacenaje & ")"
                         End If
                      Else
                         Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                               "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", 0, " & _
                               D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT')"
                      End If
                      SBUFFER.Execute (Sql)
                   Else
                      '----- Agrego Solo el Capital
                      Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje) " & _
                            "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, 0, 0, 0, " & _
                            D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC', " & D0!PAlmacenaje & ")"
                      SBUFFER.Execute (Sql)
                   End If
                End If
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Calculo Importe y Recargos
       Sql = "SELECT Sum(Importe) AS SImporte, Sum(Recargos) AS SRecargos FROM PagosRealizarBUFFER WHERE Abono = 'S'"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Despliego Recargos
          VLiquidacion = IIf(IsNull(D0!SImporte), 0, D0!SImporte) + _
                         IIf(IsNull(D0!SRecargos), 0, D0!SRecargos)
       Else
          '----- Se dejan Valores en CERO
          VLiquidacion = 0
       End If
       '----- Calculo solo Capital
       Sql = "SELECT Sum(Capital) as SCapital, Sum(Recargos) AS SRecargos, Sum(Almacenaje) AS SAlmacenaje FROM PagosRealizarBUFFER WHERE Abono = 'N'"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Se Suma Capital
          VLiquidacion = VLiquidacion + IIf(IsNull(D0!SCapital), 0, Round(D0!SCapital, 0)) + _
                                        IIf(IsNull(D0!SRecargos), 0, D0!SRecargos) + _
                                        IIf(IsNull(D0!SAlmacenaje), 0, D0!SAlmacenaje)
       End If
       Liquidacion.Caption = Format(Round(VLiquidacion + VComisionesTOTAL), "$###,###,##0.00")
    Else
       '----- Tradicional
       SBUFFER.Execute ("DELETE FROM PagosPendientesBUFFER")
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                         "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                         "Estatus = 'PE' " & _
                                                         "ORDER BY Refrendo"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          D0.MoveFirst
          While Not D0.EOF
                '----- Calculo Días Vencidos
                VDiasVencidos = DameDiasVencidos(CDate(Format(Fecha.Text, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                '----- Calculo Recargos Normales
                VRecargos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                '----- Inserto Refrendo en Buffer
                Sql = "INSERT INTO PagosPendientesBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, RecargosReales, Estatus, Capital, Interes, ReporteExtravio, MotivoRecargo, NoUsuarioRecargo, TipoRecargo) " & _
                      "VALUES(" & Val(Campo(0).Text) & ", " & D0!Refrendo & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!Interes & ", " & VDiasVencidos & ", " & VRecargos & ", 0, " & VRecargos & ", 'RE', " & D0!Capital & ", " & D0!Interes & ", 0, '*', 0, 0)"
                SBUFFER.Execute (Sql)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Calculo Pago y Liquidación
       Sql = "SELECT Sum(Capital) AS SCapital, Sum(Recargos) AS SRecargos, Sum(Interes) AS SInteres, Sum(DiasVencidos) AS SDias FROM PagosPendientesBUFFER"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Despliego Recargos
          Pago.Caption = Format(Round(IIf(IsNull(D0!SRecargos), 0, D0!SRecargos) + _
                                IIf(IsNull(D0!SInteres), 0, D0!SInteres)), "$###,###,##0.00")
          Liquidacion.Caption = Format(Round(IIf(IsNull(D0!SRecargos), 0, D0!SRecargos) + _
                                       IIf(IsNull(D0!SInteres), 0, D0!SInteres) + _
                                       IIf(IsNull(D0!SCapital), 0, D0!SCapital)), "$###,###,##0.00")
       Else
          '----- Se dejan Valores en CERO
          Pago.Caption = "$0.00"
          Liquidacion.Caption = "$0.00"
       End If
    End If
End Sub
Function DameComisionTradicional(C As Integer, P As Integer) As Integer
    '----- Cambio Interes para Autos
    If C = 4 Then
       '----- Defino Comisión según Días de Vencimiento
       Select Case P
              Case Is = 30
                   DameComisionTradicional = 10
              Case Is = 15
                   DameComisionTradicional = 6
              Case Is = 7
                   DameComisionTradicional = 5
       End Select
    Else
       '----- Defino Comisión según Días de Vencimiento
       Select Case P
              Case Is = 30
                   DameComisionTradicional = VComisionOriginal
              Case Is = 15
                   DameComisionTradicional = Val(Format(VComisionOriginal / 2, "0000.00"))
              Case Is = 7
                   DameComisionTradicional = Val(Format(VComisionOriginal / 4, "0000.00"))
       End Select
    End If
End Function

