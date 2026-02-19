VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form MBUtileriasAdjudicacionRecuperacion 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Adjudicación: Recuperación"
   ClientHeight    =   8700
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10725
   Icon            =   "SisCasaEmpeño0208010304.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Picture         =   "SisCasaEmpeño0208010304.frx":030A
   ScaleHeight     =   8700
   ScaleWidth      =   10725
   StartUpPosition =   2  'CenterScreen
   Begin VB.Frame FFolio 
      Height          =   855
      Left            =   60
      TabIndex        =   3
      Top             =   900
      Width           =   10635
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
         Left            =   4500
         TabIndex        =   7
         Top             =   300
         Width           =   5955
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Recuperación:"
         Height          =   195
         Left            =   2640
         TabIndex        =   5
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio Boleta:"
         Height          =   195
         Left            =   180
         TabIndex        =   4
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   6855
      Left            =   60
      TabIndex        =   2
      Top             =   1800
      Width           =   10635
      Begin VB.Frame FrameTipoPrestamo 
         Height          =   735
         Left            =   180
         TabIndex        =   41
         Top             =   180
         Width           =   10275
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
            Left            =   660
            TabIndex        =   42
            Top             =   240
            Width           =   9375
         End
      End
      Begin VB.TextBox LDescripcion 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   735
         Left            =   1440
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         TabStop         =   0   'False
         Top             =   2880
         Width           =   9075
      End
      Begin VB.Label LFechaVencimiento 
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
         Left            =   6540
         TabIndex        =   47
         Top             =   4620
         Width           =   1635
      End
      Begin VB.Label TBonificacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1740
         TabIndex        =   45
         Top             =   6060
         Width           =   1815
      End
      Begin VB.Label TPenalizacion 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1740
         TabIndex        =   43
         Top             =   5700
         Width           =   1815
      End
      Begin VB.Label Label14 
         Alignment       =   2  'Center
         Caption         =   "D a t o s    d e    L i q u i d a c i ó n"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   17.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   360
         TabIndex        =   40
         Top             =   3840
         Width           =   9975
      End
      Begin VB.Label TComision 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1740
         TabIndex        =   38
         Top             =   4980
         Width           =   1815
      End
      Begin VB.Shape Shape1 
         BorderWidth     =   2
         Height          =   555
         Left            =   180
         Shape           =   4  'Rounded Rectangle
         Top             =   3780
         Width           =   10275
      End
      Begin VB.Label TTotal 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1740
         TabIndex        =   37
         Top             =   6420
         Width           =   1815
      End
      Begin VB.Label TRecargos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1740
         TabIndex        =   36
         Top             =   5340
         Width           =   1815
      End
      Begin VB.Label TCapital 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   11.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   1740
         TabIndex        =   35
         Top             =   4620
         Width           =   1815
      End
      Begin VB.Label Label8 
         Caption         =   "Importe Total:"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   34
         Top             =   6480
         Width           =   1875
      End
      Begin VB.Label Label7 
         Caption         =   "Recargos:"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   33
         Top             =   5400
         Width           =   1815
      End
      Begin VB.Label Label4 
         Caption         =   "Capital:"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   300
         TabIndex        =   32
         Top             =   4680
         Width           =   1755
      End
      Begin VB.Label LTotal 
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
         Left            =   1440
         TabIndex        =   30
         Top             =   2520
         Width           =   1755
      End
      Begin VB.Label LComision 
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
         Left            =   1440
         TabIndex        =   28
         Top             =   2160
         Width           =   1755
      End
      Begin VB.Label LCategoria 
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
         Left            =   4800
         TabIndex        =   26
         Top             =   2160
         Width           =   5715
      End
      Begin VB.Label LMotivo 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   120
         TabIndex        =   25
         Top             =   2940
         Width           =   2115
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
         Left            =   6720
         TabIndex        =   23
         Top             =   2520
         Width           =   1935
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
         Left            =   1440
         TabIndex        =   21
         Top             =   1800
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
         Left            =   9240
         TabIndex        =   20
         Top             =   1080
         Width           =   1275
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
         Left            =   4800
         TabIndex        =   19
         Top             =   1800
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
         Left            =   6720
         TabIndex        =   18
         Top             =   1800
         Width           =   1935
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
         Left            =   9360
         TabIndex        =   17
         Top             =   1800
         Width           =   1155
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5580
         TabIndex        =   16
         Top             =   1860
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   8820
         TabIndex        =   15
         Top             =   1860
         Width           =   1275
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   3360
         TabIndex        =   14
         Top             =   1860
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
         Left            =   4800
         TabIndex        =   12
         Top             =   2520
         Width           =   1155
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
         Left            =   1440
         TabIndex        =   10
         Top             =   1440
         Width           =   9075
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
         Left            =   1440
         TabIndex        =   8
         Top             =   1080
         Width           =   7755
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   1140
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   1500
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   3360
         TabIndex        =   13
         Top             =   2580
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   22
         Top             =   1860
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   6060
         TabIndex        =   24
         Top             =   2580
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Categoría:"
         Height          =   195
         Index           =   10
         Left            =   3360
         TabIndex        =   27
         Top             =   2220
         Width           =   1755
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión:"
         Height          =   195
         Index           =   6
         Left            =   120
         TabIndex        =   29
         Top             =   2220
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   31
         Top             =   2580
         Width           =   1875
      End
      Begin VB.Label Label16 
         Caption         =   "Penalización:"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   300
         TabIndex        =   44
         Top             =   5760
         Width           =   1635
      End
      Begin VB.Label Label3 
         Caption         =   "Comisión:"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   195
         Left            =   300
         TabIndex        =   39
         Top             =   5040
         Width           =   1755
      End
      Begin VB.Label Label6 
         Caption         =   "Bonificaciones:"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   300
         TabIndex        =   46
         Top             =   6120
         Width           =   1635
      End
      Begin VB.Label LDiasVencidos 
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
         Left            =   6540
         TabIndex        =   49
         Top             =   4980
         Width           =   675
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha de Ultimo Vencimiento:"
         Height          =   195
         Index           =   14
         Left            =   4320
         TabIndex        =   48
         Top             =   4680
         Width           =   2535
      End
      Begin VB.Label Label9 
         Caption         =   "Días Vencidos:"
         Height          =   195
         Index           =   13
         Left            =   5340
         TabIndex        =   50
         Top             =   5040
         Width           =   1575
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   6
      Top             =   0
      Width           =   10725
      _ExtentX        =   18918
      _ExtentY        =   1588
      ButtonWidth     =   3122
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   3
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "       F6 Confirmar       "
            Object.ToolTipText     =   "Recuperación de Boletas Enajenadas"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos "
            ImageIndex      =   18
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   19
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   8940
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":0F4C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":1826
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":1B40
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":1E5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":2174
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":248E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":27A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":2AC2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":2DDC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":36B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":39D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":42AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":45C4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":4E9E
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":5778
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":6052
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":636C
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":67BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010304.frx":7098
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
Attribute VB_Name = "MBUtileriasAdjudicacionRecuperacion"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasAdjudicacionRecuperacion
'   ARCHIVO     : SisCasaEmpeño0208010304.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: ADJUDICACION: RECUPERACION
'   FECHA INICIO: 27-FEB-2011
'   FECHA U.MOD.: 14-SEP-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VDiasVencidos As Integer
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
Dim VRecargos As Double
Dim VBonificaciones As Double
Dim VPenalizacion As Double
Dim VLiquidacion As Double
Dim VAbonitos As Double
Dim VPrestamoPF As Double
Dim VComisionPF As Double
Dim VBonificacionPF As Double
Dim VPrestamoTR As Double
Dim VComisionTR As Double
Dim VBonificacionTR As Double
Dim VPrestamoCOM As Double
Dim VComisionCOM As Double
Dim VBonificacionCOM As Double
Dim FolioRecuperacion As Long
Dim VTipoRecuperacion As Integer
Dim VCategoria As Integer
Dim FolioSiguiente As Long
Dim VVSubTotal As Double
Dim VVIva As Double
Dim VFechaVencimiento As String
Dim VCapitalCobrado As Double
Dim VInteresCobrado As Double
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
             '----- Verifico si la Boleta ya fue Recuperada
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletasRecuperadas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                               "Estatus = 'A'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             '----- Cargo Datos de la Boleta
             If Datavacio(D1, "") = False Then
                Mensaje "Número de Boleta YA fue Recuperada"
                Limpiar
                Campo(0).SetFocus
                Exit Sub
             End If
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
                VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
                '----- Valido si la Boleta esta ADJUDICADA
                If VEstatusBoleta <> "EN" Then
                   Mensaje "La Boleta debe de estar Adjudicada" & Salto & _
                           "Recuperación de Boleta NO Procede"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Despliego valores de la Boleta
                If VTipoPrestamo = "TR" Then LTipoPrestamo.Caption = "Préstamo  T R A D I C I O N A L" Else LTipoPrestamo.Caption = "Préstamo en  P A G O S"
                LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
                LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                LComision.Caption = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
                LTotal.Caption = Format(Val(StripString(LPrestamo.Caption)) + Val(StripString(LComision.Caption)), "$##,###,##0.00")
                LCategoria.Caption = DameNombreCategoria(D1!NoCategoria)
                LDescripcion.Text = DameDescripcionBoleta(NoSucursalGLOBAL, Val(Campo(0).Text))
                '----- Separo Letreros de Pagos y Tradicional
                If VTipoPrestamo = "PF" Then
                   '----- Pagos
                   LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                   LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                   VFechaVencimiento = DameFechaVencimientoPagoFijoAdjudicado(NoSucursalGLOBAL, D1!Folio)
                   LFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
                Else
                   '----- Tradicional
                   LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                   VFechaVencimiento = DameFechaVencimientoPagoTradicionalAdjudicado(NoSucursalGLOBAL, D1!Folio)
                   LFechaVencimiento.Caption = Format(VFechaVencimiento, "dd-mmm-yyyy")
                End If
                '----- Calculo Días Vencidos a Cobrar de Recargos
                VDiasVencidos = CDate(FechaSISTEMA) - CDate(VFechaVencimiento)
                LDiasVencidos.Caption = VDiasVencidos
                '----- Inicializo Valores
                VPrestamoPF = 0: VPrestamoTR = 0: VPrestamoCOM = 0
                VComisionPF = 0: VComisionTR = 0: VComisionCOM = 0
                VBonificacionPF = 0: VBonificacionTR = 0: VBonificacionCOM = 0
                VLiquidacion = 0: VRecargos = 0: VPenalizacion = 0
                '----- Calculo Datos de Liquidación
                VBonificaciones = 0: VAbonitos = 0: VInteresCobrado = 0: VCapitalCobrado = 0
                If VTipoPrestamo = "PF" Then
                   '----- Obtengo Capital Cobrado
                   InteresPASO = 0: ImportePASO = 0: AjustePASO = 0
                   VCapitalCobrado = DameCapitalCobradoPT(NoSucursalGLOBAL, D1!Folio)
                   '----- Obtengo Interes Cobrado
                   VInteresCobrado = InteresPASO
                   VBonificaciones = VCapitalCobrado + VInteresCobrado
                   VPenalizacion = DamePenalizacionPagos(NoSucursalGLOBAL, D1!Folio)
                End If
                '----- Obtengo ABONITOS Aplicados en EXTEMPORANEAS
                VAbonitos = DameAbonitosAplicadosExtemporaneos(NoSucursalGLOBAL, D1!Folio)
                '----- Sumarizo por Tipo de Sistema de PRESTAMO
                If VTipoPrestamo = "PF" Then
                   '----- P A G O S
                   VPrestamoPF = D1!Prestamo
                   VComisionPF = D1!Interes
                   VBonificacionPF = VBonificaciones + VAbonitos
                End If
                If VTipoPrestamo = "TR" And D1!Periodo <> 1 Then
                   '----- T R A D I C I O N A L
                   VPrestamoTR = D1!Prestamo
                   VComisionTR = D1!Interes
                   VBonificacionTR = VBonificaciones + VAbonitos
                End If
                If VTipoPrestamo = "TR" And D1!Periodo = 1 Then
                   '----- C O M P R A S
                   VPrestamoCOM = D1!Prestmo
                   VComisionCOM = D1!Interes
                   VBonificacionCOM = VBonificaciones + VAbonitos
                End If
                '----- Despliego Datos de Liquidación Extemporánea
                TCapital.Caption = Format(VPrestamoPF + VPrestamoTR + VPrestamoCOM, "$###,###,##0.00")
                TComision.Caption = Format(VComisionPF + VComisionTR + VComisionCOM, "$###,###,##0.00")
                TBonificacion.Caption = Format(VBonificacionPF + VBonificacionTR + VBonificacionCOM, "$###,###,##0.00")
                TPenalizacion.Caption = Format(VPenalizacion, "$###,###,##0.00")
                VLiquidacion = Val(Format(Val(Format(TCapital.Caption, "00000000000000.00")) + _
                                          Val(Format(TComision.Caption, "00000000000000.00")) - _
                                          Val(Format(TBonificacion.Caption, "00000000000000.00")), "00000000000000.00"))
                VRecargos = DameTotalRecargos(VLiquidacion, VDiasVencidos)
                TRecargos.Caption = Format(VRecargos, "$###,###,##0.00")
                TTotal.Caption = Format(Val(Format(TCapital.Caption, "00000000000000.00")) + _
                                        Val(Format(TComision.Caption, "00000000000000.00")) + _
                                        Val(Format(TPenalizacion.Caption, "00000000000000.00")) + _
                                        Val(Format(TRecargos.Caption, "00000000000000.00")) - _
                                        Val(Format(TBonificacion.Caption, "00000000000000.00")), "$###,###,##0.00")
                '----- Habilito Motivo de Cancelación de Pago
                Campo(0).Enabled = False
                LDescripcion.Enabled = True
                Campo(0).BackColor = WHITE
                Exit Sub
              Else
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                Exit Sub
              End If
              '----- Me Posiciono en Tipo de Recuperación
              Campo(0).Enabled = False
              LDescripcion.Enabled = True
              Exit Sub
          Else
              Campo(0).SetFocus
          End If
       End If
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Form_Load()
    '----- Inicializo Datos de Pagos
    SBUFFER.Execute ("DELETE FROM RecuperacionBoletasBUFFER")
    '----- Determino Fecha de Adjudicación
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Inicializo Valores
    Limpiar
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
End Sub
Private Sub LDescripcion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub LDescripcion_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Verifico si se tecleo el Folio de la Boleta
                If Val(Campo(0).Text) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico si se tecleo el Folio de la Boleta por medio del Cliente
                If Len(Trim(LCliente.Caption)) = 0 Then
                   MensajeError "Favor de Teclear el Número de Folio de la Boleta"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Recuperación de Boleta Adjudicada
                If Siono("Desea Confirmar la Recuperación de esta Boleta Adjudicada ?") = True Then
                   '----- Pido Autorización para la Recuperación de la Boleta
                   SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                   SWAutorizado = False
                   NoUsuarioAutorizoGLOBAL = 0
                   MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Recuperación de Boletas"
                   MBCapturaUsuario.Show 1
                   DoEvents
                   If SWAutorizado = False Then
                      Mensaje "Usted NO tiene permiso para Recuperar Boletas Adjudicadas"
                      Exit Sub
                   End If
                   Screen.MousePointer = 11
                   '----- Determino Tipo de Recargo
                   TipoRecargoGLOBAL = 0
                   '----- Determino Tipo de Recuperacion
                   VTipoRecuperacion = 1
                   '----- Guardo Datos de la Recuperación de Boletas Adjudicadas
                   FolioRecuperacion = DameFolioBoletaRecuperada(NoSucursalGLOBAL)
                   Sql = "INSERT INTO SICAEBoletasRecuperadas(NoSucursal, FolioRecuperacion, FechaRecuperacion, FolioBoleta, PrestamoOriginal, ComisionOriginal, Capital, SubTotalComision, IvaComision, Recargos, ImportePagado, ImporteRecibido, AbonoCapital, TipoPrestamo, TipoRecargos, TipoRecuperacion, NoUsuario, Estatus, FolioNuevoPrestamo, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraRecuperacion, Penalizacion) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & FolioRecuperacion & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", " & Val(Format(LPrestamo.Caption, "00000000000000.00")) & ", " & Val(Format(LComision.Caption, "00000000000000.00")) & ", " & Val(Format(TCapital.Caption, "00000000000000.00")) & ", " & Val(Format(TComision.Caption, "00000000000000.00")) & ", " & Val(Format(TBonificacion.Caption, "00000000000000.00")) & ", " & _
                         Val(Format(TRecargos.Caption, "00000000000000.00")) & ", 0, 0, 0, '" & VTipoPrestamo & "', " & TipoRecargoGLOBAL & ", " & VTipoRecuperacion & ", " & NumeroCAJA & ", 'A', " & FolioSiguiente & ", 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "', " & Val(Format(TPenalizacion.Caption, "00000000000000.00")) & ")"
                   SCONEXION.Execute (Sql)
                   '----- Imprimo Ticket de Boleta Recuperada
                   If ConTICKET = "SI" Then
                      ImprimeTicketRecuperacion FolioRecuperacion
                   End If
                   Screen.MousePointer = 0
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
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Recuperación de Boletas Adjudicadas
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
                Opciones_Click 3
    End Select
End Sub
Private Sub Limpiar()
    '----- Inicializo Datos de Pagos
    SBUFFER.Execute ("DELETE FROM RecuperacionBoletasBUFFER")
    '----- Limpiar Campos
    Toolbar1.Buttons(1).Enabled = True
    Opciones(1).Enabled = True
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LFechaBoleta.Caption = ""
    LDescripcion.Text = ""
    LCategoria.Caption = ""
    LTipoPrestamo.Caption = ""
    LComision.Caption = ""
    LTotal.Caption = ""
    LFechaVencimiento.Caption = ""
    LDiasVencidos.Caption = ""
    Campo(0).Text = ""
    TCapital.Caption = "$0.00"
    TComision.Caption = "$0.00"
    TRecargos.Caption = "$0.00"
    TPenalizacion.Caption = "$0.00"
    TBonificacion.Caption = "$0.00"
    TTotal.Caption = "$0.00"
    Campo(0).Enabled = True
    LDescripcion.Enabled = False
End Sub
Private Sub ImprimeTicketRecuperacion(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    '----- Determino Fuentes y Tipos
    Printer.FontName = "Courier New"
    Printer.FontSize = 14
    Printer.FontBold = True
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
    Printer.Print " " + AjustaCentro("RECUPERACION", 20)
    Printer.Print " " + AjustaCentro("ADJUDICADA", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("FOLIO " & F, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontBold = False: Printer.FontSize = 10
    Printer.Print " C L I E N T E: " & LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " NO. BOLETA: " + AjustaDer(Val(Campo(0).Text), 14)
    Printer.Print " "
    Printer.Print " CAPITAL     :" + AjustaDer(TCapital.Caption, 14)
    Printer.Print " COMISION    :" + AjustaDer(TComision.Caption, 14)
    Printer.Print " RECARGOS    :" + AjustaDer(TRecargos.Caption, 14)
    Printer.Print " PENALIZACION:" + AjustaDer(TPenalizacion.Caption, 14)
    Printer.Print " BONIFICACION:" + AjustaDer(TBonificacion.Caption, 14)
    Printer.Print " TOTAL       :" + AjustaDer(TTotal.Caption, 14)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("ENTREGADO POR", 30)
    Printer.Print " " + AjustaCentro(UsuarioGLOBAL, 30)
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
