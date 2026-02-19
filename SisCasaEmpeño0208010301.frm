VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBUtileriasAdjudicacionManual 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Adjudicación: Manual"
   ClientHeight    =   8700
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   10725
   Icon            =   "SisCasaEmpeño0208010301.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   8700
   ScaleWidth      =   10725
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FrameTipoPrestamo 
      Height          =   735
      Left            =   60
      TabIndex        =   35
      Top             =   7920
      Width           =   10635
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
         TabIndex        =   36
         Top             =   240
         Width           =   9555
      End
   End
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
         Left            =   4380
         TabIndex        =   7
         Top             =   300
         Width           =   6075
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha de Adjudicación:"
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
      Height          =   6195
      Left            =   60
      TabIndex        =   2
      Top             =   1740
      Width           =   10635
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
         Height          =   1155
         Left            =   1200
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   1
         Top             =   2040
         Width           =   9315
      End
      Begin MSDataGridLib.DataGrid DPagos 
         Bindings        =   "SisCasaEmpeño0208010301.frx":030A
         Height          =   2775
         Left            =   120
         TabIndex        =   30
         Top             =   3300
         Width           =   10395
         _ExtentX        =   18336
         _ExtentY        =   4895
         _Version        =   393216
         AllowUpdate     =   0   'False
         BackColor       =   16777215
         ForeColor       =   0
         HeadLines       =   1
         RowHeight       =   15
         FormatLocked    =   -1  'True
         BeginProperty HeadFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ColumnCount     =   7
         BeginProperty Column00 
            DataField       =   "NoPago"
            Caption         =   "Pago"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "DFechaVencimiento"
            Caption         =   "Fecha Vence"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "PagoFijo"
            Caption         =   "Pago por Realizar"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "DFechaPago"
            Caption         =   "Fecha Pago"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column04 
            DataField       =   "PagoRealizado"
            Caption         =   "Pago Realizado"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   2
            EndProperty
         EndProperty
         BeginProperty Column05 
            DataField       =   "DiasVencidos"
            Caption         =   "Días Ven."
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column06 
            DataField       =   "Usuario"
            Caption         =   "Usuario"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   ""
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            ScrollBars      =   2
            AllowRowSizing  =   0   'False
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   989.858
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1365.165
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1454.74
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1289.764
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1409.953
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   915.024
            EndProperty
            BeginProperty Column06 
               Locked          =   -1  'True
               ColumnWidth     =   2385.071
            EndProperty
         EndProperty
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
         Left            =   6900
         TabIndex        =   31
         Top             =   1320
         Width           =   3615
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
         Left            =   1200
         TabIndex        =   26
         Top             =   1680
         Width           =   2355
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
         Left            =   4380
         TabIndex        =   25
         Top             =   1680
         Width           =   2535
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
         TabIndex        =   23
         Top             =   1320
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
         TabIndex        =   21
         Top             =   960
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
         Top             =   240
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
         Left            =   6900
         TabIndex        =   19
         Top             =   960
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
         Left            =   8760
         TabIndex        =   18
         Top             =   960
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
         Left            =   1200
         TabIndex        =   17
         Top             =   1320
         Width           =   1395
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   7620
         TabIndex        =   16
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   15
         Top             =   1380
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número de Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5460
         TabIndex        =   14
         Top             =   1020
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
         Left            =   1200
         TabIndex        =   12
         Top             =   960
         Width           =   1395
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
         Left            =   1200
         TabIndex        =   10
         Top             =   600
         Width           =   9315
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
         Left            =   1200
         TabIndex        =   8
         Top             =   240
         Width           =   7995
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   9
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   11
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   13
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   2760
         TabIndex        =   22
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2760
         TabIndex        =   24
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Boleta:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   27
         Top             =   1740
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   9
         Left            =   3660
         TabIndex        =   28
         Top             =   1740
         Width           =   1695
      End
      Begin VB.Label Label9 
         Caption         =   "Categoría:"
         Height          =   195
         Index           =   10
         Left            =   5460
         TabIndex        =   32
         Top             =   1380
         Width           =   1335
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
         Left            =   8280
         TabIndex        =   33
         Top             =   1680
         Width           =   795
      End
      Begin VB.Label Label9 
         Caption         =   "Días Vencidos:"
         Height          =   195
         Index           =   6
         Left            =   7080
         TabIndex        =   34
         Top             =   1740
         Width           =   1695
      End
      Begin VB.Label LMotivo 
         Caption         =   "Descripción:"
         Height          =   195
         Left            =   120
         TabIndex        =   29
         Top             =   2100
         Width           =   2115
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
            Object.ToolTipText     =   "Adjudica Boleta"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos "
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   17
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9240
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   32
      ImageHeight     =   32
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   17
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":031E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":0BF8
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":0F12
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":122C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":1546
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":1860
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":1B7A
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":1E94
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":21AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":2A88
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":2DA2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":367C
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":3996
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":4270
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":4B4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":4F9C
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010301.frx":5876
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   9300
      Visible         =   0   'False
      Width           =   3135
      _ExtentX        =   5530
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "Data1"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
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
Attribute VB_Name = "MBUtileriasAdjudicacionManual"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasAdjudicacionManual
'   ARCHIVO     : SisCasaEmpeño0208010301.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: ADJUDICACION: MANUAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 06-NOV-2011
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VEstatusBoleta As String
Dim VDiasVencidos As Integer
Dim VUsuarioPago As String
Dim VFechaPago As String
Dim VPagoRealizado As Double
Dim VFechaVencimiento As String
Dim VFechaPlazo As String
Dim VFolioAdjudicacion As Long
Dim VClienteIdentificacion As String
Dim VTipoPrestamo As String
Dim VImporte As Double
Dim VAbonitos As Double
Dim FolioAbonito As Long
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
                LCategoria.Caption = DameNombreCategoria(D1!NoCategoria)
                LDescripcion.Text = DameDescripcionBoleta(NoSucursalGLOBAL, Val(Campo(0).Text))
                '----- Separo Letreros de Pagos y Tradicional
                If VTipoPrestamo = "PF" Then
                   '----- Pagos
                   LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                   LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                   DPagos.Columns(0).Caption = "Pago"
                Else
                   '----- Tradicional
                   LMeses.Caption = IIf(IsNull(D1!Periodo), 0, D1!Periodo & " DIAS")
                   LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodoTradicional(D1!Periodo))
                   LPagos.Caption = 1
                   DPagos.Columns(0).Caption = "Refrendo"
                End If
                '----- Selecciono Pagos
                SeleccionaPagos NoSucursalGLOBAL, Val(Campo(0).Text)
              Else
                MensajeError "El Número de la Boleta NO Existe": Campo(0).Text = "": Limpiar: Campo(0).SetFocus
                Exit Sub
              End If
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
              '----- Valido Días Vencidos de la Boleta
              If VTipoPrestamo = "PF" Then
                 VFechaVencimiento = DameFechaVencimientoAdjudicacionFijos(NoSucursalGLOBAL, Val(Campo(0).Text))
              Else
                 VFechaVencimiento = DameFechaVencimientoAdjudicacionTradicional(NoSucursalGLOBAL, Val(Campo(0).Text))
              End If
              VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd/mm/yyyy")))
              LDiasVencidos.Caption = VDiasVencidos
              If VDiasVencidos < DiasEnajenarGLOBAL Then
                 If Siono("La Boleta NO cumple las condiciones para Adjudicarla" & Salto & Salto & "Desea Continuar ? ") = False Then
                    Limpiar
                    Campo(0).SetFocus
                    Exit Sub
                 End If
              End If
              '----- Valido si la Boleta tiene Plazo
              VFechaPlazo = DameFechaPlazo(NoSucursalGLOBAL, Val(Campo(0).Text))
              If VFechaPlazo <> "N" Then
                 If CDate(VFechaPlazo) > CDate(Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd/mm/yyyy")) Then
                    Mensaje "La Boleta tiene un PLAZO que se vence hasta " & Format(VFechaPlazo, "dd-mmm-yyyy") & Salto & Salto & _
                            "La Adjudicación NO Procede"
                    Limpiar
                    Campo(0).SetFocus
                    Exit Sub
                 End If
              End If
              '----- Me Posiciono en Descripción
              Campo(0).Enabled = False
              Campo(0).BackColor = WHITE
              LDescripcion.Enabled = True
              DPagos.Enabled = True
              LDescripcion.SetFocus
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
    '----- Determino Fecha de Adjudicación
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Inicializo Valores
    Limpiar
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
                '----- Confirmar Adjudicación
                If Siono("Desea Confirmar la Adjudicación de esta Boleta ?") = True Then
                   Screen.MousePointer = 11
                   '----- Obtengo Folio de Adjudicación Siguiente
                   VFolioAdjudicacion = DameSiguienteFolioAdjudicacion(NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyy"), Format(FechaSISTEMA, "yyyymmdd"))
                   '----- Cambio Estatus a Boleta
                   Sql = "UPDATE SICAEBoletas SET Estatus = 'EN', " & _
                                                 "FechaEnajenacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                 "NoUsuarioEnajenacion = " & NoUsuarioGLOBAL & ", " & _
                                                 "FolioEnajenacion = " & VFolioAdjudicacion & " " & _
                                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                       "Folio = " & Val(Campo(0).Text)
                   SCONEXION.Execute (Sql)
                   '----- Cambio Estatus
                   If VTipoPrestamo = "PF" Then
                      '----- Cambio Estatus a Pagos
                      Sql = "UPDATE SICAEPagosFijos SET Estatus = 'EN' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                            "Estatus = 'PE'"
                   Else
                      '----- Cambio Estatus a Tradicional
                      Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'EN' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                    "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                    "Estatus = 'PE'"
                   End If
                   SCONEXION.Execute (Sql)
                   '----- Verifico si Boleta tiene Abonitos NO Aplicados
                   VAbonitos = DameAbonitos(NoSucursalGLOBAL, Val(Campo(0).Text))
                   If VAbonitos <> 0 Then
                      '----- Aplico ABONITO
                      FolioAbonito = DameFolioPagoAcumulado(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioAbonito & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 26, " & VAbonitos & ", " & VAbonitos & ", 0, '*', 0, 'A', " & NoUsuarioGLOBAL & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                      '----- Aplico ABONITO
                      AplicaABONITOSAdEx NoSucursalGLOBAL, Val(Campo(0).Text), "AD"
                   End If
                   '----- Actualizo Folio de Adjudicación
                   Set D0 = New ADODB.Recordset
                   Sql = "SELECT FolioAdjudicacion FROM SICAEFoliosAdjudicacion WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                     "Anio = " & Format(FechaSISTEMA, "yyyy") & " AND " & _
                                                                                     "FolioAdjudicacion = " & VFolioAdjudicacion
                   D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D0, "") = False Then
                      Sql = "UPDATE SICAEFoliosAdjudicacion SET NoUsuario = " & NoUsuarioGLOBAL & " WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                         "Anio = " & Right(FechaSISTEMA, 4)
                   Else
                      Sql = "INSERT INTO SICAEFoliosAdjudicacion(NoSucursal, Anio, FolioAdjudicacion, FechaAdjudicacion, FechaAlta, NoUsuario) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & Right(FechaSISTEMA, 4) & ", " & VFolioAdjudicacion & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & NoUsuarioGLOBAL & ")"
                   End If
                   SCONEXION.Execute (Sql)
                   '----- Boleta Adjudicada
                   Mensaje "Boleta Adjudicada con Exito"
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
           Case Is = 1  '----- Adjudicación Manual
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3 '----- Salir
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
    LBoleta.Caption = ""
    LEstatus.Caption = ""
    LDescripcion.Text = ""
    LCategoria.Caption = ""
    LDiasVencidos.Caption = ""
    DPagos.Columns(0).Caption = "Pago"
    Campo(0).Text = ""
    Campo(0).Enabled = True
    LDescripcion.Enabled = False
    DPagos.Enabled = False
    '----- Inicializo Pagos
    SBUFFER.Execute ("DELETE FROM PagosEnajenacionBUFFER")
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosEnajenacionBUFFER ORDER BY NoPago"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub SeleccionaPagos(S As Integer, F As Long)
    '----- Elimino BUFFER
    SBUFFER.Execute ("DELETE FROM PagosEnajenacionBUFFER")
    '----- Determino Tipo de Sistema
    If VTipoPrestamo = "PF" Then
       '********************************
       '*                              *
       '*     Cargo    P A G O S       *
       '*                              *
       '********************************
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                 "Folio = " & F & " " & _
                                                 "ORDER BY NoPago"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          D0.MoveFirst
          While Not D0.EOF
                '----- Calculo Días Vencidos
                VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                '----- Obtengo Datos del Pago
                VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
                DamePagoRealizado S, F, D0!NoPago
                '----- Inserto Pagos en Buffer
                Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, PagoFijo, DFechaPago, PagoRealizado, DiasVencidos, Usuario) " & _
                      "VALUES(" & D0!NoPago & ", '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", '" & VFechaPago & "', " & VPagoRealizado & ", " & IIf(VPagoRealizado <> 0, 0, VDiasVencidos) & ", '" & VUsuarioPago & "')"
                SBUFFER.Execute (Sql)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Inserto Pago Cero (EMPEÑO)
       VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
       DamePagoRealizado S, F, 0
       '----- Inserto Pagos en Buffer
       Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, PagoFijo, DFechaPago, PagoRealizado, DiasVencidos, Usuario) " & _
             "VALUES(0, '" & LFechaBoleta.Caption & "', 0, '" & VFechaPago & "', " & VPagoRealizado & ", 0, '" & VUsuarioPago & "')"
       SBUFFER.Execute (Sql)
    Else
       '**************************************
       '*                                    *
       '*     Cargo Pagos de TRADICIONAL     *
       '*                                    *
       '**************************************
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & S & " AND " & _
                                                         "Folio = " & F & " " & _
                                                         "ORDER BY Refrendo"
       D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          D0.MoveFirst
          While Not D0.EOF
                '----- Calculo Días Vencidos
                VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                '----- Obtengo Datos del Pago
                VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
                DamePagoRealizado S, F, D0!Refrendo
                '----- Determino Pago por Realizar
                VImporte = 0
                Select Case D0!Estatus
                       Case Is = "RE"
                            VImporte = D0!Interes
                       Case Is = "AC"
                            VImporte = D0!Capital + D0!Interes
                       Case Is = "CF"
                            VImporte = D0!Capital + D0!Interes
                End Select
                '----- Inserto Pagos en Buffer
                Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, PagoFijo, DFechaPago, PagoRealizado, DiasVencidos, Usuario) " & _
                      "VALUES(" & D0!Refrendo & ", '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & VImporte & ", '" & VFechaPago & "', " & VPagoRealizado & ", " & IIf(VPagoRealizado <> 0, 0, VDiasVencidos) & ", '" & VUsuarioPago & "')"
                SBUFFER.Execute (Sql)
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Inserto Pago Cero (EMPEÑO)
       VFechaPago = "": VPagoRealizado = 0: VUsuarioPago = ""
       DamePagoRealizado S, F, 0
       '----- Inserto Pagos en Buffer
       Sql = "INSERT INTO PagosEnajenacionBUFFER(NoPago, DFechaVencimiento, PagoFijo, DFechaPago, PagoRealizado, DiasVencidos, Usuario) " & _
             "VALUES(0, '" & LFechaBoleta.Caption & "', " & Val(StripString(LPrestamo.Caption)) & ", '" & VFechaPago & "', " & VPagoRealizado & ", 0, '" & VUsuarioPago & "')"
       SBUFFER.Execute (Sql)
    End If
    '----- Selecciono Pagos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosEnajenacionBUFFER ORDER BY NoPago"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub DamePagoRealizado(S As Integer, F As Long, P As Integer)
    '----- Cargo Pagos
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                   "Folio = " & F & " AND " & _
                                                   "NoPago = " & P & " AND " & _
                                                   "Estatus = 'A'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       VPagoRealizado = IIf(IsNull(D1!Importe), 0, D1!Importe)
       VFechaPago = IIf(IsNull(D1!FechaMovimiento), "", Format(Mid(D1!FechaMovimiento, 7, 2) + "/" + Mid(D1!FechaMovimiento, 5, 2) + "/" + Mid(D1!FechaMovimiento, 1, 4), "dd-mmm-yyyy"))
       VUsuarioPago = IIf(IsNull(D1!NoUsuario), "", DameUsuario(D1!NoUsuario))
    End If
End Sub
