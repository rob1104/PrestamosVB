VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form MBUtileriasAdjudicacionExtemporaneas 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Utilerías: Adjudicación: Extemporáneas"
   ClientHeight    =   9270
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12465
   Icon            =   "SisCasaEmpeño0208010307.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9270
   ScaleWidth      =   12465
   StartUpPosition =   1  'CenterOwner
   Begin VB.PictureBox Proceso 
      BackColor       =   &H00FFFFFF&
      Height          =   1515
      Left            =   4020
      ScaleHeight     =   1455
      ScaleWidth      =   4335
      TabIndex        =   21
      Top             =   9660
      Visible         =   0   'False
      Width           =   4395
      Begin VB.PictureBox Avance 
         AutoRedraw      =   -1  'True
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         ScaleHeight     =   315
         ScaleWidth      =   4035
         TabIndex        =   24
         TabStop         =   0   'False
         Top             =   900
         Width           =   4095
      End
      Begin VB.Label Titulo 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         Caption         =   "Liquidando Boletas, espere un Momento por favor !!!!"
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   615
         Left            =   120
         TabIndex        =   22
         Top             =   120
         Width           =   4095
      End
   End
   Begin VB.Frame FFolio 
      Height          =   1155
      Left            =   60
      TabIndex        =   10
      Top             =   900
      Width           =   12375
      Begin VB.CommandButton Desmarcar 
         Height          =   375
         Left            =   11820
         Picture         =   "SisCasaEmpeño0208010307.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   6
         TabStop         =   0   'False
         ToolTipText     =   "Deseleccionar todas las Boletas"
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton Marcar 
         Height          =   375
         Left            =   11400
         Picture         =   "SisCasaEmpeño0208010307.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   5
         TabStop         =   0   'False
         ToolTipText     =   "Seleccionar todas las Boletas"
         Top             =   660
         Width           =   375
      End
      Begin VB.CommandButton CatFechas 
         Height          =   315
         Index           =   0
         Left            =   6900
         Picture         =   "SisCasaEmpeño0208010307.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   4
         TabStop         =   0   'False
         ToolTipText     =   "Muestra Calendario"
         Top             =   660
         Width           =   315
      End
      Begin VB.ComboBox TipoSistema 
         Height          =   315
         Left            =   1680
         TabIndex        =   2
         Top             =   660
         Width           =   2055
      End
      Begin VB.ComboBox Categoria 
         Height          =   315
         Left            =   3180
         TabIndex        =   1
         Top             =   300
         Width           =   3315
      End
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         Height          =   315
         Index           =   0
         Left            =   1680
         TabIndex        =   0
         Top             =   300
         Width           =   435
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
         Index           =   0
         Left            =   5640
         TabIndex        =   3
         Top             =   660
         Width           =   1155
         _ExtentX        =   2037
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Format          =   "dd/mm/yyyy"
         Mask            =   "##/##/####"
         PromptChar      =   "_"
      End
      Begin VB.Label LFecha 
         Caption         =   "Fecha de Ultimo Pago:"
         Height          =   195
         Index           =   1
         Left            =   3900
         TabIndex        =   25
         Top             =   720
         Width           =   1995
      End
      Begin VB.Label Label5 
         Caption         =   "Tipo de Sistema:"
         Height          =   195
         Left            =   180
         TabIndex        =   23
         Top             =   720
         Width           =   1515
      End
      Begin VB.Label Label4 
         Caption         =   "Categoría:"
         Height          =   195
         Left            =   2280
         TabIndex        =   15
         Top             =   360
         Width           =   1515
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
         Left            =   7260
         TabIndex        =   14
         Top             =   300
         Width           =   4935
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha:"
         Height          =   195
         Left            =   6660
         TabIndex        =   12
         Top             =   360
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Días para Liquidar:"
         Height          =   195
         Left            =   180
         TabIndex        =   11
         Top             =   360
         Width           =   1755
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   7155
      Left            =   60
      TabIndex        =   9
      Top             =   2100
      Width           =   12375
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
         Height          =   2115
         Left            =   120
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   8
         Top             =   4920
         Width           =   12135
      End
      Begin MSDataGridLib.DataGrid DFolios 
         Bindings        =   "SisCasaEmpeño0208010307.frx":0C28
         Height          =   4035
         Left            =   120
         TabIndex        =   7
         Top             =   240
         Width           =   12135
         _ExtentX        =   21405
         _ExtentY        =   7117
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
         ColumnCount     =   10
         BeginProperty Column00 
            DataField       =   "Folio"
            Caption         =   "Folio"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column01 
            DataField       =   "DCliente"
            Caption         =   "Cliente"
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
            DataField       =   "Prestamo"
            Caption         =   "Préstamo"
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
            DataField       =   "Interes"
            Caption         =   "Comisión"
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
         BeginProperty Column04 
            DataField       =   "Total"
            Caption         =   "Total"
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
            DataField       =   "Periodo"
            Caption         =   "Per"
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
         BeginProperty Column06 
            DataField       =   "DFechaVencimiento"
            Caption         =   "Fec. Vence."
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   """$""#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column07 
            DataField       =   "DiasVencidos"
            Caption         =   "Días Ven."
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
         BeginProperty Column08 
            DataField       =   "Marca"
            Caption         =   "Marca"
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
         BeginProperty Column09 
            DataField       =   "FechaUltimoPago"
            Caption         =   "F. Ultimo Pago"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "hh:mm:ss AMPM"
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
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   794.835
            EndProperty
            BeginProperty Column01 
               Locked          =   -1  'True
               ColumnWidth     =   3165.166
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1184.882
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1275.024
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1094.74
            EndProperty
            BeginProperty Column05 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   374.74
            EndProperty
            BeginProperty Column06 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1184.882
            EndProperty
            BeginProperty Column07 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   810.142
            EndProperty
            BeginProperty Column08 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   540.284
            EndProperty
            BeginProperty Column09 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1124.787
            EndProperty
         EndProperty
      End
      Begin VB.Label TotalBoletas 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   6540
         TabIndex        =   19
         Top             =   4380
         Width           =   1215
      End
      Begin VB.Label Total 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial Rounded MT Bold"
            Size            =   15.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   435
         Left            =   9780
         TabIndex        =   17
         Top             =   4380
         Width           =   2475
      End
      Begin VB.Label Label3 
         Caption         =   "Descripción de la Boleta:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   120
         TabIndex        =   16
         Top             =   4440
         Width           =   3315
      End
      Begin VB.Label Label6 
         Caption         =   "Total a Liquidar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   7920
         TabIndex        =   18
         Top             =   4500
         Width           =   2535
      End
      Begin VB.Label Label7 
         Caption         =   "Total Boletas:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   4980
         TabIndex        =   20
         Top             =   4500
         Width           =   1935
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   900
      Left            =   0
      TabIndex        =   13
      Top             =   0
      Width           =   12465
      _ExtentX        =   21987
      _ExtentY        =   1588
      ButtonWidth     =   3757
      ButtonHeight    =   1429
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "   F6 Cargar Boletas   "
            Object.ToolTipText     =   "Cargar Boletas Vencidas"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "      F7 Liquidar Boletas      "
            Object.ToolTipText     =   "Liquidacioón de Boletas Extemporáneas"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F8 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos "
            ImageIndex      =   17
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   18
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   180
      Top             =   9540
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
            Picture         =   "SisCasaEmpeño0208010307.frx":0C3C
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":1516
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":1830
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":1B4A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":1E64
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":217E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":2498
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":27B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":2ACC
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":33A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":36C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":3F9A
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":42B4
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":4B8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":5468
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":5782
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":5BD4
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":64AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0208010307.frx":67C8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   9600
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
         Caption         =   "Cargar Boletas"
         Index           =   1
         Shortcut        =   {F6}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Liquidar Boletas"
         Index           =   2
         Shortcut        =   {F7}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Limpiar Datos"
         Index           =   3
         Shortcut        =   {F8}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   4
         Shortcut        =   {F9}
      End
   End
End
Attribute VB_Name = "MBUtileriasAdjudicacionExtemporaneas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBUtileriasAdjudicacionExtemporaneas
'   ARCHIVO     : SisCasaEmpeño0208010307.frm
'   FUNCION     : OPCIONES: BOLETAS: UTILERIAS: ADJUDICACION: EXTEMPORANEAS
'   FECHA INICIO: 15-ABR-2011
'   FECHA U.MOD.: 06-MAY-2012
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasEnajenar As Integer
Dim VDiasVencidos As Integer
Dim VDiasPlazo As Integer
Dim VFechaVencimiento As String
Dim VFechaPlazo As String
Dim VDescripcion As String
Dim VCliente As String
Dim VFolio As Long
Dim VPlazo As String
Dim VValores(30) As Double
Dim DValores(30) As String
Dim IndicePARAMETRO As Integer
Dim VFechaUltimoPago As String
Dim VTipoPrestamo As String
Dim VCategoria As String
Dim VImporte As Double
Dim VTipoMovimiento As Integer
Dim VTipoRecargo As Integer
Dim VUltimoRefrendo As Integer
Dim Primero As Integer
Dim VPagosTradicional As Long
Dim VRecargos As Double
Dim VRecargosCorridos As Double
Dim VPCapital As Double
Dim VPComision As Double
Dim VGastoORO As Double
Dim VGastoAPARATOS As Double
Dim VAbonitosORO As Double
Dim VAbonitosAPARATOS As Double
Dim FolioGastoSiguiente As Double
Dim VBonificaciones As Double
Dim VPrestamoPF As Double
Dim VComisionPF As Double
Dim VBonificacionPF As Double
Dim VPrestamoTR As Double
Dim VComisionTR As Double
Dim VBonificacionTR As Double
Dim VPrestamoCOM As Double
Dim VComisionCOM As Double
Dim VBonificacionCOM As Double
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
       Sendkeys "{Tab}"
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub Categoria_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub Categoria_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub CatFechas_Click(Index As Integer)
    '----- Captura de Fecha por medio de Calendario
    FechaPASO = Fecha(Index).Text
    MBCapturaFecha.Show 1
    If Vacio(FechaPASO) = "S" Then
       Fecha(Index).SetFocus
       Exit Sub
    End If
    Fecha(Index).Text = FechaPASO
    Fecha(Index).SetFocus
    Sendkeys "{Tab}"
End Sub
Private Sub Desmarcar_Click()
    '----- Desmarca Todas las Boletas
    If Datavacio(Data1.Recordset, "") = False Then
       SBUFFER.Execute ("UPDATE EnajenacionAutomaticaBUFFER SET Marca = 'N'")
       '----- Refresco Datos del Grid
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       CalculaTotales
       DFolios.SetFocus
    End If
End Sub
Private Sub DFolios_DblClick()
    '----- Marcar / Desmarcar
    If Datavacio(Data1.Recordset, "") = False Then
       '----- Mantengo Valores de la Opción
       VFolio = Data1.Recordset!Folio
       If Data1.Recordset!Marca = "S" Then
          Sql = "UPDATE EnajenacionAutomaticaBUFFER SET Marca = 'N' WHERE Folio = " & VFolio
          SBUFFER.Execute (Sql)
       Else
          Sql = "UPDATE EnajenacionAutomaticaBUFFER SET Marca = 'S' WHERE Folio = " & VFolio
          SBUFFER.Execute (Sql)
       End If
    End If
    '----- Refresco Datos del Grid
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    Data1.Recordset.MoveFirst
    Data1.Recordset.Find "Folio = " & VFolio
    CalculaTotales
    DFolios.SetFocus
End Sub
Private Sub DFolios_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       '----- ENTER para marcaje
       KeyCode = 0
       DFolios_DblClick
    End If
End Sub
Private Sub DFolios_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
    '----- Despliego Descripción
    If Datavacio(Data1.Recordset, "") = False Then
       LDescripcion.Text = "CLIENTE  : " & Data1.Recordset!DCliente & Salto & _
                           "CATEGORIA: " & Data1.Recordset!Categoria & Salto & _
                           "================================================================================================================" & Salto & _
                           DameDescripcionBoleta(NoSucursalGLOBAL, Data1.Recordset!Folio)
       LDescripcion.Refresh
    End If
End Sub
Private Sub Fecha_GotFocus(Index As Integer)
    Fecha(Index).BackColor = YELLOW
    Fecha(Index).SelStart = 0
    Fecha(Index).SelLength = Len(Fecha(Index).Text)
    ValorFirst = Fecha(Index).Text
End Sub
Private Sub Fecha_KeyDown(Index As Integer, KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_ESCAPE Then
       KeyCode = 0
       Fecha(Index).Text = ValorFirst
    End If
    If KeyCode = KEY_F4 Then
       KeyCode = 0
       CatFechas_Click Index
    End If
End Sub
Private Sub Fecha_KeyPress(Index As Integer, KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       If ValidaFecha(Fecha(Index).Text) = "N" Then
          MensajeError "Fecha Inválida"
          Fecha(Index).Text = ValorFirst
          Fecha(Index).SetFocus
          Exit Sub
       End If
       Sendkeys "{Tab}"
    End If
End Sub
Private Sub Fecha_LostFocus(Index As Integer)
    Fecha(Index).BackColor = WHITE
    If ValidaFecha(Fecha(Index).Text) = "N" Then
       MensajeError "Fecha Inválida"
       Fecha(Index).SetFocus
       Fecha(Index).Text = ValorFirst
       Exit Sub
    End If
End Sub
Private Sub Form_Load()
    '----- Determino Fecha de Liquidación
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Cargo Tipos de Sistemas
    TipoSistema.AddItem "PAGOS"
    TipoSistema.AddItem "TRADICIONAL"
    TipoSistema.ListIndex = 0
    '----- Determino Fecha de Ultimo Pago
    Fecha(0).Text = Format(FechaSISTEMA, "dd/mm/yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 3
    '----- Cargar Categorias
    CargaCategorias
    '----- Obtengo Parámetros
    ObtengoParametros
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
Private Sub Marcar_Click()
    '----- Marca Todas las Boletas
    If Datavacio(Data1.Recordset, "") = False Then
       SBUFFER.Execute ("UPDATE EnajenacionAutomaticaBUFFER SET Marca = 'S'")
       '----- Refresco Datos del Grid
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
       D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       Set Data1.Recordset = D1
       CalculaTotales
       DFolios.SetFocus
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Establezco Controles
                Toolbar1.Buttons(1).Enabled = False
                Toolbar1.Buttons(2).Enabled = False
                Toolbar1.Buttons(3).Enabled = False
                Toolbar1.Buttons(4).Enabled = False
                Campo(0).Enabled = False
                Categoria.Enabled = False
                TipoSistema.Enabled = False
                Fecha(0).Enabled = False
                CatFechas(0).Enabled = False
                DoEvents
                Campo(0).BackColor = WHITE
                Fecha(0).BackColor = WHITE
                '----- Despliego Mensaje
                Titulo.Caption = "Cargando Boletas, espere un Momento por favor"
                Proceso.Left = (Me.width - Proceso.width) / 2
                Proceso.Top = (Me.height - Proceso.height) / 2
                Avance.Visible = False
                Proceso.Visible = True
                '----- Elimino BUFFER
                SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
                '----- Cargo Boletas para Liquidar
                Screen.MousePointer = 11
                DoEvents
                Set D0 = New ADODB.Recordset
                '----- Determino el Query de Selección de Boletas para Liquidar
                If TipoSistema.Text = "PAGOS" Then
                   '********************
                   '*                  *
                   '*     P A G O S    *
                   '*                  *
                   '********************
                   If Trim(Categoria.Text) = "TODAS LAS CATEGORIAS" Then
                      Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Estatus = 'PE' AND " & _
                                                             "TipoPrestamo = 'PF' " & _
                                                             "ORDER BY Folio"
                   Else
                      Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCategoria = " & DameNumeroCategoria(Categoria.Text) & " AND " & _
                                                             "Estatus = 'PE' AND " & _
                                                             "TipoPrestamo = 'PF' " & _
                                                             "ORDER BY Folio"
                   End If
                Else
                   '********************************
                   '*                              *
                   '*     T R A D I C I O N A L    *
                   '*                              *
                   '********************************
                   If Trim(Categoria.Text) = "TODAS LAS CATEGORIAS" Then
                      Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Estatus = 'PE' AND " & _
                                                             "TipoPrestamo = 'TR' " & _
                                                             "ORDER BY Folio"
                   Else
                      Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "NoCategoria = " & DameNumeroCategoria(Categoria.Text) & " AND " & _
                                                             "Estatus = 'PE' AND " & _
                                                             "TipoPrestamo = 'TR' " & _
                                                             "ORDER BY Folio"
                   End If
                End If
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   '----- Obtengo Cantidad de Registros a Recorrer
                   D0.MoveLast
                   Registros = D0.RecordCount
                   D0.MoveFirst
                   Contador = 0
                   Avance.Visible = True
                   Avance.Cls
                   While Not D0.EOF
                         '----- Barra de Avance
                         Contador = Contador + 1
                         UpdateStatus NARANJA, "CARGANDO  ", Avance, Contador / Registros, True
                         '----- Verifico si es COMPRA de ORO o APARATO
                         If D0!Periodo = 1 And D0!TipoPrestamo = "TR" Then
                            '----- Obtengo Fecha de Vencimiento
                            VFechaVencimiento = DameFechaVencimientoAdjudicacionTradicional(NoSucursalGLOBAL, D0!Folio)
                            '----- Obtengo Descripción
                            VDescripcion = DameDescripcionBoleta(NoSucursalGLOBAL, D0!Folio)
                            '----- Obtengo Cliente
                            VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
                            '----- Obtengo Nombre de Categoría
                            VCategoria = DameNombreCategoria(D0!NoCategoria)
                            '----- Inserto Folios Posibles para Liquidar
                            Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, FechaVencimiento, DFechaVencimiento, Descripcion, Marca, DiasVencidos, Prestamo, Interes, Total, FechaUltimoPago, Periodo, Categoria, Cuantos) " & _
                                  "VALUES(" & D0!Folio & ", '" & VCliente & "', '" & VFechaVencimiento & "', '" & Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', '" & VDescripcion & "', 'S', " & VDiasVencidos & ", " & D0!Prestamo & ", " & D0!Interes & ", " & D0!Prestamo + D0!Interes & ", '" & VFechaUltimoPago & "', '" & D0!Periodo & "', '" & VCategoria & "', " & D0!NoCategoria & ")"
                            SBUFFER.Execute (Sql)
                         Else
                            '----- Obtengo Fecha de Vencimiento para Liquidación
                            If TipoSistema.Text = "PAGOS" Then
                               VFechaVencimiento = DameFechaVencimientoAdjudicacionFijos(NoSucursalGLOBAL, D0!Folio)
                            Else
                               VFechaVencimiento = DameFechaVencimientoAdjudicacionTradicional(NoSucursalGLOBAL, D0!Folio)
                            End If
                            If Len(Trim(VFechaVencimiento)) <> 0 Then
                               '----- Valido si la Boleta tiene Plazo
                               VFechaPlazo = DameFechaPlazo(NoSucursalGLOBAL, D0!Folio)
                               If VFechaPlazo <> "N" Then
                                  If CDate(VFechaPlazo) >= CDate(Format(FechaSISTEMA, "dd/mm/yyyy")) Then
                                     VPlazo = "S"
                                  Else
                                     VPlazo = "N"
                                  End If
                               Else
                                  VPlazo = "N"
                               End If
                               '----- Valido Días Vencidos
                               VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd/mm/yyyy")))
                               If VDiasVencidos >= Val(Campo(0).Text) Then
                                  '----- Valido Plazo
                                  If VPlazo = "N" Then
                                     '----- Obtengo Fecha de Ultimo Pago
                                     If TipoSistema.Text = "PAGOS" Then
                                        '----- Para Pagos
                                        VFechaUltimoPago = DameUltimaFechaPago(NoSucursalGLOBAL, D0!Folio)
                                        If VFechaUltimoPago <> "No Pagos" Then
                                           If Val(Format(VFechaUltimoPago, "yyyymmdd")) > Val(Format(Fecha(0).Text, "yyyymmdd")) Then
                                              GoTo Continua
                                           End If
                                        End If
                                     Else
                                        '----- Para Tradicional
                                        VFechaUltimoPago = " "
                                     End If
                                     '----- Obtengo Descripción
                                     VDescripcion = DameDescripcionBoleta(NoSucursalGLOBAL, D0!Folio)
                                     '----- Obtengo Cliente
                                     VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
                                     '----- Obtengo Nombre de Categoría
                                     VCategoria = DameNombreCategoria(D0!NoCategoria)
                                     '----- Inserto Folios Posibles para Liquidar
                                     Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, FechaVencimiento, DFechaVencimiento, Descripcion, Marca, DiasVencidos, Prestamo, Interes, Total, FechaUltimoPago, Periodo, Categoria, Cuantos) " & _
                                           "VALUES(" & D0!Folio & ", '" & VCliente & "', '" & VFechaVencimiento & "', '" & Format(Mid(VFechaVencimiento, 7, 2) + "/" + Mid(VFechaVencimiento, 5, 2) + "/" + Mid(VFechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', '" & VDescripcion & "', 'S', " & VDiasVencidos & ", " & D0!Prestamo & ", " & D0!Interes & ", " & D0!Prestamo + D0!Interes & ", '" & VFechaUltimoPago & "', '" & D0!Periodo & "', '" & VCategoria & "', " & D0!NoCategoria & ")"
                                     SBUFFER.Execute (Sql)
                                  End If
                               End If
                            End If
                         End If
Continua:
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                Screen.MousePointer = 0
                CalculaTotales
                '----- Selecciono Datos Cargados en Buffer
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
                D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                Set Data1.Recordset = D1
                If Datavacio(D1, "") = True Then
                   Mensaje "NO hay Boletas para Liquidar"
                   Limpiar
                   Toolbar1.Buttons(1).Enabled = True
                   Toolbar1.Buttons(2).Enabled = True
                   Toolbar1.Buttons(3).Enabled = True
                   Toolbar1.Buttons(4).Enabled = True
                   Campo(0).Enabled = True
                   Categoria.Enabled = True
                   TipoSistema.Enabled = True
                   Fecha(0).Enabled = True
                   CatFechas(0).Enabled = True
                   Proceso.Visible = False
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Establezco Controles
                Toolbar1.Buttons(2).Enabled = True
                Toolbar1.Buttons(3).Enabled = True
                Toolbar1.Buttons(4).Enabled = True
                Opciones(1).Enabled = False
                Proceso.Visible = False
                LDescripcion.Enabled = True
                DFolios.Enabled = True
                DFolios.SetFocus
           
           Case Is = 2
                '----- Valido que haya Boletas Cargadas
                If Datavacio(Data1.Recordset, "") = True Then
                   MensajeError "NO Existen Boletas Cargadas para Liquidar"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Confirmar Liquidación Automática
                If Siono("Desea Confirmar la Liquidación de las Boletas MARCADAS ?") = True Then
                   '----- Despliego Mensaje
                   Titulo.Caption = "Liquidando Boletas, espere un Momento por favor"
                   Proceso.Left = (Me.width - Proceso.width) / 2
                   Proceso.Top = (Me.height - Proceso.height) / 2
                   Proceso.Visible = True
                   DoEvents
                   Screen.MousePointer = 11
                   VGastoORO = 0
                   VGastoAPARATOS = 0
                   '----- Enajeno Boletas Marcadas
                   Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
                   Set D1 = New ADODB.Recordset
                   D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D1, "") = False Then
                      While Not D1.EOF
                            If D1!Marca = "S" Then
                               '----- Verifico si Boleta tiene Abonitos NO Aplicados
                               VAbonitos = DameAbonitos(NoSucursalGLOBAL, D1!Folio)
                               If VAbonitos <> 0 Then
                                  '----- Cobro ABONITO
                                  FolioAbonito = DameFolioPagoAcumulado(NoSucursalGLOBAL)
                                  Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                                        "VALUES(" & NoSucursalGLOBAL & ", " & FolioAbonito & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D1!Folio & ", 27, " & VAbonitos & ", " & VAbonitos & ", 0, '*', 0, 'A', " & NoUsuarioGLOBAL & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                                  SCONEXION.Execute (Sql)
                                  '----- Aplico ABONITO
                                  AplicaABONITOSAdEx NoSucursalGLOBAL, D1!Folio, "EX"
                               End If
                               '----- Liquido Boletas
                               If TipoSistema.Text = "TRADICIONAL" Then
                                  '**************************************************************
                                  '*                                                            *
                                  '*       L I Q U I D A C I O N    T R A D I C I O N A L       *
                                  '*                                                            *
                                  '**************************************************************
                                  '----- Obtengo Datos de Liquidación
                                  VImporte = D1!Prestamo + D1!Interes
                                  VTipoMovimiento = 4
                                  VTipoRecargo = 12
                                  VUltimoRefrendo = DameUltimoRefrendo(NoSucursalGLOBAL, D1!Folio)
                                  '----- Cambio Estatus de Boleta a Liquidada por EXTEMPORANEA
                                  Sql = "UPDATE SICAEBoletas SET Estatus = 'LI', " & _
                                                                "EstatusExtemporanea = 'LE', " & _
                                                                "FechaExtemporanea = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                "HoraExtemporanea = '" & DeterminaHoraServidor() & "', " & _
                                                                "LiquidacionCapitalExtemporanea = " & D1!Prestamo & ", " & _
                                                                "LiquidacionComisionExtemporanea = " & D1!Interes & " " & _
                                                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                      "Folio = " & D1!Folio & " AND " & _
                                                                      "TipoPrestamo = 'TR'"
                                  SCONEXION.Execute (Sql)
                                  '----- Termino Reporte de Boleta por Liquidada por EXTEMPORANEA
                                  Sql = "UPDATE SICAEBoletasReportadas SET FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                          "MotivoTermino = 'LI', " & _
                                                                          "Estatus = 'T' " & _
                                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                "Folio = " & D1!Folio
                                  SCONEXION.Execute (Sql)
                                  '----- Afecto Estatus de cada Pago Liquidación
                                  Sql = "UPDATE SICAEBoletasTradicional SET Estatus = 'LI' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                "Folio = " & D1!Folio & " AND " & _
                                                                                                "Refrendo = " & VUltimoRefrendo
                                  SCONEXION.Execute (Sql)
                                  '----- Grabo el Movimiento de la Caja
                                  Set D3 = New ADODB.Recordset
                                  Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                 "Folio = " & D1!Folio & " AND " & _
                                                                                 "NoPago = " & VUltimoRefrendo
                                  D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                                  If Datavacio(D3, "") = True Then
                                     '----- Inserto el Movimiento en Caja por Primera Vez
                                     Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                                           "VALUES(" & NoSucursalGLOBAL & ", " & D1!Folio & ", " & VUltimoRefrendo & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & VTipoMovimiento & ", " & D1!Prestamo & ", " & D1!Interes & ", 0, 0, 0, 0, 0, 0, " & _
                                           VImporte & ", " & NumeroCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & VImporte & ", " & VImporte & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                                     SCONEXION.Execute (Sql)
                                  Else
                                     '----- Actualizo el Movimiento en Caja porque ya EXISTE
                                     Sql = "UPDATE SICAEMovimientosCaja SET FechaMovimiento = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                           "TipoMovimiento = " & VTipoMovimiento & ", " & _
                                                                           "Prestamo = " & D1!Prestamo & ", " & _
                                                                           "InteresTotal = " & D1!Interes & ", " & _
                                                                           "RecargosNormal = 0, " & _
                                                                           "RecargosCorridos = 0, " & _
                                                                           "DiasVencidos = 0, " & _
                                                                           "Importe = " & VImporte & ", " & _
                                                                           "TotalPagado = " & VImporte & ", " & _
                                                                           "TotalRecibido = " & VImporte & ", " & _
                                                                           "NoUsuario = " & NumeroCAJA & ", " & _
                                                                           "NoUsuarioCancelacion = 0, " & _
                                                                           "FechaCancelacion = ' ', " & _
                                                                           "MotivoCancelacion = '*', " & _
                                                                           "Estatus = 'A', " & _
                                                                           "FechaAlta = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                                           "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                 "Folio = " & D1!Folio & " AND " & _
                                                                                 "NoPago = " & VUltimoRefrendo
                                                                          
                                     SCONEXION.Execute (Sql)
                                  End If
                                  '----- Acumulo Valores del Gasto Automático ORO
                                  If D1!Cuantos = 1 Or D1!Cuantos = 2 Or D1!Cuantos = 3 Or D1!Cuantos = 7 Then
                                     VGastoORO = VGastoORO + VImporte
                                  End If
                                  '----- Acumulo Valores del Gasto Automático APARATOS
                                  If D1!Cuantos = 5 Then
                                     VGastoAPARATOS = VGastoAPARATOS + VImporte
                                  End If
                               Else
                                  '**************************************************
                                  '*                                                *
                                  '*       L I Q U I D A C I O N    P A G O S       *
                                  '*                                                *
                                  '**************************************************
                                  '----- Elimino Buffer
                                  SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
                                  SwESCAPE = False
                                  '----- Cargo Datos de Pagos
                                  Set D0 = New ADODB.Recordset
                                  Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                            "Folio = " & D1!Folio & " AND " & _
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
                                           VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                                           '----- Calculo Recargos Normales
                                           VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                                           '----- Calculo Recargos Interes Corrido
                                           VRecargosCorridos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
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
                                                       "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                                       D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT')"
                                                 SBUFFER.Execute (Sql)
                                              End If
                                              Primero = 0
                                           Else
                                              If VDiasVencidos <> 0 Then
                                                 '----- Inserto Pago VENCIDO
                                                 If SwESCAPE = True Then
                                                    If VPagosTradicional = 1 Then
                                                       Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                                             "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                                             D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC')"
                                                    Else
                                                       Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                                             "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, 0, 0, 0, " & _
                                                             D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC')"
                                                    End If
                                                 Else
                                                    Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                                          "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                                          D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT')"
                                                 End If
                                                 SBUFFER.Execute (Sql)
                                              Else
                                                 '----- Agrego Solo el Capital
                                                 Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                                       "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, 0, 0, 0, " & _
                                                       D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC')"
                                                 SBUFFER.Execute (Sql)
                                              End If
                                           End If
                                           '----- Siguiente Registro
                                           D0.MoveNext
                                     Wend
                                  End If
                                  '---- Inicializo Valores
                                  VPCapital = 0: VPComision = 0
                                  '---- Guardo Liquidación Anticipada
                                  Set D0 = New ADODB.Recordset
                                  Sql = "SELECT * FROM PagosRealizarBUFFER ORDER BY NoPago"
                                  D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                                  If Datavacio(D0, "") = False Then
                                     While Not D0.EOF
                                           '----- Afecto Estatus de cada Pago
                                           Sql = "UPDATE SICAEPagosFijos SET Estatus = '" & D0!Estatus & "' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                                                 "Folio = " & D1!Folio & " AND " & _
                                                                                                                 "NoPago = " & D0!NoPago
                                           SCONEXION.Execute (Sql)
                                           '----- Grabo el Movimiento de la Caja
                                           Set D3 = New ADODB.Recordset
                                           Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                          "Folio = " & D1!Folio & " AND " & _
                                                                                          "NoPago = " & D0!NoPago
                                           D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                                           If Datavacio(D3, "") = True Then
                                              '----- Inserto el Movimiento en Caja por Primera Vez
                                              Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                                                    "VALUES(" & NoSucursalGLOBAL & ", " & D1!Folio & ", " & D0!NoPago & ", 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 2, " & D1!Prestamo & ", " & D1!Interes & ", " & D0!Capital & ", " & D0!Interes & ", " & D0!Iva & ", " & D0!Recargos & ", " & D0!RecargosCorridos & ", " & D0!DiasVencidos & ", " & _
                                                    IIf(D0!Estatus = "PT", D0!Importe, Round(D0!Capital, 0)) & ", " & NumeroCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!Importe & ", " & D0!Importe & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                                              SCONEXION.Execute (Sql)
                                           Else
                                              '----- Actualizo el Movimiento en Caja porque ya EXISTE
                                              Sql = "UPDATE SICAEMovimientosCaja SET FechaMovimiento = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                                    "TipoMovimiento = 2, " & _
                                                                                    "Prestamo = " & D1!Prestamo & ", " & _
                                                                                    "InteresTotal = " & D1!Interes & ", " & _
                                                                                    "Capital = " & D0!Capital & ", " & _
                                                                                    "InteresCapitalizado = " & D0!Interes & ", " & _
                                                                                    "IvaIC = " & D0!Iva & ", " & _
                                                                                    "RecargosNormal = " & D0!Recargos & ", " & _
                                                                                    "RecargosCorridos = " & D0!RecargosCorridos & ", " & _
                                                                                    "DiasVencidos = " & D0!DiasVencidos & ", " & _
                                                                                    "Importe = " & IIf(D0!Estatus = "PT", D0!Importe, Round(D0!Capital, 0)) & ", " & _
                                                                                    "TotalPagado = " & D0!Importe & ", " & _
                                                                                    "TotalRecibido = " & D0!Importe & ", " & _
                                                                                    "NoUsuario = " & NumeroCAJA & ", " & _
                                                                                    "NoUsuarioCancelacion = 0, " & _
                                                                                    "FechaCancelacion = ' ', " & _
                                                                                    "MotivoCancelacion = '*', " & _
                                                                                    "Estatus = 'A', " & _
                                                                                    "FechaAlta = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                          "Folio = " & D1!Folio & " AND " & _
                                                                                          "NoPago = " & D0!NoPago
                                                                                   
                                              SCONEXION.Execute (Sql)
                                           End If
                                           '----- Sumarizo Valores
                                           VPCapital = VPCapital + Round(D0!Capital, 0)
                                           VPComision = VPComision + D0!Interes
                                           '----- Siguiente Registro
                                           D0.MoveNext
                                     Wend
                                  End If
                                  '----- Estatus de FA a Boleta Liquidada Total
                                  Sql = "UPDATE SICAEBoletas SET Estatus = 'FA', " & _
                                                                "EstatusExtemporanea = 'LE', " & _
                                                                "FechaExtemporanea = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                "HoraExtemporanea = '" & DeterminaHoraServidor() & "', " & _
                                                                "LiquidacionCapitalExtemporanea = " & VPCapital & ", " & _
                                                                "LiquidacionComisionExtemporanea = " & VPComision & " " & _
                                                                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                      "Folio = " & D1!Folio & " AND " & _
                                                                      "TipoPrestamo = 'PF'"
                                  SCONEXION.Execute (Sql)
                                  '----- Termino Reporte en caso de haber
                                  Sql = "UPDATE SICAEBoletasReportadas SET Estatus = 'T', " & _
                                                                          "FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                                          "MotivoTermino = 'FA' " & _
                                                                          "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                "Folio = " & D1!Folio & " AND " & _
                                                                                "Estatus = 'A'"
                                  SCONEXION.Execute (Sql)
                                  '----- Acumulo Valores del Gasto Automático ORO
                                  If D1!Cuantos = 1 Or D1!Cuantos = 2 Or D1!Cuantos = 3 Or D1!Cuantos = 7 Then
                                     '----- Verifico si la Boleta tiene Bonificación de Comisiones
                                     VBonificaciones = DameBonificacionesComisionesLiquidacionTotalCATEGORIA(NoSucursalGLOBAL, D1!Folio, "1,2,3,7")
                                     VGastoORO = VGastoORO + VPCapital + VPComision - VBonificaciones
                                  End If
                                  '----- Acumulo Valores del Gasto Automático APARATOS
                                  If D1!Cuantos = 5 Then
                                     '----- Verifico si la Boleta tiene Bonificación de Comisiones
                                     VBonificaciones = DameBonificacionesComisionesLiquidacionTotalCATEGORIA(NoSucursalGLOBAL, D1!Folio, "5")
                                     VGastoAPARATOS = VGastoAPARATOS + VPCapital + VPComision - VBonificaciones
                                  End If
                               End If
                            End If
                            '----- Siguiente Registro
                            D1.MoveNext
                      Wend
                   End If
                   '----- Obtengo Abonitos para ORO
                   VAbonitosORO = DameAbonitosAplicadosExtemporaneosCATEGORIA(NoSucursalGLOBAL, "1,2,3,7", Format(FechaSISTEMA, "yyyymmdd"), IIf(TipoSistema.Text = "PAGOS", "PF", "TR"))
                   '----- Obtengo Abonitos para APARATOS
                   VAbonitosAPARATOS = DameAbonitosAplicadosExtemporaneosCATEGORIA(NoSucursalGLOBAL, "5", Format(FechaSISTEMA, "yyyymmdd"), IIf(TipoSistema.Text = "PAGOS", "PF", "TR"))
                   '----- Genero Gasto Automático EXTEMPORANEAS
                   If VGastoORO > 0 Then
                      FolioGastoSiguiente = DameFolioGastoGenetal(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioGastoSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGO DE CONTRATOS EXTEMPORANEOS', " & VGastoORO - VAbonitosORO & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 9, ' ', ' ', 0, 0, 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & NumeroCAJA & ", 'NO', 0)"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Genero Gasto Automático PEDRIDOS
                   If VGastoAPARATOS > 0 Then
                      FolioGastoSiguiente = DameFolioGastoGenetal(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAEGastosGenerales(NoSucursal, FolioGasto, FechaGasto, HoraGasto, Observacion, Importe, Recibido, Entregado, Autorizo, NoConcepto, Valor01, Nombre01, GastoPorComprobar, FolioGXC, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, Pagado, FolioEntrada) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioGastoSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', 'PAGO DE CONTRATOS PERDIDOS', " & VGastoAPARATOS - VAbonitosAPARATOS & ", '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', '" & UsuarioGLOBAL & "', 9, ' ', ' ', 0, 0, 'A', " & NoUsuarioGLOBAL & ", 0, '*', ' ', ' ', " & NumeroCAJA & ", 'NO', 0)"
                      SCONEXION.Execute (Sql)
                   End If
                   Proceso.Visible = False
                   '----- Mando Reporte de Lquidaciones
                   ImprimeReporteLiquidacion Format(FechaSISTEMA, "yyyymmdd"), DameNumeroCategoria(Categoria.Text)
                   '----- Boletas Adjudicadas
                   Mensaje "Boletas Extemporáneas Liquidadas con Exito"
                End If
                '----- Limpio Campos
                Toolbar1.Buttons(1).Enabled = True
                Toolbar1.Buttons(2).Enabled = True
                Toolbar1.Buttons(3).Enabled = True
                Toolbar1.Buttons(4).Enabled = True
                Opciones(1).Enabled = True
                Campo(0).Enabled = True
                Categoria.Enabled = True
                TipoSistema.Enabled = True
                Fecha(0).Enabled = True
                CatFechas(0).Enabled = True
                Limpiar
                Campo(0).SetFocus
                
           Case Is = 3
                '----- Limpiar Datos
                Toolbar1.Buttons(1).Enabled = True
                Toolbar1.Buttons(2).Enabled = True
                Toolbar1.Buttons(3).Enabled = True
                Toolbar1.Buttons(4).Enabled = True
                Opciones(1).Enabled = True
                Campo(0).Enabled = True
                Categoria.Enabled = True
                TipoSistema.Enabled = True
                Fecha(0).Enabled = True
                CatFechas(0).Enabled = True
                Limpiar
                Campo(0).SetFocus
                Exit Sub
                
           Case Is = 4
                Unload Me
                Exit Sub
    End Select
End Sub
Private Sub TipoSistema_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       '----- Elimino la Tecla Suprimir
       KeyCode = 0
    End If
End Sub
Private Sub TipoSistema_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       Sendkeys "{Tab}"
    Else
       KeyAscii = 0
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Cargar Boletas Extemporáneas para Liquidar
                Opciones_Click 1
           Case Is = 2  '----- Liquidar Boletas Extemporáneas Marcadas
                Opciones_Click 2
           Case Is = 3  '----- Limpiar Datos
                Opciones_Click 3
           Case Is = 4 '----- Salir
                Opciones_Click 4
    End Select
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    Campo(0).Text = VDiasEnajenar
    Campo(0).Enabled = True
    Categoria.Enabled = True
    DFolios.Enabled = False
    LDescripcion.Enabled = False
    LDescripcion.Text = ""
    Total.Caption = ""
    TotalBoletas.Caption = ""
    TipoSistema.ListIndex = 0
    Proceso.Visible = False
    '----- Inicializo Folios por Liquidar
    SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VDiasEnajenar = IIf(IsNull(D0!DiasEnajenar), 0, D0!DiasEnajenar)
    Else
       VDiasEnajenar = 0
    End If
End Sub
Private Sub CargaCategorias()
    '----- Cargo Categorías
    Sql = "SELECT * FROM SICAECatalogoCategoriasPrestamo ORDER BY NoCategoria"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       Categoria.Clear
       While Not D0.EOF
             '----- Agrego Categoría
             Categoria.AddItem Trim(D0!NombreCategoria)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Categoria.ListIndex = 0
    End If
End Sub
Private Sub ImprimeReporteLiquidacion(FE As String, Cat As Integer)
    '----- Cargo Parámetros del Reporte
    CargaParametrosReporte
    '----- Elimino Buffer de Impresión
    SBUFFER.Execute ("DELETE FROM EnajenacionAutomaticaBUFFER")
    '----- Selecciono Boletas Adjudicadas
    Set D0 = New ADODB.Recordset
    If TipoSistema.Text = "PAGOS" Then
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "EstatusExtemporanea = 'LE' AND " & _
                                              "FechaExtemporanea = '" & FE & "' AND " & _
                                              "NoCategoria = " & Cat & " AND " & _
                                              "TipoPrestamo = 'PF' ORDER BY Folio"
    Else
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "EstatusExtemporanea = 'LE' AND " & _
                                              "FechaExtemporanea = '" & FE & "' AND " & _
                                              "NoCategoria = " & Cat & " AND " & _
                                              "TipoPrestamo = 'TR' ORDER BY Folio"
    End If
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       D0.MoveFirst
       '----- Inicializo Valores
       VPrestamoPF = 0: VComisionPF = 0: VBonificacionPF = 0
       VPrestamoTR = 0: VComisionTR = 0: VBonificacionTR = 0
       VPrestamoCOM = 0: VComisionCOM = 0: VBonificacionCOM = 0
       While Not D0.EOF
             '----- Inicializo Valores
             For I = 1 To 30: VValores(I) = 0: Next I
             '----- Obtengo Descripción
             VDescripcion = Trim(DameDescripcionBoleta(D0!NoSucursal, D0!Folio))
             '----- Obtengo Cliente
             VCliente = AjustaIzq(DameNombreCliente(D0!NoCliente), 70)
             '----- Obtengo Tipo de Prestamo
             VTipoPrestamo = IIf(D0!TipoPrestamo = "PF", "PAGOS", "TRADICIONAL")
             '----- Obtengo Nombre de Categoría
             VCategoria = DameNombreCategoria(D0!NoCategoria)
             '----- Guardo Kilatejes
             Select Case D0!NoCategoria
                    Case Is = 1
                         VValores(1) = D0!Valor01
                         VValores(2) = D0!Valor02
                         VValores(3) = D0!Valor03
                         VValores(4) = D0!Valor04
                         VValores(5) = D0!Valor05
                         VValores(6) = D0!Valor06
                         VValores(7) = D0!Valor07
                         VValores(16) = D0!Valor08
                         VValores(17) = D0!Valor09
                         VValores(18) = D0!Valor10
                         VValores(19) = D0!Valor11
                         VValores(20) = D0!Valor12
                         VValores(21) = D0!Valor13
                    Case Is = 2
                         VValores(2) = D0!Valor01
                         VValores(3) = D0!Valor02
                         VValores(4) = D0!Valor03
                         VValores(8) = D0!Valor04
                         VValores(9) = D0!Valor05
                         VValores(10) = D0!Valor06
                    Case Is = 3
                         VValores(11) = D0!Valor01
                         VValores(12) = D0!Valor02
                         VValores(13) = D0!Valor03
                         VValores(14) = D0!Valor04
                         VValores(15) = D0!Valor05
                    Case Is = 7
                         VValores(22) = D0!Valor01
                         VValores(23) = D0!Valor02
                         VValores(24) = D0!Valor03
                         VValores(25) = D0!Valor04
                         VValores(26) = D0!Valor05
                         VValores(27) = D0!Valor06
             End Select
             '----- Obtengo Bonificaciones de Comisiones por LIQUIDACION TOTAL
             VBonificaciones = 0
             If D0!TipoPrestamo = "PF" Then
                VBonificaciones = DameBonificacionesComisionesLiquidacionTotal(NoSucursalGLOBAL, D0!Folio)
             End If
             '----- Obtengo ABONITOS Aplicados en EXTEMPORANEAS
             VAbonitos = DameAbonitosAplicadosExtemporaneos(NoSucursalGLOBAL, D0!Folio)
             '----- Sumarizo por Tipo de Sistema de PRESTAMO
             If D0!TipoPrestamo = "PF" Then
                '----- P A G O S
                VPrestamoPF = VPrestamoPF + D0!LiquidacionCapitalExtemporanea
                VComisionPF = VComisionPF + D0!LiquidacionComisionExtemporanea
                VBonificacionPF = VBonificacionPF + VBonificaciones + VAbonitos
             End If
             If D0!TipoPrestamo = "TR" And D0!Periodo <> 1 Then
                '----- T R A D I C I O N A L
                VPrestamoTR = VPrestamoTR + D0!LiquidacionCapitalExtemporanea
                VComisionTR = VComisionTR + D0!LiquidacionComisionExtemporanea
                VBonificacionTR = VBonificacionTR + VBonificaciones + VAbonitos
             End If
             If D0!TipoPrestamo = "TR" And D0!Periodo = 1 Then
                '----- C O M P R A S
                VPrestamoCOM = VPrestamoCOM + D0!LiquidacionCapitalExtemporanea
                VComisionCOM = VComisionCOM + D0!LiquidacionComisionExtemporanea
                VBonificacionCOM = VBonificacionCOM + VBonificaciones + VAbonitos
             End If
             '----- Inserto Folios Posibles para Liquidar
             Sql = "INSERT INTO EnajenacionAutomaticaBUFFER(Folio, DCliente, Descripcion, Prestamo, Interes, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Valor14, Valor15, Valor16, Valor17, Valor18, Valor19, Valor20, Valor21, Valor22, Valor23, Valor24, Valor25, Valor26, Valor27, Categoria, TipoPrestamo, InteresCobrado) " & _
                   "VALUES(" & D0!Folio & ", '" & Trim(VCliente) & "', '" & VDescripcion & "', " & D0!LiquidacionCapitalExtemporanea & ", " & D0!LiquidacionComisionExtemporanea & ", " & VValores(1) & ", " & VValores(2) & ", " & VValores(3) & ", " & VValores(4) & ", " & VValores(5) & ", " & VValores(6) & ", " & VValores(7) & ", " & VValores(8) & ", " & VValores(9) & ", " & _
                   VValores(10) & ", " & VValores(11) & ", " & VValores(12) & ", " & VValores(13) & ", " & VValores(14) & ", " & VValores(15) & ", " & VValores(16) & ", " & VValores(17) & ", " & VValores(18) & ", " & VValores(19) & ", " & VValores(20) & ", " & VValores(21) & ", " & VValores(22) & ", " & VValores(23) & ", " & VValores(24) & ", " & VValores(25) & ", " & _
                   VValores(26) & ", " & VValores(27) & ", '" & VCategoria & "', '" & D0!TipoPrestamo & "', " & VBonificaciones + VAbonitos & ")"
             SBUFFER.Execute (Sql)
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       '----- Inserto Valores Acumulados
       SBUFFER.Execute ("DELETE FROM ReporteAcumuladosBUFFER")
       Sql = "INSERT INTO ReporteAcumuladosBUFFER(FValor01, FValor02, FValor03, FValor04, FValor05, FValor06, FValor07, FValor08, FValor09) " & _
             "VALUES(" & VPrestamoPF & ", " & VComisionPF & ", " & VBonificacionPF & ", " & VPrestamoTR & ", " & VComisionTR & ", " & VBonificacionTR & ", " & _
             VPrestamoCOM & ", " & VComisionCOM & ", " & VBonificacionCOM & ")"
       SBUFFER.Execute (Sql)
    End If
    '----- Verifico si hay Datos que Imprimir
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM EnajenacionAutomaticaBUFFER ORDER BY Folio"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    If Datavacio(D1, "") = False Then
       '----- Imprimo Reporte de Boletas Extemporáneas
       Screen.MousePointer = 0
       IndicePARAMETRO = 0
       SCRParametro = "": SCROrden = 0
       VCRParametros = 10
       If DameNumeroCategoria(Categoria.Text) <> 5 Then
          VCRReporte = "Sicae0208010307-01.RPT"
       Else
          VCRReporte = "Sicae0208010307-02.RPT"
       End If
       TCRParametros(1) = "Sucursal": CRParametros(1) = NombreSucursalGLOBAL + " " + NombreSucursalAdicionalGLOBAL
       TCRParametros(2) = "Razon": CRParametros(2) = QuitaBlancos(RazonSocialGLOBAL)
       TCRParametros(3) = "Sistema": CRParametros(3) = "SISTEMA DE CASAS DE EMPEÑO   " + Chr(34) + "SICAE" + Chr(34)
       TCRParametros(4) = "Nombre": CRParametros(4) = "LIQUIDACIONES DE BOLETAS EXTEMPORANEAS"
       TCRParametros(5) = "Fecha": CRParametros(5) = "FECHA: " & Format(Format(FechaSISTEMA, "dd-mmm-yyyy"), ">")
       TCRParametros(6) = "Hora": CRParametros(6) = "HORA: " & Format(DeterminaHoraServidor(), "hh:mmampm")
       TCRParametros(7) = "Reporte": CRParametros(7) = VCRReporte
       TCRParametros(8) = "FechaLiquidacion": CRParametros(8) = Format(Format(Fecha(0).Text, "dd-mmm-yyyy"), ">")
       TCRParametros(9) = "TipoSistema": CRParametros(9) = TipoSistema.Text
       TCRParametros(10) = "Categoria": CRParametros(10) = Categoria.Text
       For I = 1 To 27
           IndicePARAMETRO = IndicePARAMETRO + 1
           '----- Incremento Parámetro
           VCRParametros = VCRParametros + 1
           '----- Mando Parámetro al Reporte
           TCRParametros(VCRParametros) = "DValor" + Format(IndicePARAMETRO, "00"): CRParametros(VCRParametros) = DValores(I)
       Next I
       '----- Ejecuto Reporte
       MBReporteGeneral.Caption = "   SICAE - BOLETAS - REPORTE: LIQUIDACIONES DE BOLETAS EXTEMPORANEAS"
       MBReporteGeneral.Show 1
    End If
End Sub
Private Sub CargaParametrosReporte()
    '----- Cargo Parámetros del Reporte
    DValores(1) = "8 K:"
    DValores(2) = "10 K:"
    DValores(3) = "14 K:"
    DValores(4) = "18 K:"
    DValores(5) = "21 K:"
    DValores(6) = "ORO FINO:"
    DValores(7) = "MEDALLA:"
    DValores(8) = "PLATA PALADIO:"
    DValores(9) = "PLATINO:"
    DValores(10) = "QUILATES:"
    DValores(11) = "ORO:"
    DValores(12) = "ACERO ORO:"
    DValores(13) = "ACERO:"
    DValores(14) = "PIEL:"
    DValores(15) = "RELOJES OTROS:"
    DValores(16) = "MON 2 PESOS:"
    DValores(17) = "MON 2.5 PESOS:"
    DValores(18) = "MON 5 PESOS:"
    DValores(19) = "MON 10 PESOS:"
    DValores(20) = "MON 20 PESOS:"
    DValores(21) = "MON 50 PESOS:"
    DValores(22) = "LEY 500:"
    DValores(23) = "LEY 720:"
    DValores(24) = "LEY 900:"
    DValores(25) = "LEY 925:"
    DValores(26) = "LEY 999:"
    DValores(27) = "JOYERIA 925:"
End Sub
Private Sub CalculaTotales()
    '----- Obtengo Total en Pesos
    Dim D0 As ADODB.Recordset
    Sql = "SELECT Sum(Total) AS Suma, Count(Folio) AS Boletas FROM EnajenacionAutomaticaBUFFER WHERE Marca = 'S'"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    '----- Despliego Total
    Total.Caption = Format(IIf(IsNull(D0!Suma), 0, D0!Suma), "$#,###,###,##0.00")
    TotalBoletas.Caption = Format(IIf(IsNull(D0!Boletas), 0, D0!Boletas), "###,##0")
    DoEvents
End Sub
