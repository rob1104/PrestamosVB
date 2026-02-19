VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCapturaMovimientosTradicional 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Opciones: Movimientos de Tradicional"
   ClientHeight    =   9585
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12690
   Icon            =   "SisCasaEmpeño0203.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9585
   ScaleWidth      =   12690
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FCredencial 
      Height          =   735
      Left            =   7680
      TabIndex        =   74
      Top             =   900
      Width           =   735
      Begin VB.CommandButton DespliegaCredencial 
         Height          =   315
         Left            =   180
         Picture         =   "SisCasaEmpeño0203.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   75
         TabStop         =   0   'False
         ToolTipText     =   "Ver Credencial de Elector"
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.Frame FBotones 
      Height          =   1395
      Left            =   60
      TabIndex        =   65
      Top             =   4860
      Width           =   8355
      Begin VB.CommandButton TipoPago 
         Caption         =   "Abonitos"
         Height          =   1035
         Index           =   4
         Left            =   5400
         Picture         =   "SisCasaEmpeño0203.frx":0614
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Abonitos"
         Top             =   240
         Width           =   1275
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Cambio a Pagos"
         Height          =   1035
         Index           =   3
         Left            =   4080
         Picture         =   "SisCasaEmpeño0203.frx":091E
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "Cambio a Pagos"
         Top             =   240
         Width           =   1275
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Liquidación"
         Height          =   1035
         Index           =   1
         Left            =   1440
         Picture         =   "SisCasaEmpeño0203.frx":0C28
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Liquidación"
         Top             =   240
         Width           =   1275
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Abono a Capital"
         Height          =   1035
         Index           =   2
         Left            =   2760
         Picture         =   "SisCasaEmpeño0203.frx":0F32
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Abono a Capital"
         Top             =   240
         Width           =   1275
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Refrendo"
         Height          =   1035
         Index           =   0
         Left            =   120
         Picture         =   "SisCasaEmpeño0203.frx":123C
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Refrendo"
         Top             =   240
         Width           =   1275
      End
      Begin VB.Label LBonificacion 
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
         ForeColor       =   &H000000FF&
         Height          =   315
         Left            =   6780
         TabIndex        =   79
         Top             =   900
         Width           =   1455
      End
      Begin VB.Label Label10 
         Alignment       =   2  'Center
         Caption         =   "Bonificación de Recargos"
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
         Height          =   435
         Left            =   6840
         TabIndex        =   78
         Top             =   360
         Width           =   1395
      End
   End
   Begin VB.Timer TiempoLetrero 
      Interval        =   200
      Left            =   4800
      Top             =   9900
   End
   Begin VB.Frame FPagos 
      Height          =   3315
      Left            =   60
      TabIndex        =   36
      Top             =   6240
      Width           =   12615
      Begin MSDataGridLib.DataGrid DPagosPendientes 
         Bindings        =   "SisCasaEmpeño0203.frx":1546
         Height          =   1935
         Left            =   120
         TabIndex        =   6
         Top             =   660
         Width           =   6735
         _ExtentX        =   11880
         _ExtentY        =   3413
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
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
            DataField       =   "Folio"
            Caption         =   "Folio"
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
         BeginProperty Column01 
            DataField       =   "NoPago"
            Caption         =   "Refrendo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "000"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   0
            EndProperty
         EndProperty
         BeginProperty Column02 
            DataField       =   "Estatus"
            Caption         =   "Est."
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
         BeginProperty Column03 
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
         BeginProperty Column04 
            DataField       =   "Importe"
            Caption         =   "Importe"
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
            Caption         =   "DV"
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
            DataField       =   "Recargos"
            Caption         =   "Recargos"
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
         SplitCount      =   1
         BeginProperty Split0 
            MarqueeStyle    =   3
            ScrollBars      =   2
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   945.071
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   764.787
            EndProperty
            BeginProperty Column02 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   360
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1170.142
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1184.882
            EndProperty
            BeginProperty Column05 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   420.095
            EndProperty
            BeginProperty Column06 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1305.071
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "F1 Aceptar Pago"
         Height          =   1155
         Left            =   11520
         Picture         =   "SisCasaEmpeño0203.frx":155A
         Style           =   1  'Graphical
         TabIndex        =   8
         TabStop         =   0   'False
         ToolTipText     =   "Aceptar el Pago"
         Top             =   180
         Width           =   975
      End
      Begin MSDataGridLib.DataGrid DPagosRealizar 
         Bindings        =   "SisCasaEmpeño0203.frx":1E24
         Height          =   1935
         Left            =   6960
         TabIndex        =   7
         Top             =   660
         Width           =   4455
         _ExtentX        =   7858
         _ExtentY        =   3413
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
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
         ColumnCount     =   4
         BeginProperty Column00 
            DataField       =   "NoPago"
            Caption         =   "Refrendo"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "000"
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
            DataField       =   "Importe"
            Caption         =   "Importe"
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
            DataField       =   "Estatus"
            Caption         =   "Estatus"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   0
               Format          =   "#,##0.00"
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
            Locked          =   -1  'True
            BeginProperty Column00 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   824.882
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1140.095
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1230.236
            EndProperty
            BeginProperty Column03 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   675.213
            EndProperty
         EndProperty
      End
      Begin VB.Label LTituloAbono 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         ForeColor       =   &H00000000&
         Height          =   495
         Left            =   6960
         TabIndex        =   80
         Top             =   2700
         Width           =   5535
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MOVIMIENTOS POR REALIZAR"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   120
         TabIndex        =   73
         Top             =   240
         Width           =   6735
      End
      Begin VB.Label Label42 
         Alignment       =   2  'Center
         Caption         =   "Último Folio Asignado"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   375
         Left            =   11520
         TabIndex        =   70
         Top             =   1920
         Width           =   975
      End
      Begin VB.Label UltimoFolio 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   315
         Left            =   11460
         TabIndex        =   69
         Top             =   2280
         Width           =   1035
      End
      Begin VB.Label BarraEstatus 
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   495
         Index           =   0
         Left            =   120
         TabIndex        =   55
         Top             =   2700
         Width           =   6735
      End
      Begin VB.Label Label5 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MOVIMIENTOS REALIZADOS"
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   315
         Left            =   6960
         TabIndex        =   37
         Top             =   240
         Width           =   4455
      End
   End
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   2760
      Top             =   9900
      Width           =   1995
      _ExtentX        =   3519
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
      Caption         =   "Data2"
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
   Begin MSAdodcLib.Adodc Data1 
      Height          =   330
      Left            =   780
      Top             =   9900
      Width           =   1935
      _ExtentX        =   3413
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
   Begin VB.Frame FImportes 
      Height          =   5355
      Left            =   8460
      TabIndex        =   22
      Top             =   900
      Width           =   4215
      Begin VB.Label LAbonitos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   81
         Top             =   3480
         Width           =   1935
      End
      Begin VB.Image Image1 
         Height          =   615
         Left            =   240
         Picture         =   "SisCasaEmpeño0203.frx":1E38
         Top             =   180
         Width           =   3810
      End
      Begin VB.Label LReporteExtravio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   48
         Top             =   2640
         Width           =   1935
      End
      Begin VB.Label LBonificacionNC 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   46
         Top             =   3060
         Width           =   1935
      End
      Begin VB.Label LImporteRecibido 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   41
         Top             =   4320
         Width           =   1935
      End
      Begin VB.Label LTotalPagar 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   35
         Top             =   3900
         Width           =   1935
      End
      Begin VB.Label LRecargos 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   34
         Top             =   2220
         Width           =   1935
      End
      Begin VB.Label LImporte 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   2160
         TabIndex        =   32
         Top             =   960
         Width           =   1935
      End
      Begin VB.Label TBonificacion 
         Caption         =   "Bonificación NC:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   30
         Top             =   3120
         Width           =   2355
      End
      Begin VB.Label LCambio 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   28
         Top             =   4740
         Width           =   1935
      End
      Begin VB.Label TRecargos 
         Caption         =   "Recargos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   27
         Top             =   2280
         Width           =   2355
      End
      Begin VB.Label LCapitalRestante 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   375
         Left            =   2160
         TabIndex        =   24
         Top             =   1380
         Width           =   1935
      End
      Begin VB.Label LAbonoCapital 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   13.5
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   405
         Left            =   2160
         TabIndex        =   23
         Top             =   1800
         Width           =   1935
      End
      Begin VB.Label TCapital 
         Caption         =   "Capital a Cambiar:"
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
         Left            =   180
         TabIndex        =   26
         Top             =   1440
         Width           =   2355
      End
      Begin VB.Label Label12 
         Caption         =   "Abono a Capital:"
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
         Left            =   180
         TabIndex        =   25
         Top             =   1860
         Width           =   2355
      End
      Begin VB.Label Label22 
         Caption         =   "Cambio:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   31
         Top             =   4800
         Width           =   2295
      End
      Begin VB.Label Label20 
         Caption         =   "Importe Recibido:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   29
         Top             =   4380
         Width           =   2175
      End
      Begin VB.Label Label4 
         Caption         =   "Importe del Pago:"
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
         Left            =   180
         TabIndex        =   33
         Top             =   1020
         Width           =   2355
      End
      Begin VB.Label Label14 
         Caption         =   "Total a Pagar:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   47
         Top             =   3960
         Width           =   2355
      End
      Begin VB.Label Label15 
         Caption         =   "Reporte Extravío:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   49
         Top             =   2700
         Width           =   2355
      End
      Begin VB.Label Label19 
         Caption         =   "Abonitos:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   255
         Left            =   180
         TabIndex        =   82
         Top             =   3540
         Width           =   2355
      End
   End
   Begin VB.Frame FFolio 
      Height          =   735
      Left            =   60
      TabIndex        =   11
      Top             =   900
      Width           =   7575
      Begin VB.TextBox Campo 
         Alignment       =   1  'Right Justify
         BackColor       =   &H00FFFFFF&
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
         Left            =   660
         TabIndex        =   0
         Top             =   240
         Width           =   1275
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
         Left            =   3840
         TabIndex        =   15
         Top             =   240
         Width           =   3615
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2100
         TabIndex        =   13
         Top             =   300
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio:"
         Height          =   195
         Left            =   180
         TabIndex        =   12
         Top             =   300
         Width           =   735
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   3255
      Left            =   60
      TabIndex        =   10
      Top             =   1620
      Width           =   8355
      Begin VB.TextBox LDescripcion 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Courier New"
            Size            =   6.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00000000&
         Height          =   735
         Left            =   1260
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         TabStop         =   0   'False
         Top             =   2400
         Width           =   5355
      End
      Begin VB.Label LAceptarPagoFacil 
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
         Left            =   7800
         TabIndex        =   83
         Top             =   1320
         Width           =   375
      End
      Begin VB.Label LPlazo 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   20.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H000080FF&
         Height          =   735
         Left            =   6720
         TabIndex        =   77
         Top             =   2400
         Width           =   1515
      End
      Begin VB.Label Label16 
         Caption         =   "Código Plazo:"
         Height          =   255
         Left            =   6720
         TabIndex        =   76
         Top             =   2100
         Width           =   1395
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
         Left            =   6780
         TabIndex        =   68
         Top             =   960
         Width           =   1455
      End
      Begin VB.Label LFolio 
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
         Left            =   5160
         TabIndex        =   67
         Top             =   2040
         Width           =   1455
      End
      Begin VB.Label Label9 
         Caption         =   "Folio:"
         Height          =   195
         Index           =   11
         Left            =   4680
         TabIndex        =   66
         Top             =   2100
         Width           =   1275
      End
      Begin VB.Label LDiasVencimiento 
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
         Left            =   3720
         TabIndex        =   62
         Top             =   2040
         Width           =   855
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
         Left            =   1260
         TabIndex        =   60
         Top             =   2040
         Width           =   1575
      End
      Begin VB.Label LComisiones 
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
         Left            =   1260
         TabIndex        =   58
         Top             =   1680
         Width           =   1575
      End
      Begin VB.Label LDiasRegalo 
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
         Left            =   7680
         TabIndex        =   56
         Top             =   600
         Width           =   555
      End
      Begin VB.Label LInteres 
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
         Left            =   7680
         TabIndex        =   53
         Top             =   1680
         Width           =   555
      End
      Begin VB.Label Label9 
         Caption         =   "Descripción:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   52
         Top             =   2460
         Width           =   1575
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
         Left            =   3720
         TabIndex        =   51
         Top             =   1320
         Width           =   2775
      End
      Begin VB.Label LReporte 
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
         Left            =   3720
         TabIndex        =   44
         Top             =   1680
         Width           =   3735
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
         Left            =   3720
         TabIndex        =   42
         Top             =   960
         Width           =   1395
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
         Left            =   1260
         TabIndex        =   39
         Top             =   1320
         Width           =   1575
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
         Left            =   7260
         TabIndex        =   38
         Top             =   240
         Width           =   975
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
         TabIndex        =   20
         Top             =   960
         Width           =   1575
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
         TabIndex        =   18
         Top             =   600
         Width           =   5955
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
         TabIndex        =   16
         Top             =   240
         Width           =   5955
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   17
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   19
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   21
         Top             =   1020
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   40
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   2940
         TabIndex        =   43
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   6
         Left            =   2940
         TabIndex        =   45
         Top             =   1740
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Categoría:"
         Height          =   195
         Index           =   10
         Left            =   2940
         TabIndex        =   50
         Top             =   1380
         Width           =   1935
      End
      Begin VB.Label Label8 
         Caption         =   "%"
         Height          =   195
         Left            =   7500
         TabIndex        =   54
         Top             =   1740
         Width           =   375
      End
      Begin VB.Label Label17 
         Caption         =   "D.R."
         Height          =   195
         Left            =   7320
         TabIndex        =   57
         Top             =   660
         Width           =   615
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión:"
         Height          =   195
         Index           =   1
         Left            =   120
         TabIndex        =   59
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   2
         Left            =   120
         TabIndex        =   61
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   3
         Left            =   2940
         TabIndex        =   63
         Top             =   2100
         Width           =   1875
      End
      Begin VB.Label TProximoVencimiento 
         Caption         =   "Próximo Vencimiento:"
         Height          =   195
         Left            =   5220
         TabIndex        =   64
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Ace Pago Fácil:"
         Height          =   195
         Index           =   8
         Left            =   6600
         TabIndex        =   84
         Top             =   1380
         Width           =   1335
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   14
      Top             =   0
      Width           =   12690
      _ExtentX        =   22384
      _ExtentY        =   1535
      ButtonWidth     =   2858
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   7
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Guarda Movimiento"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "  F8 Historial Cliente  "
            Object.ToolTipText     =   "Consulta del Historial del Cliente"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl P] Plazos"
            Object.ToolTipText     =   "Plazos a Boletas"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl A] Abonitos"
            Object.ToolTipText     =   "Captura de Abonitos"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl F] Pago Futuro"
            ImageIndex      =   11
         EndProperty
      EndProperty
      BorderStyle     =   1
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   9900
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
            Picture         =   "SisCasaEmpeño0203.frx":25A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":2E7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":3198
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":34B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":37CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":3AE6
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":3E00
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":411A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":4434
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":4D0E
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":5028
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":5902
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":5C1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":64F6
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":6948
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":7222
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":753C
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0203.frx":7856
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Label Label7 
      Alignment       =   1  'Right Justify
      Caption         =   "Último Folio Asignado "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   6.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   375
      Left            =   60
      TabIndex        =   72
      Top             =   0
      Width           =   975
   End
   Begin VB.Label Label6 
      Alignment       =   2  'Center
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   1  'Fixed Single
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   9
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H000000FF&
      Height          =   315
      Left            =   0
      TabIndex        =   71
      Top             =   420
      Width           =   1035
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
         Caption         =   "Historial Cliente"
         Index           =   3
         Shortcut        =   {F8}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Salir"
         Index           =   4
         Shortcut        =   {F9}
      End
      Begin VB.Menu Opciones 
         Caption         =   "Plazos"
         Index           =   5
         Shortcut        =   ^P
      End
      Begin VB.Menu Opciones 
         Caption         =   "Abonitos"
         Index           =   6
         Shortcut        =   ^A
      End
      Begin VB.Menu Opciones 
         Caption         =   "Pago Futuro"
         Index           =   7
         Shortcut        =   ^F
      End
   End
End
Attribute VB_Name = "MBCapturaMovimientosTradicional"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaMovimientosTradicional
'   ARCHIVO     : SisCasaEmpeño0203.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE MOVIMIENTOS TRADICIONAL
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 30-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasVencidos As Integer
Dim KeyFind01 As Long
Dim KeyFind02 As Integer
Dim SwTICKET As Boolean
Dim VDiasRegalo As Integer
Dim VClienteIdentificacion As String
Dim VRecargos As Double
Dim VBonificacionTOTAL As Double
Dim VRecargosCorridos As Double
Dim VDiasCambio As Integer
Dim VEstatusBoleta As String
Dim VTipoPago As String
Dim VPeriodo As Integer
Dim VFechaVencimiento As Date
Dim VFestivo As String
Dim VCapital As Double
Dim VInteres As Double
Dim VAvaluo As Double
Dim VCostoReporte As Double
Dim FolioPago As Long
Dim FolioCambiate As Long
Dim VBoletaReportadaPAG As String
Dim VBoletaReportada As String
Dim VReporteExtravio As Double
Dim VCategoria As Integer
Dim VImporte As Double
Dim VNPeriodo As Integer
Dim VTipoMovimiento As Integer
Dim VTipoRecargo As Integer
Dim FolioSiguiente As Long
Dim VTotal As Double
Dim VInteresTotal As Double
Dim VVencimientos As String
Dim SwInicio As Integer
Dim VDiasAC As Integer
Dim VFechaAC As String
Dim NoUsuarioCAJA As Integer
Dim VRate As Double
Dim VAlmacenaje As Double
Dim VAdministracion As Double
Dim VCustodia As Double
Dim VInteresDividido As Double
Dim VIvaInteres As Double
Dim CAlmacenaje As Double
Dim CAdministracion As Double
Dim CCustodia As Double
Dim CInteresDividido As Double
Dim CIvaInteres As Double
Dim CPrestamo As Double
Dim CPAlmacenaje As Double
Dim CPAdministracion As Double
Dim CPCustodia As Double
Dim CPInteresDividido As Double
Dim CPIvaInteres As Double
Dim CRAlmacenaje As Double
Dim CRAdministracion As Double
Dim CRCustodia As Double
Dim CRInteresDividido As Double
Dim CRIvaInteres As Double
Dim CInteresTotal As Double
Dim CPTotal As Double
Dim CPlazo As Integer
Dim VBonificacion As Double
Dim VDiasBonificacion As Long
Dim VDiasPlazo As Integer
Dim VInteresDiario As Double
Dim FolioNota As Long
Dim VNumeroCliente As Double
Dim VNombreCliente As String
Dim VDiasTranscurridos As Long
Dim VAbonitos As Double
Dim SWLiquidacionRefrendo As Boolean
Dim VAceptarPagoFacil As String
Dim VVAceptarPagoFacil As String
Private Sub Aceptar_Click()
    '----- Valido Total a Pagar
    If Val(StripString(LTotalPagar.Caption)) = 0 And VTipoPago <> "RP" Then
       Mensaje "El Pago NO aplica porque no hay TOTAL A PAGAR"
       Aceptar.SetFocus
       Exit Sub
    End If
    '----- Si es Abono a Capital hago validación visual
    If VTipoPago = "AC" Then
       '----- Paso Valores
       SwESCAPE = False
       Screen.MousePointer = 0
       MBValidacionAbonoCapital.Vencimiento.Caption = VencimientoGLOBAL & " DIAS"
       MBValidacionAbonoCapital.TFechaVencimiento.Caption = FVencimientoGLOBAL
       MBValidacionAbonoCapital.Prestamo.Caption = Format(PrestamoGLOBAL, "$###,###,##0.00")
       MBValidacionAbonoCapital.ValorComercial.Caption = Format(ValorComercialGLOBAL, "$###,###,##0.00")
       MBValidacionAbonoCapital.Comision.Caption = Format(ComisionGLOBAL, "$###,###,##0.00")
       MBValidacionAbonoCapital.Comisiones.Caption = Format(ComisionesGLOBAL, "$###,###,##0.00")
       MBValidacionAbonoCapital.Total.Caption = Format(PrestamoGLOBAL * (1 + (ComisionGLOBAL / 100)), "$###,###,##0.00")
       MBValidacionAbonoCapital.Show 1
       If SwESCAPE = False Then
          '----- Limpiar Datos
          Limpiar
          EliminaBuffers
          Campo(0).Enabled = True
          Campo(0).BackColor = YELLOW
          Campo(0).SetFocus
          Exit Sub
       End If
    End If
    '----- Si es Cambiate a Pagos hago validación visual
    If VTipoPago = "CF" Then
       '----- Paso Valores
       SwESCAPE = False
       MBValidacionCambiatePagos.Plazo.Caption = MesesGLOBAL & " MESES"
       MBValidacionCambiatePagos.TipoPago.Caption = DamePeriodo(TipoPagoGLOBAL)
       MBValidacionCambiatePagos.Pagos.Caption = PagosGLOBAL
       MBValidacionCambiatePagos.Prestamo.Caption = Format(PrestamoGLOBAL, "$###,###,##0.00")
       MBValidacionCambiatePagos.ValorComercial.Caption = Format(ValorComercialGLOBAL, "$###,###,##0.00")
       MBValidacionCambiatePagos.Interes.Caption = Format(ComisionGLOBAL, "##0.00") & " %"
       MBValidacionCambiatePagos.PagoPlazo.Caption = Format(PagoFijoGLOBAL, "$###,###,##0.00")
       MBValidacionCambiatePagos.UltimoPago.Caption = Format(UltimoPagoFijoGLOBAL, "$###,###,##0.00")
       MBValidacionCambiatePagos.Total.Caption = Format(PrestamoGLOBAL * (1 + ((MesesGLOBAL * ComisionGLOBAL) / 100)), "$###,###,##0.00")
       MBValidacionCambiatePagos.Show 1
       If SwESCAPE = False Then
          '----- Limpiar Datos
          Limpiar
          EliminaBuffers
          Campo(0).Enabled = True
          Campo(0).BackColor = YELLOW
          Campo(0).SetFocus
          Exit Sub
       End If
    End If
    '----- Aceptar el Pago
    CantidadPASO = 0
    MBAceptarPago.LTotal.Caption = LTotalPagar.Caption
    MBAceptarPago.Show 1
    DoEvents
    '----- Importe Recibido
    LImporteRecibido.Caption = Format(CantidadPASO, "$###,##0.00")
    CalculaTotales
    Opciones_Click 1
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
          If Val(Campo(0).Text) <> 0 Then
             '----- Obtengo Datos de la Boleta
              Set D1 = New ADODB.Recordset
              Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                     "TipoPrestamo = 'TR'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 '----- Valido Estatus de la Boleta
                 VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
                 VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
                 Select Case VEstatusBoleta
                        Case Is = "LI"
                             Mensaje "La Boleta está Liquidada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "EN"
                             Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "RE"
                             Mensaje "La Boleta está Refrendada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "AC"
                             Mensaje "La Boleta está Liquidada por Abono a Capital": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CF"
                             Mensaje "La Boleta está Liquidada por Cambio a Pagos": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CN"
                             Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CI"
                             Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CA"
                             Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                 End Select
                 '----- Despliego valores de la Boleta
                 LFolio.Caption = Campo(0).Text
                 LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                 LCliente.Caption = Trim(Mid(VClienteIdentificacion, 1, 60))
                 LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                 LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                 LDiasVencimiento.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
                 LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                 LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                 LComisiones.Caption = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
                 LTotal.Caption = Format(IIf(IsNull(D1!Prestamo), 0, D1!Prestamo) + IIf(IsNull(D1!Interes), 0, D1!Interes), "$##,###,##0.00")
                 LCategoria.Caption = DameNombreCategoria(D1!NoCategoria)
                 LInteres.Caption = IIf(IsNull(D1!PInteres), 0, D1!PInteres)
                 LDescripcion.Text = DameDescripcionBoleta(NoSucursalGLOBAL, D1!folio)
                 LAceptarPagoFacil.Caption = IIf(IsNull(D1!AceptarPagoFacil), "", Trim(D1!AceptarPagoFacil))
                 LDiasRegalo.Caption = IIf(IsNull(D1!DiasRegalo), 0, IIf(D1!DiasRegalo < 0, 0, D1!DiasRegalo))
                 LPlazo.Caption = DameCodigoPlazo(NoSucursalGLOBAL, Val(Campo(0).Text))
                 '----- Obtengo si la Boleta Acepta el Pago Fácil
                 VVAceptarPagoFacil = IIf(IsNull(D1!AceptarPagoFacil), "NO", Trim(D1!AceptarPagoFacil))
                 '----- Obtengo si la Boleta está Reportada o no
                 VBoletaReportada = ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text))
                 VBoletaReportadaPAG = ExisteReportePagado(NoSucursalGLOBAL, Val(Campo(0).Text))
                 If VBoletaReportada = "S" Then LReporte.Caption = "BOLETA REPORTADA" Else LReporte.Caption = "BOLETA NO REPORTADA"
                 '----- Obtengo Valores Temporales
                 VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
                 VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
                 '----- Habilito Botones
                 FBotones.Enabled = True
                 TipoPago(0).SetFocus
                 Exit Sub
              Else
                 Mensaje "El Número de la Boleta NO Existe": Campo(0).Text = "": Campo(0).SetFocus
                 Exit Sub
              End If
          Else
              Campo(0).SetFocus
          End If
       End If
    End If
    If Index = 0 Then KeyAscii = SetKey(KeyAscii, "6")
End Sub
Private Sub Campo_LostFocus(Index As Integer)
    Campo(Index).BackColor = WHITE
End Sub
Private Sub DespliegaCredencial_Click()
    '----- Despliego Credencial de Elector
    If Vacio(Trim(LCliente.Caption)) = "N" Then
       ClientePASO = Trim(LCliente.Caption)
       MBMuestraCredencialCliente.LNombre.Caption = Trim(LCliente.Caption)
       MBMuestraCredencialCliente.Show 1
    End If
    If Campo(0).Enabled = True Then Campo(0).SetFocus
End Sub

Private Sub DPagosPendientes_DblClick()
    '----- Pido Autorización para la Bonificación de Recargos
    If Data1.Recordset!RecargosReales <> 0 Then
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Bonificación Recargos"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para Bonificar los Recargos de la Boleta"
          DPagosPendientes.SetFocus
          Exit Sub
       End If
       '----- Determino Bonificación de Recargos
       CantidadPASO = 0: TipoRecargoGLOBAL = 0: MotivoPASO = "*"
       FolioPASO = Data1.Recordset!folio: RefrendoPASO = Data1.Recordset!NoPago
       RecargoNormalGLOBAL = Data1.Recordset!RecargosReales
       RecargoCorridoGLOBAL = Data1.Recordset!RecargosCorridos
       MBCapturaRecargos.Show 1
       DoEvents
       If TipoRecargoGLOBAL <> 0 Then
          '----- Modifico Recargo
          Sql = "UPDATE PagosPendientesBUFFER SET Recargos = " & CantidadPASO & ", MotivoRecargo = '" & MotivoPASO & "', NoUsuarioRecargo = " & NoUsuarioAutorizoGLOBAL & ", TipoRecargo = " & TipoRecargoGLOBAL & " " & _
                "WHERE Folio = " & FolioPASO & " AND NoPago = " & RefrendoPASO
          SBUFFER.Execute (Sql)
          '----- Refresco Grids
          RefrescaGrids
          '----- Posiciono Folio Cambiado
          Data1.Recordset.MoveFirst
          Data1.Recordset.Find "Folio = " & FolioPASO
          Data1.Recordset.Find "NoPago = " & RefrendoPASO
          DPagosPendientes.SetFocus
          '----- Recalculo Valores
          CalculaTotales
       End If
    End If
End Sub
Private Sub DPagosPendientes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RETURN Then
       If Campo(0).Enabled = True Then Campo(0).SetFocus
    End If
    If KeyCode = KEY_F1 Then
       Aceptar_Click
    End If
    If KeyCode = KEY_F2 Then
       DPagosPendientes_DblClick
    End If
End Sub
'Private Sub DPagosPendientes_RowColChange(LastRow As Variant, ByVal LastCol As Integer)
Private Sub DPagosPendientes_SelChange(Cancel As Integer)
    If Datavacio(Data1.Recordset, "") = False Then
       '----- Obtengo Datos de la Boleta
       Set D1 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Folio = " & Data1.Recordset!folio & " AND " & _
                                              "TipoPrestamo = 'TR'"
       D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D1, "") = False Then
          Screen.MousePointer = 11
          '----- Valido Estatus de la Boleta
          VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
          VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
          '----- Despliego valores de la Boleta
          LFolio.Caption = IIf(IsNull(D1!folio), 0, D1!folio)
          LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
          LCliente.Caption = Trim(Mid(VClienteIdentificacion, 1, 60))
          LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
          LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
          LDiasVencimiento.Caption = IIf(IsNull(D1!Periodo), "", D1!Periodo & " DIAS")
          LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
          LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
          LComisiones.Caption = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
          LTotal.Caption = Format(IIf(IsNull(D1!Prestamo), 0, D1!Prestamo) + IIf(IsNull(D1!Interes), 0, D1!Interes), "$##,###,##0.00")
          LCategoria.Caption = DameNombreCategoria(D1!NoCategoria)
          LInteres.Caption = IIf(IsNull(D1!PInteres), 0, D1!PInteres)
          LDescripcion.Text = DameDescripcionBoleta(NoSucursalGLOBAL, D1!folio)
          LDiasRegalo.Caption = IIf(IsNull(D1!DiasRegalo), 0, IIf(D1!DiasRegalo < 0, 0, D1!DiasRegalo))
          LPlazo.Caption = DameCodigoPlazo(NoSucursalGLOBAL, D1!folio)
          '----- Obtengo Valores Temporales
          VPeriodo = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
          VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
          '----- Obtengo si la Boleta está Reportada o no
          VBoletaReportada = ExisteReporte(NoSucursalGLOBAL, D1!folio)
          VBoletaReportadaPAG = ExisteReportePagado(NoSucursalGLOBAL, D1!folio)
          If VBoletaReportada = "S" Then LReporte.Caption = "BOLETA REPORTADA" Else LReporte.Caption = "BOLETA NO REPORTADA"
          '----- Obtengo Nueva Fecha de Vencimiento
          If Data1.Recordset!Estatus = "RE" Then
             TProximoVencimiento.Visible = True
             LProximoVencimiento.Visible = True
             If Data1.Recordset!DiasVencidos = 0 Then
                LProximoVencimiento.Caption = Format(DameFechaVencimientoTradicional(CDate(FechaSISTEMA), DamePeriodoBoleta(NoSucursalGLOBAL, D1!folio), VFestivo), "dd-mmm-yyyy")
             Else
                LProximoVencimiento.Caption = Format(DameFechaVencimientoTradicional(CDate(FechaSISTEMA), DamePeriodoBoleta(NoSucursalGLOBAL, D1!folio), VFestivo), "dd-mmm-yyyy")
             End If
          Else
             TProximoVencimiento.Visible = False
             LProximoVencimiento.Visible = False
          End If
          '----- Elimino Buffer
          SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
          '----- Cargo Refrendos Realizados
          Set D2 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "Folio = " & D1!folio & " AND " & _
                                                            "Estatus <> 'PE' " & _
                                                            "ORDER BY Refrendo"
          D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D2, "") = False Then
             D2.MoveFirst
             While Not D2.EOF
                   '----- Inserto Refrendo en Buffer
                   Sql = "INSERT INTO PagosRealizarBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, Estatus) " & _
                         "VALUES(" & D2!folio & ", " & D2!REFRENDO & ", '" & D2!FechaVencimiento & "', '" & Format(Mid(D2!FechaVencimiento, 7, 2) + "/" + Mid(D2!FechaVencimiento, 5, 2) + "/" + Mid(D2!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D2!Interes & ", '" & D2!Estatus & "')"
                   SBUFFER.Execute (Sql)
                   '----- Siguiente Registro
                   D2.MoveNext
             Wend
          End If
          '----- Obtengo Pagos Realizados
          Set D3 = New ADODB.Recordset
          Sql = "SELECT * FROM PagosRealizarBUFFER ORDER BY NoPago"
          D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
          Set Data2.Recordset = D3
          Screen.MousePointer = 0
          '----- Valido los Abonitos
          VAbonitos = DameAbonitos(NoSucursalGLOBAL, Data1.Recordset!folio)
          If VAbonitos <> 0 Then
             TipoPago(4).Caption = "Abonitos" & Salto & Format(VAbonitos, "$###,##0.00")
             TipoPago(4).BackColor = &H80FFFF
          Else
             TipoPago(4).Caption = "Abonitos"
             TipoPago(4).BackColor = &H8000000F
          End If
       End If
       '----- Valido si ya hay Abonito
       If Data1.Recordset!Abonito <> 0 Then
          TipoPago(4).Enabled = False
          TipoPago(4).BackColor = &H8000000F
       Else
          TipoPago(4).Enabled = True
       End If
    End If
    '----- Calculo Totales
    CalculaTotales
End Sub

Private Sub Form_Load()
    SwInicio = 0
    '----- Determino Fecha de Pago
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Obtengo Parámetros del Sistema
    ObtengoParametros
    '----- Inicializo Valores
    Limpiar
    EliminaBuffers
    '----- Establezco Controles
    FFolio.Enabled = True
    FPagos.Enabled = False
    '----- Despliego la Impresora Predeterminada
    BarraEstatus(0).Caption = " Impresora de Ticket: " & ImpresoraTicketGLOBAL
End Sub
Private Sub LDescripcion_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 46 Then
       KeyCode = 0
    End If
End Sub
Private Sub LDescripcion_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub
Private Sub LPlazo_Click()
    '----- Despliego Comentario del Palzo
    If Vacio(LPlazo.Caption) = "N" Then
       MBMuestraComentarioPlazo.LComentario.Caption = DameComentarioPlazo(NoSucursalGLOBAL, Val(LFolio.Caption))
       MBMuestraComentarioPlazo.Show 1
       DoEvents
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido que haya Importe a Pagar
                If Val(StripString(LImporteRecibido.Caption)) = 0 And VTipoPago <> "RP" And VTipoPago <> "CP" Then
                   Mensaje "Favor de Capturar el IMPORTE RECIBIDO"
                   If Aceptar.Enabled = True Then Aceptar.SetFocus
                   Exit Sub
                End If
                '----- Valido que el Importe a Pagar no sea NEGATIVO
                If Val(StripString(LImporteRecibido.Caption)) < Val(StripString(LTotalPagar.Caption)) Then
                   Mensaje "El IMPORTE RECIBIDO no puede ser menor al Total a Pagar"
                   Aceptar.SetFocus
                   Exit Sub
                End If
                '----- Confirmar Pago
                If Siono("Desea Confirmar el Movimiento ?") = True Then
                   '----- Valido si el Usuario tiene Solicitud de Cambio de Caja
                   If CambioCajaGLOBAL = "SI" Then
                      UsuarioPASO = ""
                      MBCapturaCaja.Show 1
                      If UsuarioPASO = "" Then
                         Aceptar.SetFocus
                         Exit Sub
                      End If
                      NoUsuarioCAJA = DameNumeroUsuario(UsuarioPASO)
                   Else
                      NoUsuarioCAJA = NoUsuarioGLOBAL
                   End If
                   Screen.MousePointer = 11
                   '----- Grabo los Pagos Efectuados
                   GraboPagos
                   '----- Imprimo el Ticket del Pago
                   If ConTICKET = "SI" Then
                      ImprimeTicketPago
                      ImprimeTicketFinal
                   End If
                   '----- Imprimo Ticket de Bonificación de Recargos
                   If ConTICKET = "SI" Then
                      If Val(StripString(LBonificacion.Caption)) <> 0 Then
                         ImprimeTicketBonificacion
                      End If
                   End If
                   '----- Imprimo Tickets de Bonificaciones Automáticas por PAGO ANTICIPADO
                   If ConTICKET = "SI" Then
                      If Val(StripString(LBonificacionNC.Caption)) <> 0 Then
                         '----- Imprimo Bonificación POR PAGO ANTICIPADO
                         Set D3 = New ADODB.Recordset
                         Sql = "SELECT * FROM PagosPendientesBUFFER WHERE Bonificacion <> 0 ORDER BY Folio, NoPago"
                         D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                         If Datavacio(D3, "") = False Then
                            While Not D3.EOF
                                  '----- Obtengo Número de Cliente
                                  VNumeroCliente = DameNumeroClienteBoleta(NoSucursalGLOBAL, D3!folio)
                                  '----- Obtengo Nombre de Cliente
                                  VNombreCliente = DameNombreCliente(VNumeroCliente)
                                  '----- Imprimo Ticket
                                  ImprimeTicketBonificacionNotasCredito D3!folio, D3!NoPago, D3!Bonificacion, VNumeroCliente, VNombreCliente
                                  '----- Siguiente Registro
                                  D3.MoveNext
                            Wend
                         End If
                      End If
                   End If
                   '----- Imprimo Tickets de Bonificaciones Automáticas por ABONITOS
                   If ConTICKET = "SI" Then
                      If Val(StripString(LAbonitos.Caption)) <> 0 Then
                         '----- Imprimo Bonificación POR ABONITOS
                         Set D3 = New ADODB.Recordset
                         Sql = "SELECT * FROM PagosPendientesBUFFER WHERE Abonito <> 0 ORDER BY Folio, NoPago"
                         D3.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                         If Datavacio(D3, "") = False Then
                            While Not D3.EOF
                                  '----- Obtengo Número de Cliente
                                  VNumeroCliente = DameNumeroClienteBoleta(NoSucursalGLOBAL, D3!folio)
                                  '----- Obtengo Nombre de Cliente
                                  VNombreCliente = DameNombreCliente(VNumeroCliente)
                                  '----- Imprimo Ticket
                                  ImprimeTicketBonificacionAbonitos D3!folio, D3!NoPago, D3!Abonito, VNumeroCliente, VNombreCliente
                                  '----- Siguiente Registro
                                  D3.MoveNext
                            Wend
                         End If
                      End If
                   End If
                   Screen.MousePointer = 0
                   '----- Captura Denominación de BILLETE / MONEDA
                   CantidadImportePASO = Val(Format(LImporteRecibido.Caption, "00000000000000.00"))
                   CambioPASO = 0
                   If Val(Format(LCambio.Caption, "00000000000000.00")) <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
                   NoCajaPASO = NumeroCAJA
                   ProvienePASO = "MOVIMIENTOS TRADICIONAL"
                   TipoPASO = "ENTRADA"
                   SignoPASO = "+"
                   FolioMovimientoPASO = 0
                   PagoPASO = 0
                   MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                   MBCapturaDenominacion.LImporte.Caption = LImporteRecibido.Caption
                   MBCapturaDenominacion.Show 1
                   DoEvents
                   '----- Valido Captura de Cambio
                   If Val(Format(LCambio.Caption, "00000000000000.00")) <> 0 Then
                      CantidadImportePASO = Val(Format(LCambio.Caption, "00000000000000.00"))
                      CambioPASO = 0
                      MensajePASO = "SI"
                      NoCajaPASO = NumeroCAJA
                      ProvienePASO = "CAMBIO"
                      TipoPASO = "SALIDA"
                      SignoPASO = "-"
                      FolioMovimientoPASO = 0
                      PagoPASO = 0
                      MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                      MBCapturaDenominacion.LImporte.Caption = LCambio.Caption
                      MBCapturaDenominacion.Show 1
                      DoEvents
                   End If
                End If
                '----- Limpio Campos
                Limpiar
                EliminaBuffers
                '----- Establezco Controles
                FFolio.Enabled = True
                FPagos.Enabled = True
                Campo(0).Enabled = True
                Campo(0).BackColor = YELLOW
                Campo(0).SetFocus
           
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
                EliminaBuffers
                Campo(0).Enabled = True
                Campo(0).BackColor = YELLOW
                Campo(0).SetFocus
                      
           Case Is = 3
                '----- Historial del Cliente
                MBUtileriasProcesosHistorialCliente.Show 1
                DoEvents
                      
           Case Is = 4
                Unload Me
                Exit Sub
    
           Case Is = 5
                '----- Plazos
                MBUtileriasPlazosCaptura.Show 1
                DoEvents
                '---- Actualizo si hay un Plazo Nuevo
                LPlazo.Caption = DameCodigoPlazo(NoSucursalGLOBAL, Val(Campo(0).Text))
                LPlazo.Refresh
    
           Case Is = 6
                '----- Capturar Abonitos
                If Vacio(Trim(LCliente.Caption)) = "N" And Val(Campo(0).Text) <> 0 Then
                   AbonitoPASO = 0
                   EstatusPASO = "TR"
                   FolioPASO = Val(Campo(0).Text)
                   PrestamoPASO = Val(Format(LPrestamo.Caption, "00000000000000.00"))
                   ComisionPASO = Val(Format(LComisiones.Caption, "00000000000000.00"))
                   MBCapturaAbonitos.Mnu_Opciones_Aplicar.Enabled = False
                   MBCapturaAbonitos.Toolbar1.Buttons(2).Enabled = False
                   MBCapturaAbonitos.LCliente.Caption = Trim(LCliente.Caption)
                   MBCapturaAbonitos.Show 1
                   DoEvents
                End If
    
           Case Is = 7
                '----- Pago Futuro
                MBHerramientasCalculoPagosFuturo.Show 1
                EliminaBuffers
                Limpiar
                DoEvents
    End Select
End Sub
Private Sub TipoPago_Click(Index As Integer)
    '----- Verifico si la Boleta esta Bloqueada
    If ExisteBloqueo(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
       MBMensajeBoletaReportada.Caption = "   SICAE - BOLETAS - Boleta BLOQUEADA"
       MBMensajeBoletaReportada.Titulo.ForeColor = NARANJA
       MBMensajeBoletaReportada.Titulo.FontSize = 18
       MBMensajeBoletaReportada.Titulo.Caption = "La Boleta está BLOQUEADA," + Salto & _
                                                 "favor de solicitar al encargado" + Salto + _
                                                 "de ARCHIVO que sea" + Salto + _
                                                 "DESBLOQUEADA," + Salto + _
                                                 "de otra manera no se podrá" + Salto + _
                                                 "realizar ningún movimiento" + Salto + Salto + _
                                                 "Motivo: " + BloqueoPASO
       MBMensajeBoletaReportada.Show 1
       DoEvents
       Limpiar
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Ejecuto Diferentes Pagos Tradicionales
    Select Case Index
           Case Is = 0
                '******************************************
                '*                                        *
                '*     Refrendo de Boleta Tradicional     *
                '*                                        *
                '******************************************
                '----- Valido que haya Número de Folio
                If Vacio(Campo(0).Text) = "S" Then
                   Call Mensaje("Favor de Teclear Número de Folio")
                   Call Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que NO se repita la Boleta
                If ExisteBoletaBuffer(Val(Campo(0).Text)) = "S" Then
                   Call Mensaje("El Folio de la Boleta YA Existe Capturado, por favor Verifique")
                   Campo(0).Text = ""
                   Call Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Determino Indicadores de Refrendos
                VTipoPago = "RE"
                SwTICKET = True
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" And VBoletaReportadaPAG = "N" Then
                   VReporteExtravio = VCostoReporte
                End If
                '----- Cargo Refrendo Pendiente
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEBoletasTradicional WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                  "Estatus = 'PE' " & _
                                                                  "ORDER BY Refrendo"

                Call D0.Open(Sql, SCONEXION, adOpenKeyset, adLockOptimistic)
                If Datavacio(D0, "") = False Then
                   Call D0.MoveFirst
                   While Not D0.EOF
                         '----- Calculo Días Vencidos
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Bonificación en caso de haber
                         VDiasPlazo = DamePlazoBoleta(NoSucursalGLOBAL, D0!folio)
                         VBonificacion = 0
                         If VVAceptarPagoFacil = "SI" Then
                         'If Val(Format(D0!Capital, "00000000000000.00")) >= 100 And VDiasPlazo = 30 Then
                            VDiasBonificacion = CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 5, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")) - CDate(FechaSISTEMA)
                            If VDiasBonificacion > 0 Then
                                VDiasTranscurridos = VDiasPlazo - VDiasBonificacion
                                If VDiasTranscurridos < 0 Then
                                    VDiasTranscurridos = 0
                                End If
                                If VDiasTranscurridos >= 0 Then
                                    If VDiasTranscurridos >= 0 And VDiasTranscurridos <= 15 Then
                                       VBonificacion = Val(Format(D0!Interes / 2, "00000000000000.00"))
                                    End If
                                    If VDiasTranscurridos >= 16 And VDiasTranscurridos <= 21 Then
                                        VBonificacion = Val(Format(D0!Interes / 4, "00000000000000.00"))
                                    End If
                                End If
                            End If
                        End If
                         '----- Inserto Refrendo en Buffer
                         Sql = "INSERT INTO PagosPendientesBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, RecargosReales, Estatus, Capital, Interes, ReporteExtravio, MotivoRecargo, NoUsuarioRecargo, TipoRecargo, Bonificacion) " & _
                               "VALUES(" & Val(Campo(0).Text) & ", " & D0!REFRENDO & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!Interes & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & VRecargos & ", 'RE', " & D0!Capital & ", " & D0!Interes & ", " & VReporteExtravio & ", '*', 0, 0, " & VBonificacion & ")"
                         SBUFFER.Execute (Sql)
                         '----- Guardo Valores
                         KeyFind01 = Val(Campo(0).Text): KeyFind02 = D0!REFRENDO
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                '----- Pongo Focus en Pagos Pendientes
                Call Limpiar
                FFolio.Enabled = True
                FImportes.Enabled = True
                FBotones.Enabled = True
                FPagos.Enabled = True
                TipoPago(2).Enabled = False
                TipoPago(3).Enabled = False
                TipoPago(4).Enabled = True
                Call CalculaTotales
                '----- Refresca Grids
                Call RefrescaGrids
                '----- Me Posiciono en Folio Capturado
                Call Data1.Recordset.MoveFirst
                Data1.Recordset.Find "Folio = " & KeyFind01
                Data1.Recordset.Find "NoPago = " & KeyFind02
                Call DPagosPendientes.SetFocus
               
           Case Is = 1
                '*********************************
                '*                               *
                '*     L i q u i d a c i ó n     *
                '*                               *
                '*********************************
                '----- Valido que haya Número de Folio
                If Vacio(Campo(0).Text) = "S" Then
                   Mensaje "Favor de Teclear Número de Folio"
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que NO se repita la Boleta
                If ExisteBoletaBuffer(Val(Campo(0).Text)) = "S" Then
                   Mensaje "El Folio de la Boleta YA Existe Capturada, por favor Verifique"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Detengo la Liquidación si la Boleta si esta Reportada por Extravio
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Determino Indicadores de Liquidaciones
                VTipoPago = "LI"
                SwTICKET = True
                '----- Cargo Refrendo Pendiente a Liquidar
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
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Bonificación en caso de haber
                         VDiasPlazo = DamePlazoBoleta(NoSucursalGLOBAL, D0!folio)
                         VBonificacion = 0
                         If VVAceptarPagoFacil = "SI" Then
                         'If Val(Format(D0!Capital, "00000000000000.00")) >= 100 And VDiasPlazo = 30 Then
                            VDiasBonificacion = CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 5, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")) - CDate(FechaSISTEMA)
                            If VDiasBonificacion >= 0 Then
                               VDiasTranscurridos = VDiasPlazo - VDiasBonificacion
                               If VDiasTranscurridos < 0 Then VDiasTranscurridos = 0
                               If VDiasTranscurridos >= 0 Then
                                  If VDiasTranscurridos >= 0 And VDiasTranscurridos <= 15 Then
                                     VBonificacion = Val(Format(D0!Interes / 2, "00000000000000.00"))
                                  End If
                                  If VDiasTranscurridos >= 16 And VDiasTranscurridos <= 21 Then
                                     VBonificacion = Val(Format(D0!Interes / 4, "00000000000000.00"))
                                  End If
                               End If
                            End If
                         End If
                         '----- Inserto Refrendo en Buffer
                         Sql = "INSERT INTO PagosPendientesBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, RecargosReales, Estatus, Capital, Interes, ReporteExtravio, MotivoRecargo, NoUsuarioRecargo, TipoRecargo, Bonificacion) " & _
                               "VALUES(" & Val(Campo(0).Text) & ", " & D0!REFRENDO & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!Capital + D0!Interes & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & VRecargos & ", 'LI', " & D0!Capital & ", " & D0!Interes & ", " & VReporteExtravio & ", '*', 0, 0, " & VBonificacion & ")"
                         SBUFFER.Execute (Sql)
                         '----- Guardo Valores
                         KeyFind01 = Val(Campo(0).Text): KeyFind02 = D0!REFRENDO
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                '----- Pongo Focus en Pagos Pendientes
                Limpiar
                FFolio.Enabled = True
                FImportes.Enabled = True
                FBotones.Enabled = True
                FPagos.Enabled = True
                TipoPago(2).Enabled = False
                TipoPago(3).Enabled = False
                TipoPago(4).Enabled = True
                CalculaTotales
                '----- Refresca Grids
                RefrescaGrids
                '----- Me Posiciono en Folio Capturado
                Data1.Recordset.MoveFirst
                Data1.Recordset.Find "Folio = " & KeyFind01
                Data1.Recordset.Find "NoPago = " & KeyFind02
                DPagosPendientes.SetFocus
                
           Case Is = 2
                '*****************************************
                '*                                       *
                '*     A b o n o   a   C a p i t a l     *
                '*                                       *
                '*****************************************
                VTipoPago = "AC"
                SwTICKET = True
                VDiasAC = 0
                '----- Detengo la Liquidación Virtual si la Boleta si esta Reportada por Extravio
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Cargo Liquidación Virtual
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
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Bonificación en caso de haber
                         VDiasPlazo = DamePlazoBoleta(NoSucursalGLOBAL, D0!folio)
                         VBonificacion = 0
                         If VVAceptarPagoFacil = "SI" Then
                         'If Val(Format(D0!Capital, "00000000000000.00")) >= 100 And VDiasPlazo = 30 Then
                            VDiasBonificacion = CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 5, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")) - CDate(FechaSISTEMA)
                            If VDiasBonificacion >= 0 Then
                               VDiasTranscurridos = VDiasPlazo - VDiasBonificacion
                               If VDiasTranscurridos < 0 Then VDiasTranscurridos = 0
                               If VDiasTranscurridos >= 0 Then
                                  If VDiasTranscurridos >= 0 And VDiasTranscurridos <= 15 Then
                                     VBonificacion = Val(Format(D0!Interes / 2, "00000000000000.00"))
                                  End If
                                  If VDiasTranscurridos >= 16 And VDiasTranscurridos <= 21 Then
                                     VBonificacion = Val(Format(D0!Interes / 4, "00000000000000.00"))
                                  End If
                               End If
                            End If
                         End If
                         '----- Inserto Refrendo en Buffer
                         Sql = "INSERT INTO PagosPendientesBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, RecargosReales, Estatus, Capital, Interes, ReporteExtravio, MotivoRecargo, NoUsuarioRecargo, TipoRecargo, Bonificacion) " & _
                               "VALUES(" & Val(Campo(0).Text) & ", " & D0!REFRENDO & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!Interes & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & VRecargos & ", 'AC', " & D0!Capital & ", " & D0!Interes & ", " & VReporteExtravio & ", '*', 0, 0, " & VBonificacion & ")"
                         SBUFFER.Execute (Sql)
                         '----- Obtengo Capital Virtual
                         VCapital = D0!Capital
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                '----- Pongo Focus en Pagos Pendientes
                FFolio.Enabled = True
                FImportes.Enabled = True
                TipoPago(0).Enabled = False
                TipoPago(1).Enabled = False
                TipoPago(2).Enabled = False
                TipoPago(3).Enabled = False
                TipoPago(4).Enabled = True
                FPagos.Enabled = True
                Campo(0).Enabled = False
                CalculaTotales
                '----- Paso Valores Temporales
                VencimientoGLOBAL = VPeriodo: CategoriaGLOBAL = VCategoria
                PrestamoGLOBAL = Val(StripString(LPrestamo.Caption))
                ComisionGLOBAL = Val(StripString(LInteres.Caption))
                AbonoGLOBAL = 0: SwESCAPE = False: ValorComercialGLOBAL = 0: ComisionesGLOBAL = 0: DiasCambioGLOBAL = 0: FVencimientoGLOBAL = "": MotivoInteresPASO = ""
                '----- Capturo Abono a Capital
                MBAbonoCapital.Show 1
                DoEvents
                If SwESCAPE = False Then
                   Limpiar
                   EliminaBuffers
                   Campo(0).Enabled = True
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Agrego Días de Gracia al Vencimiento en caso de haber
                VDiasAC = DiasCambioGLOBAL - (CDate(FVencimientoGLOBAL) - CDate(FechaSISTEMA))
                '----- Refresca Grids
                RefrescaGrids
                '----- Valido si hubo Captura
                If SwESCAPE = True Then
                   '----- Despliego Abono a Capital
                   LAbonoCapital.Caption = Format(AbonoGLOBAL, "$###,###,##0.00")
                   '----- Despliego Captial Virtual
                   LCapitalRestante.Caption = Format(VCapital, "$###,###,##0.00")
                   TCapital.Caption = "Capital Virtual:"
                   LCapitalRestante.Refresh
                   TCapital.Refresh
                   '----- Calculo Totales
                   CalculaTotales
                   Aceptar.SetFocus
                End If
                '----- Despliego Estatus de Abono a Capital
                LTituloAbono.Visible = True
                LTituloAbono.Caption = "Préstamo Nuevo: " & Format(PrestamoGLOBAL, "$###,##0.00") & Salto & _
                                       "Vencimiento: " & FVencimientoGLOBAL & "   " & IIf(VDiasAC > 0, "Días Adicionales: " & VDiasAC, "")
    
           Case Is = 3
                '***************************************
                '*                                     *
                '*     C a m b i o   a   P a g o s     *
                '*                                     *
                '***************************************
                VTipoPago = "CF"
                SwTICKET = True
                '----- Detengo la Liquidación Virtual si la Boleta si esta Reportada por Extravio
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Cargo Refrendo Pendiente a Liquidar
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
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!Capital + D0!Interes, VDiasVencidos)
                         '----- Calculo Bonificación en caso de haber
                         VDiasPlazo = DamePlazoBoleta(NoSucursalGLOBAL, D0!folio)
                         VBonificacion = 0
                         If VVAceptarPagoFacil = "SI" Then
                         'If Val(Format(D0!Capital, "00000000000000.00")) >= 100 And VDiasPlazo = 30 Then
                            VDiasBonificacion = CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 5, 2) + "/" + _
                                                             Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")) - CDate(FechaSISTEMA)
                            If VDiasBonificacion >= 0 Then
                               VDiasTranscurridos = VDiasPlazo - VDiasBonificacion
                               If VDiasTranscurridos < 0 Then VDiasTranscurridos = 0
                               If VDiasTranscurridos >= 0 Then
                                  If VDiasTranscurridos >= 0 And VDiasTranscurridos <= 15 Then
                                     VBonificacion = Val(Format(D0!Interes / 2, "00000000000000.00"))
                                  End If
                                  If VDiasTranscurridos >= 16 And VDiasTranscurridos <= 21 Then
                                     VBonificacion = Val(Format(D0!Interes / 4, "00000000000000.00"))
                                  End If
                               End If
                            End If
                         End If
                         '----- Inserto Refrendo en Buffer
                         Sql = "INSERT INTO PagosPendientesBUFFER(Folio, NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, RecargosReales, Estatus, Capital, Interes, ReporteExtravio, MotivoRecargo, NoUsuarioRecargo, TipoRecargo, Bonificacion) " & _
                               "VALUES(" & Val(Campo(0).Text) & ", " & D0!REFRENDO & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!Interes & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & VRecargos & ", 'CF', " & D0!Capital & ", " & D0!Interes & ", " & VReporteExtravio & ", '*', 0, 0, " & VBonificacion & ")"
                         SBUFFER.Execute (Sql)
                         '----- Obtengo Capital Virtual
                         VCapital = D0!Capital
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                '----- Pongo Focus en Pagos Pendientes
                FFolio.Enabled = True
                FImportes.Enabled = True
                FPagos.Enabled = True
                TipoPago(0).Enabled = False
                TipoPago(1).Enabled = False
                TipoPago(2).Enabled = False
                TipoPago(3).Enabled = False
                TipoPago(4).Enabled = True
                Campo(0).Enabled = False
                CalculaTotales
                '----- Captura de Nuevo Préstamo de Pagos
                CategoriaGLOBAL = VCategoria
                PrestamoGLOBAL = Val(StripString(LPrestamo.Caption))
                FolioGLOBAL = Val(Campo(0).Text)
                NoUsuarioComisionGLOBAL = 0
                MotivoComisionGLOBAL = "*"
                PromocionPASO = 0
                NumeroPromocionPASO = 0
                DiferenciaGLOBAL = 0
                CotizacionGLOBAL = 0
                NoUsuarioPromocionesGLOBAL = 0
                MBCapturaCambiatePagos.Show 1
                DoEvents
                If SwESCAPE = False Then
                   Limpiar
                   EliminaBuffers
                   Campo(0).Enabled = True
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Refresca Grids
                RefrescaGrids
                '----- Valido si hubo Captura
                If SwESCAPE = True Then
                   '----- Despliego Captial Virtual
                   LCapitalRestante.Caption = Format(PrestamoGLOBAL, "$###,###,##0.00")
                   TCapital.Caption = "Capital Virtual:"
                   LCapitalRestante.Refresh
                   TCapital.Refresh
                   '----- Calculo Totales
                   CalculaTotales
                   Aceptar.SetFocus
                End If
                '----- Despliego Estatus de Abono a Capital
                LTituloAbono.Visible = True
                LTituloAbono.Caption = "Préstamo Nuevo: " & Format(PrestamoGLOBAL, "$###,##0.00") & Salto & _
                                       "Meses: " & MesesGLOBAL & "    Pagos: " & PagosGLOBAL & "    Pago: " & Format(PagoFijoGLOBAL, "$###,##0.00")
    
           Case Is = 4
                '**********************************************
                '*                                            *
                '*     A P L I C A R      A b o n i t o s     *
                '*                                            *
                '**********************************************
                If Vacio(Trim(LCliente.Caption)) = "N" Then
                   AbonitoPASO = 0
                   FolioPASO = Data1.Recordset!folio
                   NoPagoPASO = Data1.Recordset!NoPago
                   PrestamoPASO = Val(Format(LPrestamo.Caption, "00000000000000.00"))
                   ComisionPASO = Val(Format(LComisiones.Caption, "00000000000000.00"))
                   EstatusPASO = Data1.Recordset!Estatus
                   MBCapturaAbonitos.Mnu_Opciones_Captura.Enabled = False
                   MBCapturaAbonitos.Toolbar1.Buttons(1).Enabled = False
                   MBCapturaAbonitos.LCliente.Caption = Trim(LCliente.Caption)
                   MBCapturaAbonitos.Show 1
                   If AbonitoPASO <> 0 Then
                      '----- Modifico Recargo
                      Sql = "UPDATE PagosPendientesBUFFER SET Abonito = " & AbonitoPASO & " " & _
                                                         "WHERE Folio = " & FolioPASO & " AND " & _
                                                               "NoPago = " & NoPagoPASO
                      SBUFFER.Execute (Sql)
                      '----- Calculo Totales
                      CalculaTotales
                      '----- Pongo en Grid
                      RefrescaGrids
                      DPagosPendientes.SetFocus
                   End If
                   DoEvents
                End If
    End Select
    Call DPagosPendientes_SelChange(0)
End Sub
Private Sub TipoPago_LostFocus(Index As Integer)
    If Index = 3 Then
       If TipoPago(0).Enabled = True Then TipoPago(0).SetFocus
    End If
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Guardar Boleta
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Historial del Cliente
                Opciones_Click 3
           Case Is = 4  '----- Salir
                Opciones_Click 4
           Case Is = 5  '----- Plazos
                Opciones_Click 5
           Case Is = 6  '----- Abonitos
                Opciones_Click 6
           Case Is = 7  '----- Pago Futuro
                Opciones_Click 7
    End Select
End Sub
Private Sub ObtengoParametros()
    '----- Obtengo Parámetros de la Sucursal
    Sql = "SELECT * FROM SICAECatalogoSucursales WHERE SysKey = 1"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VInteres = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VAvaluo = IIf(IsNull(D0!Avaluo), 0, D0!Avaluo)
       VFestivo = IIf(IsNull(D0!TomarFestivos), "N", Trim(D0!TomarFestivos))
       VCostoReporte = IIf(IsNull(D0!CostoReporte), 0, D0!CostoReporte)
       VAlmacenaje = IIf(IsNull(D0!Almacenaje), 0, D0!Almacenaje)
       VAdministracion = IIf(IsNull(D0!Administracion), 0, D0!Administracion)
       VCustodia = IIf(IsNull(D0!Custodia), 0, D0!Custodia)
       VInteresDividido = IIf(IsNull(D0!InteresDividido), 0, D0!InteresDividido)
       VIvaInteres = IIf(IsNull(D0!IvaInteres), 0, D0!IvaInteres)
    Else
       VInteres = 0: VAvaluo = 0: VFestivo = "N": VCostoReporte = 0
       VAlmacenaje = 0: VAdministracion = 0: VCustodia = 0: VInteresDividido = 0: VIvaInteres = 0
    End If
End Sub
Private Sub RefrescaGrids()
    '----- Selecciono Grid de Pagos Pendientes
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosPendientesBUFFER ORDER BY Folio, NoPago"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Selecciono Grid de Pagos Realizados
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosRealizarBUFFER ORDER BY NoPago"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    Screen.MousePointer = 0
End Sub
Private Sub CalculaTotales()
    '----- Calculo Importe y Recargos
    Sql = "SELECT Sum(Importe) AS BImporte, Sum(Recargos) AS BRecargos, Sum(RecargosCorridos) AS BRecargosCorridos, " & _
                 "Sum(RecargosReales - Recargos) AS BBonificaciones, Sum(ReporteExtravio) AS BReporteExtravio, " & _
                 "Sum(Bonificacion) AS BBonificacionesNC, Sum(Abonito) AS BAbonito " & _
          "FROM PagosPendientesBUFFER"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Despliego Recargos
       LRecargos.Caption = IIf(IsNull(D0!BRecargos), "$0.00", Format(D0!BRecargos, "$##,###,##0.00"))
       '----- Despliego Bonificaciones
       LBonificacion.Caption = IIf(IsNull(D0!BBonificaciones), "$0.00", Format(D0!BBonificaciones, "$##,###,##0.00"))
       '----- Despliego Bonificaciones
       LReporteExtravio.Caption = IIf(IsNull(D0!BReporteExtravio), "$0.00", Format(D0!BReporteExtravio, "$##,###,##0.00"))
       '----- Despliego Importe
       LImporte.Caption = IIf(IsNull(D0!BImporte), "$0.00", Format(D0!BImporte, "$##,###,##0.00"))
       '----- Despliego Bonificacion Nota de Crédito
       LBonificacionNC.Caption = IIf(IsNull(D0!BBonificacionesNC), "$0.00", Format(D0!BBonificacionesNC, "$##,###,##0.00"))
       '----- Despliego Abonito
       LAbonitos.Caption = IIf(IsNull(D0!BAbonito), "$0.00", Format(D0!BAbonito, "$##,###,##0.00"))
    Else
       '----- Se dejan Valores en CERO
       LImporte.Caption = "$0.00"
       LRecargos.Caption = "$0.00"
       LBonificacion.Caption = "$0.00"
       LReporteExtravio.Caption = "$0.00"
       LAbonoCapital.Caption = "$0.00"
       LCapitalRestante.Caption = "$0.00"
       LBonificacionNC.Caption = "$0.00"
       LAbonitos.Caption = "$0.00"
    End If
    '----- Calculo Total a Pagar
    VTotal = Val(StripString(LImporte.Caption)) + Val(StripString(LAbonoCapital.Caption)) + Val(StripString(LRecargos.Caption)) + Val(StripString(LReporteExtravio.Caption)) - Val(StripString(LBonificacionNC.Caption)) - Val(StripString(LAbonitos.Caption))
    LTotalPagar.Caption = Format(VTotal, "$##,###,##0.00")
    '----- Calculo Cambio
    LCambio.Caption = Format(Val(StripString(LImporteRecibido.Caption)) - Val(StripString(LTotalPagar.Caption)), "$###,###,##0.00")
    LCambio.Refresh
End Sub
Private Sub Limpiar()
    '----- Limpiar Campos
    AbonitoPASO = 0
    VAceptarPagoFacil = "NO"
    NoUsuarioCAJA = 0
    LTituloAbono.Caption = ""
    LTituloAbono.Visible = False
    TCapital.Caption = "Capital a Cambiar:"
    LFolio.Caption = ""
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LPrestamo.Caption = ""
    LInteres.Caption = ""
    LComisiones.Caption = ""
    LTotal.Caption = ""
    LFechaBoleta.Caption = ""
    LReporte.Caption = ""
    LCategoria.Caption = ""
    LDiasRegalo.Caption = ""
    LDescripcion.Text = ""
    LDiasVencimiento.Caption = ""
    LProximoVencimiento.Caption = ""
    LPlazo.Caption = ""
    LImporte.Caption = "$0.00"
    LCapitalRestante.Caption = "$0.00"
    LAbonoCapital.Caption = "$0.00"
    LCambio.Caption = "$0.00"
    LRecargos.Caption = "$0.00"
    LTotalPagar.Caption = "$0.00"
    LBonificacion.Caption = "$0.00"
    LBonificacionNC.Caption = "$0.00"
    LReporteExtravio.Caption = "$0.00"
    LImporteRecibido.Caption = "$0.00"
    LAbonitos.Caption = "$0.00"
    TipoPago(4).Caption = "Abonitos"
    TipoPago(4).BackColor = &H8000000F
    TProximoVencimiento.Visible = False
    LProximoVencimiento.Visible = False
    Campo(0).Text = ""
    NoUsuarioAutorizoGLOBAL = 0
    TipoRecargoGLOBAL = 0
    MotivoPASO = "*"
    MotivoInteresPASO = "*"
    DiasGLOBAL = 0
    VReporteExtravio = 0
    SwTICKET = True
    VTipoPago = ""
    NoUsuarioComisionGLOBAL = 0
    MotivoComisionGLOBAL = "*"
    PromocionPASO = 0
    NumeroPromocionPASO = 0
    DiferenciaGLOBAL = 0
    CotizacionGLOBAL = 0
    NoUsuarioPromocionesGLOBAL = 0
    VBonificacion = 0
    VBonificacionTOTAL = 0
    '----- Obtener Último Folio de Boleta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " " & _
                                           "ORDER BY Folio DESC"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       UltimoFolio.Caption = IIf(IsNull(D2!folio), 0, D2!folio)
    Else
       UltimoFolio.Caption = 0
    End If
    Campo(0).BackColor = WHITE
    TipoPago(0).Enabled = True
    TipoPago(1).Enabled = True
    TipoPago(2).Enabled = True
    TipoPago(3).Enabled = True
    TipoPago(4).Enabled = False
    FFolio.Enabled = True
    FImportes.Enabled = False
    FBotones.Enabled = False
    FPagos.Enabled = False
End Sub
Private Sub EliminaBuffers()
    '----- Elimino Buffers de Captura
    SBUFFER.Execute ("DELETE FROM PagosPendientesBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
    RefrescaGrids
End Sub
Private Sub GraboPagos()

    '----- Determino SW para Liquidación o Refrendo
    SWLiquidacionRefrendo = False
    '----- Grabo los Pagos Realizados en Caja y cambio su estatus
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosPendientesBUFFER ORDER BY NoPago"
    Call D0.Open(Sql, SBUFFER, adOpenKeyset, adLockOptimistic)
    If Datavacio(D0, "") = False Then
       While Not D0.EOF
             '----- Afecto Estatus de cada Pago sea Refrendo o Liquidación
             Sql = "UPDATE SICAEBoletasTradicional SET Estatus = '" & D0!Estatus & "' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                           "Folio = " & D0!folio & " AND " & _
                                                                                           "Refrendo = " & D0!NoPago
             Call SCONEXION.Execute(Sql)
             
             '----- Afecto Boleta si es Liquidación
             If D0!Estatus = "LI" Then
             
                '----- Cambio Estatus de Boleta a Liquidada
                Sql = "UPDATE SICAEBoletas SET Estatus = 'LI' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                    "Folio = " & D0!folio & " AND TipoPrestamo = 'TR';"
                Call SCONEXION.Execute(Sql)
                
                '----- Termino Reporte de Boleta por Liquidación
                Sql = "UPDATE SICAEBoletasReportadas SET FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                        "MotivoTermino = 'LI', " & _
                                                        "Estatus = 'T' " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "Folio = " & D0!folio
                SCONEXION.Execute (Sql)
                '----- Valido si hay Bonificación o Abonitos
                If SWLiquidacionRefrendo = False Then
                   '----- Valido si Hay NOTA DE CREDITO por BONIFICACION por LIQUIDACION
                   If Val(Format(LBonificacionNC.Caption, "00000000000000.00")) <> 0 Then
                      FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!folio & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA BONIFICACION POR LIQUIDACION', " & Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", " & _
                            Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Valido si Hay NOTA DE CREDITO por ABONITO por LIQUIDACION
                   If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
                      FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!folio & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR LIQUIDACION', " & Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", " & _
                            Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Aplico ABONITOS
                   If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
                      AplicaABONITOS NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyymmdd"), D0!folio
                   End If
                   '----- Prendo SW Liquidación
                   SWLiquidacionRefrendo = True
                End If
             End If

             '----- Afecto Boleta si es Liquidación Virtual por Cambiate a Pagos
             If D0!Estatus = "CF" Then
                '----- Cambio Estatus de Boleta a Liquidada Virtual por Cambio a Pagos
                Sql = "UPDATE SICAEBoletas SET Estatus = 'CF' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & D0!folio & " AND " & _
                                                                   "TipoPrestamo = 'TR'"
                SCONEXION.Execute (Sql)
                '----- Termino Reporte de Boleta por Abono a Cuenta
                Sql = "UPDATE SICAEBoletasReportadas SET FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                        "MotivoTermino = 'CF', " & _
                                                        "Estatus = 'T' " & _
                                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                              "Folio = " & D0!folio
                Call SCONEXION.Execute(Sql)
             End If
             '----- Determino Importe Grabar en Caja
             Select Case D0!Estatus
                    Case Is = "RE"
                         VImporte = D0!Importe
                         VTipoMovimiento = 3
                         VTipoRecargo = 11
                    Case Is = "LI"
                         VImporte = D0!Capital + D0!Interes
                         VTipoMovimiento = 4
                         VTipoRecargo = 12
                    Case Is = "AC"
                         VImporte = D0!Capital + D0!Interes
                         VTipoMovimiento = 5
                         VTipoRecargo = 13
                    Case Is = "CF"
                         VImporte = D0!Capital + D0!Interes
                         VTipoMovimiento = 6
                         VTipoRecargo = 14
             End Select
             '----- Grabo el Movimiento de la Caja
             Set D3 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "Folio = " & D0!folio & " AND " & _
                                                            "NoPago = " & D0!NoPago
             D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic

MOVIMIENTODECAJA:
             
             Dim Prestamo As Double, Importe As Double
             Prestamo = IIf(VTipoMovimiento = 5, Val(StripString(LTotalPagar.Caption)) - D0!Interes - D0!Recargos, D0!Capital)
             Importe = IIf(VTipoMovimiento = 5, Val(StripString(LTotalPagar.Caption)) - D0!Recargos, VImporte)
             
             If Datavacio(D3, "") = True Then
                '----- Inserto el Movimiento en Caja por Primera Vez
                Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                      "VALUES(" & NoSucursalGLOBAL & ", " & D0!folio & ", " & D0!NoPago & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & IIf(VTipoMovimiento = 5, 3, VTipoMovimiento) & ", " & Prestamo & ", " & D0!Interes & ", 0, 0, 0, " & D0!Recargos & ", " & D0!RecargosCorridos & ", " & D0!DiasVencidos & ", " & _
                      Importe & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(StripString(LTotalPagar.Caption)) & ", " & Val(StripString(LImporteRecibido.Caption)) & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                SCONEXION.Execute (Sql)
             Else
                '----- Actualizo el Movimiento en Caja porque ya EXISTE
                Sql = "UPDATE SICAEMovimientosCaja SET TipoPrestamo = 'TR', " & _
                                                      "FechaMovimiento = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                      "TipoMovimiento = " & IIf(VTipoMovimiento = 5, 3, VTipoMovimiento) & ", " & _
                                                      "Prestamo = " & Prestamo & ", " & _
                                                      "InteresTotal = " & D0!Interes & ", " & _
                                                      "RecargosNormal = " & D0!Recargos & ", " & _
                                                      "RecargosCorridos = " & D0!RecargosCorridos & ", " & _
                                                      "DiasVencidos = " & D0!DiasVencidos & ", " & _
                                                      "Importe = " & Importe & ", " & _
                                                      "TotalPagado = " & Val(StripString(LTotalPagar.Caption)) & ", " & _
                                                      "TotalRecibido = " & Val(StripString(LImporteRecibido.Caption)) & ", " & _
                                                      "Caja = " & NumeroCAJA & ", " & _
                                                      "NoUsuario = " & NoUsuarioCAJA & ", " & _
                                                      "Capital = 0, InteresCapitalizado = 0, IvaIC = 0, " & _
                                                      "NoUsuarioCancelacion = 0, FechaCancelacion = ' ', MotivoCancelacion = '*', " & _
                                                      "Estatus = 'A', " & _
                                                      "HoraMovimiento = '" & DeterminaHoraServidor() & "', " & _
                                                      "FechaAlta = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                      "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                            "Folio = " & D0!folio & " AND " & _
                                                            "NoPago = " & D0!NoPago
                SCONEXION.Execute (Sql)
             End If

REFRENDO:

             '----- Genero el Próximo Refrendo en caso de haber
             If D0!Estatus = "RE" Or D0!Estatus = "AC" Then
             
                '----- Cálculo de Comisiones

                If D0!Estatus = "RE" Then
                    Call CalcularComisionesEnBaseAInteresReal(D0!Capital, D0!Interes, VPeriodo)
                    PrestamoGLOBAL = D0!Capital
                    ComisionesGLOBAL = D0!Interes
                    VencimientoGLOBAL = VPeriodo
                Else
                    Call CalcularComisionesEnBaseAInteresReal(PrestamoGLOBAL, ComisionesGLOBAL, VencimientoGLOBAL)
                End If
             
                Sql = "UPDATE SICAEBoletas SET Prestamo = " & CPrestamo & _
                ", Interes = " & ComisionesGLOBAL & _
                ", Almacenaje = " & CAlmacenaje & _
                ", Administracion = " & CAdministracion & _
                ", Custodia = " & CCustodia & _
                ", InteresDividido = " & CInteresDividido & _
                ", IvaInteres = " & CIvaInteres & _
                " WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & D0!folio & " AND " & _
                                                                   "TipoPrestamo = 'TR'"
                                                                   
                                                                   
                Call SCONEXION.Execute(Sql)

                '----- Ajusto Diferencia en Almacenaje
                'CAlmacenaje = CAlmacenaje + Val(Format((D0!Interes - (CAlmacenaje + CAdministracion + CCustodia + CInteresDividido + CIvaInteres)), "00000000000000.00"))

                '----- Obtengo Nueva Fecha de Vencimiento
                If D0!DiasVencidos = 0 Then
                   VFechaVencimiento = DameFechaVencimientoTradicional(CDate(FechaSISTEMA), DamePeriodoBoleta(NoSucursalGLOBAL, D0!folio), VFestivo)
                Else
                   VFechaVencimiento = DameFechaVencimientoTradicional(CDate(FechaSISTEMA), DamePeriodoBoleta(NoSucursalGLOBAL, D0!folio), VFestivo)
                End If
                '----- Obtengo Días Reales de Vencimiento
                VDiasCambio = CDate(VFechaVencimiento) - CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy"))
                '----- Obtengo Folio Siguiente
                FolioSiguiente = DameNumeroFolioSiguienteRefrendo(NoSucursalGLOBAL, D0!folio)
                '----- Guardo Próximo Vencimiento
                Sql = "INSERT INTO SICAEBoletasTradicional(NoSucursal, Folio, Refrendo, FechaMovimiento, FechaVencimiento, DiasReales, Capital, Interes, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, FechaAlta, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres) " & _
                      "VALUES(" & NoSucursalGLOBAL & ", " & D0!folio & ", " & FolioSiguiente & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(VFechaVencimiento, "yyyymmdd") & "', " & VDiasCambio & ", " & CPrestamo & ", " & ComisionesGLOBAL & ", 'PE', " & NoUsuarioCAJA & ", 0, '*', ' ', ' ', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                      CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ")"
                SCONEXION.Execute (Sql)
                '----- Valido si hay Bonificación o Abonitos
                If SWLiquidacionRefrendo = False Then
                   '----- Valido si Hay NOTA DE CREDITO por BONIFICACION en REFRENDO
                   If Val(Format(LBonificacionNC.Caption, "00000000000000.00")) <> 0 Then
                      FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!folio & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA BONIFICACION POR REFRENDO', " & Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", " & _
                            Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Valido si Hay NOTA DE CREDITO por ABONITO en REFRENDO
                   If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
                      FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
                      Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                            "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!folio & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR REFRENDO', " & Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", " & _
                            Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                      SCONEXION.Execute (Sql)
                   End If
                   '----- Aplico ABONITOS
                   If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
                      AplicaABONITOS NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyymmdd"), D0!folio
                   End If
                   '----- Prendo SW Refrendo
                   SWLiquidacionRefrendo = True
                End If
             End If
             '----- Guardo Recargo en caso de haber
             If D0!RecargosReales <> 0 Then
                FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
                Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                      "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!folio & ", " & VTipoRecargo & ", " & D0!Recargos & ", " & D0!RecargosReales & ", " & D0!NoUsuarioRecargo & ", '" & D0!MotivoRecargo & "', " & D0!TipoRecargo & ", 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                SCONEXION.Execute (Sql)
             End If
             '----- Grabo Reportes de Extravio en caso de haber
             If D0!ReporteExtravio <> 0 Then
                '----- Registro Pago de Extravio en Caja
                FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
                Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                      "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D0!folio & ", 15, " & D0!ReporteExtravio & ", " & D0!ReporteExtravio & ", 0, '*', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                SCONEXION.Execute (Sql)
                '----- Cambio Estatus de Boleta Reportada a Pagada
                Sql = "UPDATE SICAEBoletasReportadas SET Pagado = 'S' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                           "Folio = " & D0!folio
                SCONEXION.Execute (Sql)
             End If
             '----- Valido PLAZO para cancelar
             Set D4 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "FolioBoleta = " & D0!folio & " AND " & _
                                                          "Estatus = 'A'"
             Call D4.Open(Sql, SCONEXION, adOpenKeyset, adLockOptimistic)
             If Datavacio(D4, "") = False Then
                '----- Cancelo Plazo
                Sql = "UPDATE SICAEBoletasPlazos SET Estatus = 'C', " & _
                                                    "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                    "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                                    "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                                    "MotivoCancelacion = 'EL CLIENTE REALIZO UN PAGO' " & _
                                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "FolioBoleta = " & D0!folio & " AND " & _
                                                          "Estatus = 'A'"
                SCONEXION.Execute (Sql)
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       
       ' ------------------------------------------------------------------------------------------
       ' ------------------------------------------------------------------------------------------
       ' ------------------------------------------------------------------------------------------
       ' ------------------------------------------------------------------------------------------
       ' ------------------------------------------------------------------------------------------
       
       '----- Generación de Nuevo Préstamo por Abono a Capital
       If VTipoPago = "AC" And 1 = 0 Then
          '----- Cálculo de Comisiones
          Call CalcularComisionesEnBaseAInteresReal(PrestamoGLOBAL, ComisionesGLOBAL, VencimientoGLOBAL)

          '----- Ajusto Diferencia en Almacenaje
          CAlmacenaje = CAlmacenaje + Val(Format((ComisionesGLOBAL - (CAlmacenaje + CAdministracion + CCustodia + CInteresDividido + CIvaInteres)), "00000000000000.00"))
          '----- Calculo Días de Regalo
          VDiasRegalo = DiasCambioGLOBAL - VencimientoGLOBAL
          '----- Verifico si Préstamo es apto para Pago Fácil
          If PrestamoGLOBAL >= MinimoPagoFacilGLOBAL And VencimientoGLOBAL = 30 Then
             VAceptarPagoFacil = "SI"
          Else
             VAceptarPagoFacil = "NO"
          End If
          '----- Guardo Boleta
          FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, NoUsuarioVencimiento, " & _
                "MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
                "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, 'TR' AS Dato03, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato04, NoCliente, NoBolsa, Meses, " & VencimientoGLOBAL & " AS Dato05, Pagos, " & PrestamoGLOBAL & " AS Dato06, " & ValorComercialGLOBAL & " AS Dato07, " & ComisionGLOBAL & " AS Dato08, " & ComisionesGLOBAL & " AS Dato09, PagoFijo, UltimoPagoFijo, 'PE' AS Dato10, " & NoUsuarioCAJA & " AS Dato11, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, " & _
                "Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato12, Cambiate, " & VDiasRegalo & " AS Dato13, 'NO' AS Dato14, 0 AS Dato15, 0 AS Dato16, '*' AS Dato17, ' ' AS Dato18, 0 AS Dato19, 0 AS Dato20, 0 AS Dato21, '" & DeterminaHoraServidor() & "' AS Dato22, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, " & CAlmacenaje & " AS Dato23, " & CAdministracion & " AS Dato24, " & CCustodia & " AS Dato25, " & CInteresDividido & " AS Dato26, " & CIvaInteres & " AS Dato27, " & _
                "EstatusExtemporanea AS Dato28, FechaExtemporanea AS Dato29, HoraExtemporanea AS Dato30, LiquidacionCapitalExtemporanea AS Dato31, LiquidacionComisionExtemporanea AS Dato32, RecuperacionBonificacionExtemporanea AS Dato33, RecuperacionRecargosExtemporanea AS Dato34, RecuperacionPenalizacionExtemporanea AS Dato35, '" & VAceptarPagoFacil & "' AS Dato36 FROM SICAEBoletas " & _
                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                      "Folio = " & Val(Campo(0).Text) & " AND " & _
                      "TipoPrestamo = 'TR'"
          SCONEXION.Execute (Sql)
          '------ Inserto Cotización de Boleta
          Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
                "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
                "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text)
          SCONEXION.Execute (Sql)
          '----- Guardo Movimiento de Caja
          Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 0, 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & PrestamoGLOBAL & ", " & ComisionesGLOBAL & ", 0, 0, 0, 0, 0, 0, " & PrestamoGLOBAL & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
          '----- Guardo Próximo Vencimiento
          Sql = "INSERT INTO SICAEBoletasTradicional(NoSucursal, Folio, Refrendo, FechaMovimiento, FechaVencimiento, DiasReales, Capital, Interes, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, FechaAlta, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FVencimientoGLOBAL, "yyyymmdd") & "', " & DiasCambioGLOBAL & ", " & PrestamoGLOBAL & ", " & ComisionesGLOBAL & ", 'PE', " & NoUsuarioCAJA & ", 0, '*', ' ', ' ', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ")"
          SCONEXION.Execute (Sql)
          '----- Guardo Boleta por Imprimir
          Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR')"
          SCONEXION.Execute (Sql)
          '----- Actualizo el Número nuevo de Folio de Abono a Capital
          Sql = "UPDATE SICAEBoletas SET AbonoCapital = 'SI', " & _
                                        "FolioAbonoCapital = " & FolioSiguiente & " " & _
                                        "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Folio = " & Val(Campo(0).Text) & " AND " & _
                                              "TipoPrestamo = 'TR'"
          SCONEXION.Execute (Sql)
          '----- Guardo en Pagos Acumulados el Monto del Abono a Capital
          FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & FolioSiguiente & ", 8, " & Val(StripString(LAbonoCapital.Caption)) & ", " & Val(StripString(LAbonoCapital.Caption)) & ", 0, '*', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
          '----- Valido si Hay NOTA DE CREDITO por ABONITO por ABONO A CAPITAL
          If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
             FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
             Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                   "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR ABONO CAPITAL', " & _
                   Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", " & Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
             SCONEXION.Execute (Sql)
          End If
          '----- Aplico ABONITOS
          If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
             AplicaABONITOS NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyymmdd"), Val(Campo(0).Text)
          End If
          '----- Valido si Hay NOTA DE CREDITO por BONIFICACION por ABONO A CAPITAL
          If Val(Format(LBonificacionNC.Caption, "00000000000000.00")) <> 0 Then
             FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
             Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                   "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA BONIFICACION POR ABONO CAPITAL', " & _
                   Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", " & Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
             SCONEXION.Execute (Sql)
          End If
          '----- Obtengo Datos de la Boleta para la Impresión del Ticket de Tradicional y Aparato en caso de serlo
          Set D4 = New ADODB.Recordset
          Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "Folio = " & FolioSiguiente & " AND " & _
                                                 "TipoPrestamo = 'TR'"
          D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
          If Datavacio(D4, "") = False Then
             '----- Imprimo Tickets de Nueva Boleta
             If ConTICKET = "SI" Then
                '----- Imprimo el Ticket Tradicional
                If ConTICKET = "SI" Then
                   ImprimeTicketPagoTradicional FolioSiguiente, Format(FVencimientoGLOBAL, "dd-mmm-yyyy"), D4!Prestamo, D4!Periodo, D4!NoCategoria, DameNombreCliente(D4!NoCliente), D4!NoCliente, D4!Prestamo + D4!Interes, VAceptarPagoFacil
                End If
                '----- Imprimo el Ticket de Aparatos
                If D4!NoCategoria = 5 Then
                   ImprimeTicketAparato FolioSiguiente, DameDescripcionTipoAparato(D4!NoTipoAparato), D4!Descripcion01, D4!Descripcion02, D4!Descripcion03, PrestamoGLOBAL, ComisionesGLOBAL, PrestamoGLOBAL + ComisionesGLOBAL, "TR", 0, 0, D4!Descripcion08
                End If
             End If
          End If
          '----- Despliego el Número de Folio Asignado
          DoEvents
          Screen.MousePointer = 0
          MBBoletaAsignada.LMetodo.Caption = "PAGOS TRADICIONAL"
          MBBoletaAsignada.LFolio.Caption = FolioSiguiente
          MBBoletaAsignada.LPrestamo.Caption = "NO SE ENTREGA EFECTIVO"
          MBBoletaAsignada.Show 1
          DoEvents
       End If
       '----- Generación de Nuevo Préstamo de Pagos
       If VTipoPago = "CF" Then
          GraboCambiatePagos
       End If
    End If

End Sub
Private Sub GraboCambiatePagos()
    '----- Determino Período
    Select Case TipoPagoGLOBAL
           Case Is = 1
                VNPeriodo = 7
                PeriodoPASO = 4
           Case Is = 2
                VNPeriodo = 15
                PeriodoPASO = 2
           Case Is = 3
                VNPeriodo = 30
                PeriodoPASO = 1
    End Select
    '----- Calculo Valores
    VRate = (ComisionGLOBAL / 100) / PeriodoPASO
    VTotal = (PagoFijoGLOBAL * (PagosGLOBAL - 1)) + UltimoPagoFijoGLOBAL
    VInteresTotal = VTotal - PrestamoGLOBAL
    '----- Obtengo Datos de la Boleta para la Generación del Nuevo Préstamo
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                           "TipoPrestamo = 'TR'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '***********************************************************
       '*      Calculo de Comisiones    P A R A    P A G O S      *
       '***********************************************************
       CPrestamo = Val(Format(PrestamoGLOBAL, "00000000000000.00"))
       CInteresTotal = Val(Format((VInteresTotal / CPrestamo) * 100, "0000000000000.00"))
       CPTotal = VAlmacenaje + VAdministracion + VCustodia + VInteresDividido + VIvaInteres
       CAlmacenaje = 0: CAdministracion = 0: CCustodia = 0: CInteresDividido = 0: CIvaInteres = 0
       CPAlmacenaje = 0: CPAdministracion = 0: CPCustodia = 0: CPInteresDividido = 0: CPIvaInteres = 0
       CRAlmacenaje = 0: CRAdministracion = 0: CRCustodia = 0: CRInteresDividido = 0: CRIvaInteres = 0
       '----- Calculo parte Proporcionales de Intereses de la Configuración
       CPAlmacenaje = Val(Format((VAlmacenaje / CPTotal) * 100, "0000000000000.00"))
       CPAdministracion = Val(Format((VAdministracion / CPTotal) * 100, "0000000000000.00"))
       CPCustodia = Val(Format((VCustodia / CPTotal) * 100, "0000000000000.00"))
       CPInteresDividido = Val(Format((VInteresDividido / CPTotal) * 100, "0000000000000.00"))
       CPIvaInteres = Val(Format((VIvaInteres / CPTotal) * 100, "0000000000000.00"))
       '----- Calculo Porcentajes para Aplicar al TOTAL de Intereses
       CRAlmacenaje = Val(Format(CInteresTotal * (CPAlmacenaje / 100), "0000000000000.00"))
       CRAdministracion = Val(Format(CInteresTotal * (CPAdministracion / 100), "0000000000000.00"))
       CRCustodia = Val(Format(CInteresTotal * (CPCustodia / 100), "0000000000000.00"))
       CRInteresDividido = Val(Format(CInteresTotal * (CPInteresDividido / 100), "0000000000000.00"))
       CRIvaInteres = Val(Format(CInteresTotal * (CPIvaInteres / 100), "0000000000000.00"))
       '----- Divido Intereses TOTALES REALES
       CAlmacenaje = Val(Format(CPrestamo * (CRAlmacenaje / 100), "0000000000000.00"))
       CAdministracion = Val(Format(CPrestamo * (CRAdministracion / 100), "0000000000000.00"))
       CCustodia = Val(Format(CPrestamo * (CRCustodia / 100), "0000000000000.00"))
       CInteresDividido = Val(Format(CPrestamo * (CRInteresDividido / 100), "0000000000000.00"))
       CIvaInteres = Val(Format(CPrestamo * (CRIvaInteres / 100), "0000000000000.00"))
       '----- Ajusto Diferencia en Almacenaje
       CAlmacenaje = CAlmacenaje + Val(Format((VInteresTotal - (CAlmacenaje + CAdministracion + CCustodia + CInteresDividido + CIvaInteres)), "00000000000000.00"))
       '----- Realizo Nuevo Préstamo
       FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, NoUsuarioVencimiento, " & _
             "MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D1!NoCliente & ", " & D1!NoBolsa & ", " & MesesGLOBAL & ", " & TipoPagoGLOBAL & ", " & PagosGLOBAL & ", " & PrestamoGLOBAL & ", " & ValorComercialGLOBAL & ", " & ComisionGLOBAL & ", " & VInteresTotal & ", " & PagoFijoGLOBAL & ", " & UltimoPagoFijoGLOBAL & ", 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioComisionGLOBAL & ", '" & MotivoComisionGLOBAL & "', '" & IIf(NoUsuarioComisionGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & DameHistorialClientePAGOS(Val(LNoCliente.Caption)) & "', '" & DameHistorialClienteTRADICIONAL(Val(LNoCliente.Caption)) & "', " & _
             CotizacionGLOBAL & ", " & D1!TipoCotizacion & ", " & D1!ClasificacionCliente & ", 0, " & D1!NoCategoria & ", " & D1!Valor01 & ", " & D1!Valor02 & ", " & D1!Valor03 & ", " & D1!Valor04 & ", " & D1!Valor05 & ", " & D1!Valor06 & ", " & D1!Valor07 & ", " & D1!Valor08 & ", " & D1!Valor09 & ", " & D1!Valor10 & ", " & D1!Valor11 & ", " & D1!Valor12 & ", " & D1!Valor13 & ", '" & D1!Descripcion01 & "', '" & D1!Descripcion02 & "', '" & D1!Descripcion03 & "', '" & D1!Descripcion04 & "', '" & _
             D1!Descripcion05 & "', '" & D1!Descripcion06 & "', '" & D1!Descripcion07 & "', '" & D1!Descripcion08 & "', " & D1!NoTipoAparato & ", 'NO', " & D1!Caja & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', 'NO', 0, 'NO', 0, 0, '*', ' ', 0, 0, 0, '" & DeterminaHoraServidor() & "', " & D1!NoUsuarioSolicitud & ", " & D1!Costo01 & ", " & D1!Costo02 & ", " & D1!Costo03 & ", " & D1!Costo04 & ", " & D1!Costo05 & ", " & D1!Costo06 & ", " & D1!Costo07 & ", " & D1!Costo08 & ", " & D1!Costo09 & ", " & D1!Costo10 & ", " & D1!Costo11 & ", " & D1!Costo12 & ", " & D1!Costo13 & ", " & _
             CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, 'NO')"
       SCONEXION.Execute (Sql)
       '------ Inserto Cotización de Boleta
       Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
             "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Folio = " & Val(Campo(0).Text)
       SCONEXION.Execute (Sql)
       '----- Guardo Movimiento de Caja
       Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 0, 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & PrestamoGLOBAL & ", " & VInteresTotal & ", 0, 0, 0, 0, 0, 0, " & PrestamoGLOBAL & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
       '----- Actualizo Nuevo Folio de Pagos
       Sql = "UPDATE SICAEBoletas SET FolioCambiate = " & FolioSiguiente & " " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                   "TipoPrestamo = 'TR'"
       SCONEXION.Execute (Sql)
       '----- Genero Nuevos Pagos en base al Nuevo Plan de Pago
       VVencimientos = GeneraTablaAmortizacion(PagosGLOBAL, FechaSISTEMA, 0, VNPeriodo, VFestivo, IvaGLOBAL, NoSucursalGLOBAL, FolioSiguiente, PagoFijoGLOBAL, UltimoPagoFijoGLOBAL, PrestamoGLOBAL, VRate, "R", CPAlmacenaje, CPAdministracion, CPCustodia, CPInteresDividido, CPIvaInteres)
       '----- Guardo Promoción de Boleta
       If PromocionPASO <> 0 Then
          Sql = "INSERT INTO SICAEBoletasPromociones(NoSucursal, Folio, NoUsuario, NoUsuarioPromocion, FechaPromocion, HoraPromocion) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & NoUsuarioCAJA & ", " & NoUsuarioPromocionesGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Guardo Boleta por Imprimir
       Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'PF')"
       SCONEXION.Execute (Sql)
       '----- Valido si Hay NOTA DE CREDITO por ABONITO por CAMBIATE A PAGOS
       If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
          FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA ABONITO-TRADICIONAL POR CAMBIO PAGOS', " & _
                Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", " & Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Aplico ABONITOS
       If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
          AplicaABONITOS NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyymmdd"), Val(Campo(0).Text)
       End If
       '----- Valido si Hay NOTA DE CREDITO por BONIFICACION por CAMBIO PAGOS
       If Val(Format(LBonificacionNC.Caption, "00000000000000.00")) <> 0 Then
          FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 'TR', " & NoUsuarioGLOBAL & ", 'GENERACION AUTOMATICA BONIFICACION POR CAMBIO PAGOS', " & _
                Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", " & Val(Format(LBonificacionNC.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Imprimo Ticket de Vencimiento de Nuevo Folio
       If ConTICKET = "SI" Then
          ImprimeTicketNuevo FolioSiguiente, D1!NoCategoria
       End If
       '----- Obtengo Datos de la Boleta para la Impresión del Ticket de Aparato en caso de serlo
       Set D4 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                              "Folio = " & FolioSiguiente & " AND " & _
                                              "TipoPrestamo = 'TR'"
       D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D4, "") = False Then
          '----- Imprimo el Ticket de Aparatos
          If ConTICKET = "SI" Then
             If D4!NoCategoria = 5 Then
                ImprimeTicketAparato FolioSiguiente, DameDescripcionTipoAparato(D4!NoTipoAparato), D4!Descripcion01, D4!Descripcion02, D4!Descripcion03, PrestamoGLOBAL, ComisionesGLOBAL, PrestamoGLOBAL + ComisionesGLOBAL, "PF", 0, 0, D4!Descripcion08
             End If
          End If
       End If
       '----- Despliego el Número de Folio Asignado
       Screen.MousePointer = 0
       MBBoletaAsignada.LMetodo.Caption = "PRESTAMO EN PAGOS"
       MBBoletaAsignada.LFolio.Caption = FolioSiguiente
       If DiferenciaGLOBAL > 0 Then
          MBBoletaAsignada.LImporte.Caption = "Diferencia a Entregar"
          MBBoletaAsignada.LPrestamo.Caption = Format(DiferenciaGLOBAL, "$###,##0.00")
       Else
          MBBoletaAsignada.LPrestamo.Caption = "NO SE ENTREGA EFECTIVO"
       End If
       MBBoletaAsignada.Show 1
       '------ Salida de Diferencia
       If DiferenciaGLOBAL > 0 Then
          CantidadImportePASO = DiferenciaGLOBAL
          CambioPASO = 0
          MensajePASO = "SI"
          NoCajaPASO = NumeroCAJA
          ProvienePASO = "DIFERENCIA CAMBIO PAGOS"
          TipoPASO = "SALIDA"
          SignoPASO = "-"
          FolioMovimientoPASO = FolioSiguiente
          PagoPASO = 0
          MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
          MBCapturaDenominacion.LImporte.Caption = Format(DiferenciaGLOBAL, "$###,###,##0.00")
          MBCapturaDenominacion.Show 1
          DoEvents
       End If
    End If
End Sub
Private Sub ImprimeTicketPago()
    '----- Impresión de Tickets
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    If SwTICKET = True Then
       '----- Verifico cuantos Tickets se van a Imprimir
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM PagosPendientesBUFFER ORDER BY Folio, NoPago"
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          While Not D0.EOF
                '----- Obtengo Valores de la Boleta
                Set D1 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                       "Folio = " & D0!folio & " AND " & _
                                                       "TipoPrestamo = 'TR'"
                D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                '----- Solo se Imprime el REFRENDO
                If D0!Estatus = "RE" Or D0!Estatus = "AC" Then
                   '----- Obtengo Cliente
                   VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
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
                   Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
                   Printer.Print " " + AjustaCentro("BOLETA " & D0!folio, 16)
                   Printer.FontSize = 14
                   If D0!Estatus = "RE" Or 1 = 1 Then
                      Printer.Print " " + AjustaCentro("REFRENDO " & D0!NoPago, 20)
                   End If
                   If D0!Estatus = "RE" Or 1 = 1 Then
                      Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
                      Printer.Print " " + AjustaCentro("FECHA VENCIMIENTO", 20)
                      Printer.Print " " + AjustaCentro(Format(DameFechaVencimientoMetodoTradicional(NoSucursalGLOBAL, D0!folio), "dd-mmm-yyyy"), 20)
                   End If
                   Printer.FontSize = 5: Printer.FontBold = False: Printer.Print " ": Printer.FontSize = 10
                   Printer.Print " C L I E N T E: " & D1!NoCliente
                   Printer.Print " " + AjustaIzq(Mid(VClienteIdentificacion, 1, 60), 30)
                   Printer.Print " "
                   Printer.Print " NO. BOLSA: " & D1!NoBolsa
                   Printer.Print " "
                   '----- Imprimo Datos del Refrendo o Liquidación
                   Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(D1!Prestamo + D1!Interes, "$###,##0.00"), 11)
                   Printer.Print " "
                   '----- Imprimo PAGO FÁCIL EXPRESS si lo es
                   If D1!AceptarPagoFacil = "SI" Then
                      Dim PFEInteres01 As Double
                      Dim PFEInteres02 As Double
                      Dim PFEInteres03 As Double
                      PFEInteres01 = D1!Prestamo * (1.1)
                      PFEInteres02 = D1!Prestamo * (1.15)
                      PFEInteres03 = D1!Prestamo * (1.2)
                      Printer.Print ""
                      Printer.Print AjustaCentro("=== PAGO FACIL EXPRESS ===", 30)
                      Printer.Print ""
                      Printer.Print AjustaCentro(" 1: " + Format(CDate(FechaSISTEMA) + 15, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres01, "$###,##0.00"), 11), 30)
                      Printer.Print AjustaCentro(" 2: " + Format(CDate(FechaSISTEMA) + 21, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres02, "$###,##0.00"), 11), 30)
                      Printer.Print AjustaCentro(" 3: " + Format(CDate(FechaSISTEMA) + 30, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres03, "$###,##0.00"), 11), 30)
                      Printer.Print ""
                   End If
                   Printer.FontUnderline = True
                   Printer.FontSize = 14
                   Printer.Print " " + AjustaCentro(Format(D1!Periodo, "00") + " DIAS", 20)
                   Printer.FontUnderline = False
                   If D0!Estatus = "RE" Or 1 = 1 Then
                      Printer.FontSize = 14
                      Printer.FontBold = True
                      Printer.Print " "
                      Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
                      Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
                      Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
                      Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
                   End If
                   Printer.FontSize = 10
                   Printer.FontBold = False
                   Printer.Print " "
                   Printer.Print " "
                   Printer.Print " "
                   Printer.Print " " + AjustaCentro("____________________________", 30)
                   Printer.Print " " + AjustaCentro("F I R M A", 30)
                   Printer.Print " " + AjustaCentro(Mid(VClienteIdentificacion, 1, 60), 30)
                   '----- Impresión del Final del Ticket
                   Printer.Print " "
                   Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
                   Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
                   Printer.EndDoc
                End If
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
    End If
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketFinal()
    '----- Impresión del Ticket Final
    If Val(StripString(LImporteRecibido.Caption)) <> 0 Then
       Printer.FontName = "Courier New"
       Printer.FontSize = 10
       Printer.Print " TOTAL PAGADO:    " + AjustaDer(LTotalPagar.Caption, 11)
       Printer.Print " IMPORTE RECIBIDO:" + AjustaDer(LImporteRecibido.Caption, 11)
       Printer.Print " CAMBIO:          " + AjustaDer(LCambio.Caption, 11)
       Printer.EndDoc
    End If
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketBonificacion()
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
    Printer.Print " " + AjustaCentro("COMPROBANTE DE", 20)
    Printer.Print " " + AjustaCentro("BONIFICACION", 20)
    Printer.Print " " + AjustaCentro("DE RECARGOS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " Boleta   Ref Bonificación   "
    Printer.Print " -------- --- ---------------"
    '----- Verifico cuantos Tickets se van a Imprimir
    Set D0 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosPendientesBUFFER ORDER BY Folio, NoPago"
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       VBonificacionTOTAL = 0
       While Not D0.EOF
             '----- Obtengo Valores de la Boleta
             Set D1 = New ADODB.Recordset
             Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                    "Folio = " & D0!folio & " AND " & _
                                                    "TipoPrestamo = 'TR'"
             D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
             VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
             '----- Verifico si hay Bonificación a Imprimir
             If D0!RecargosReales <> 0 Then
                '----- Imprimo Bonificación
                Printer.Print " " + AjustaIzq(Mid(VClienteIdentificacion, 1, 60), 30)
                Printer.Print " " + AjustaIzq(D0!folio, 8) + " " + AjustaIzq(D0!NoPago, 3) + " " + AjustaDer(Format(D0!RecargosReales - D0!Recargos, "$###,###,##0.00"), 15)
                '----- Sumo Bonificaciones Reales
                VBonificacionTOTAL = VBonificacionTOTAL + (D0!RecargosReales - D0!Recargos)
             End If
             '----- Siguiente Registro
             D0.MoveNext
       Wend
       Printer.Print "              ---------------"
       Printer.Print "              " + AjustaDer(Format(VBonificacionTOTAL, "$###,###,##0.00"), 15)
    End If
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(DameUsuario(NoUsuarioCAJA), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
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
Private Sub ImprimeTicketNuevo(F As Long, C As Integer)
    '----- Imprime Ticket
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("BOLETA " & F, 16)
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(Trim(LCliente.Caption), 30)
    Printer.Print " "
    Printer.Print " Pago   F. Vence     Importe  "
    Printer.Print " ----- ----------- -----------"
    '----- Imprimo Pago
    Printer.Print VVencimientos
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
    Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
    Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
    Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
    Printer.FontSize = 10
    Printer.FontBold = False
    If C = 5 Then
       Printer.Print " "
       Printer.Print " **************************** "
       Printer.Print "      Declaro  que  estoy  de "
       Printer.Print " acuerdo  que  el aparato que "
       Printer.Print " dejo  en  empeño  es usado y "
       Printer.Print " que NO es responsabilidad de "
       Printer.Print " PRESTAMO  EXPRESS  si   este "
       Printer.Print " tiene   un   daño   por  mal "
       Printer.Print " funcionamiento o desgaste.   "
       Printer.Print " **************************** "
    End If
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(Trim(LCliente.Caption), 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketAparato(F As Long, T1 As String, T2 As String, T3 As String, T4 As String, P As Double, C As Double, T As Double, TP As String, PF As Double, UP As Double, Cara As String)
    '----- Imprime Ticket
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 27
    Printer.Print " " + AjustaCentro("= BOLETA =", 10)
    Printer.Print " " + AjustaCentro(Trim(Str(F)), 10)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 17
    Printer.Print " " + AjustaIzq(T1, 16)
    Printer.Print " " + AjustaIzq(T2, 16)
    Printer.Print " " + AjustaIzq(T3, 16)
    Printer.Print " " + AjustaIzq(T4, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(Trim(LCliente.Caption), 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " " + Mid(Cara, 1, 30)
    If Val(Len(Mid(Cara, 31, 30))) <> 0 Then
       Printer.Print " " + Mid(Cara, 31, 30)
    End If
    If Val(Len(Mid(Cara, 61, 30))) <> 0 Then
       Printer.Print " " + Mid(Cara, 61, 30)
    End If
    If Val(Len(Mid(Cara, 91, 30))) <> 0 Then
       Printer.Print " " + Mid(Cara, 91, 30)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(T, "$#,###,##0.00"), 13)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketBonificacionNotasCredito(F As Long, R As Integer, Importe As Double, NCli As Double, Cli As String)
    '----- Defino Variables
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    Dim PBonificacion As Double
    Dim VAjusteBON As Double
    Dim VInteresAlmacenaje As Double
    Dim VInteresAdministracion As Double
    Dim VInteresCustodia As Double
    Dim VInteresInteresDividido As Double
    Dim VInteresIvaInteres As Double
    Dim BoletaAlmacenaje As Double
    Dim BoletaAdministracion As Double
    Dim BoletaCustodia As Double
    Dim BoletaInteresDividido As Double
    Dim BoletaIvaInteres As Double
    '----- Obtengo COMISIONES Desglosadas
    BoletaAlmacenaje = DameComisionDesglosadaBoleta(NoSucursalGLOBAL, F, "ALM")
    BoletaAdministracion = DameComisionDesglosadaBoleta(NoSucursalGLOBAL, F, "ADM")
    BoletaCustodia = DameComisionDesglosadaBoleta(NoSucursalGLOBAL, F, "CUS")
    BoletaInteresDividido = DameComisionDesglosadaBoleta(NoSucursalGLOBAL, F, "INT")
    BoletaIvaInteres = DameComisionDesglosadaBoleta(NoSucursalGLOBAL, F, "IVA")
    '----- Recalculo de la Bonificación
    PBonificacion = Val(Format((Importe / (BoletaAdministracion + BoletaCustodia + BoletaInteresDividido + BoletaIvaInteres)), "000000000000000.00"))
    VInteresAdministracion = Val(Format(BoletaAdministracion * PBonificacion, "000000000000000.00"))
    VInteresCustodia = Val(Format(BoletaCustodia * PBonificacion, "000000000000000.00"))
    VInteresInteresDividido = Val(Format(BoletaInteresDividido * PBonificacion, "000000000000000.00"))
    VInteresIvaInteres = Val(Format(BoletaIvaInteres * PBonificacion, "000000000000000.00"))
    '----- Ajusto CENTAVOS
    VAjusteBON = Val(Format(Val(Format(VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres, "000000000000000.00")) - _
                 Val(Format(Importe, "000000000000000.00")), "00000000000000.00"))
    VInteresInteresDividido = VInteresInteresDividido - VAjusteBON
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
    Printer.Print " " + AjustaCentro("COMPROBANTE DE", 20)
    Printer.Print " " + AjustaCentro("BONIFICACION", 20)
    Printer.Print " " + AjustaCentro("POR PAGAR ANTICIPADO", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " & NCli
    Printer.Print " " + AjustaIzq(Cli, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Boleta   Ref Bonificación   "
    Printer.Print " -------- --- ---------------"
    Printer.Print " " + AjustaIzq(Str(F), 8) + " " + AjustaIzq(Str(R), 3) + " " + AjustaDer(Format(VInteresAdministracion + VInteresCustodia + VInteresInteresDividido, "$###,###,##0.00"), 15)
    Printer.Print "          IVA " + AjustaDer(Format(VInteresIvaInteres, "$###,###,##0.00"), 15)
    Printer.Print " -------- --- ---------------"
    Printer.Print "              " + AjustaDer(Format(VInteresAdministracion + VInteresCustodia + VInteresInteresDividido + VInteresIvaInteres, "$###,###,##0.00"), 15)
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(DameUsuario(NoUsuarioCAJA), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(Cli, 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketBonificacionAbonitos(F As Long, R As Integer, Importe As Double, NCli As Double, Cli As String)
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
    Printer.Print " " + AjustaCentro("COMPROBANTE DE", 20)
    Printer.Print " " + AjustaCentro("BONIFICACION", 20)
    Printer.Print " " + AjustaCentro("POR ABONITOS", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " & NCli
    Printer.Print " " + AjustaIzq(Cli, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Boleta   Ref Bonificación   "
    Printer.Print " -------- --- ---------------"
    Printer.Print " " + AjustaIzq(Str(F), 8) + " " + AjustaIzq(Str(R), 3) + " " + AjustaDer(Format(Importe, "$###,###,##0.00"), 15)
    '----- Imprimo Final del Ticket
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(DameUsuario(NoUsuarioCAJA), 30)
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro(Cli, 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketPagoTradicional(F As Long, FV As String, P As Double, PV As Integer, Cat As Integer, Cli As String, NCli As Long, Tot As Double, APF As String)
    Dim PFEInteres01 As Double
    Dim PFEInteres02 As Double
    Dim PFEInteres03 As Double
    '----- Calculo Valores
    PFEInteres01 = P * (1.1)
    PFEInteres02 = P * (1.15)
    PFEInteres03 = P * (1.2)
    '----- Imprime Ticket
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
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 27
    Printer.Print " " + AjustaCentro("BOLETA", 10)
    Printer.Print " " + AjustaCentro(Trim(Str(F)), 10)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 17
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " & NCli
    Printer.Print " " + AjustaIzq(Cli, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " FECHA VENCIMIENTO: " & FV
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(Format(Tot, "$##,###,##0.00"), 13)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    If APF = "SI" Then
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
       Printer.Print AjustaCentro("=== PAGO FACIL EXPRESS ===", 30)
       Printer.Print ""
       Printer.Print AjustaCentro(" 1: " + Format(CDate(FechaSISTEMA) + 15, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres01, "$###,##0.00"), 11), 30)
       Printer.Print AjustaCentro(" 2: " + Format(CDate(FechaSISTEMA) + 21, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres02, "$###,##0.00"), 11), 30)
       Printer.Print AjustaCentro(" 3: " + Format(CDate(FechaSISTEMA) + 30, "dd-mmm-yyyy") + " " + AjustaDer(Format(PFEInteres03, "$###,##0.00"), 11), 30)
    End If
    If Cat = 5 Then
       Printer.Print " "
       Printer.Print " **************************** "
       Printer.Print "      Declaro  que  estoy  de "
       Printer.Print " acuerdo  que  el aparato que "
       Printer.Print " dejo  en  empeño  es usado y "
       Printer.Print " que NO es responsabilidad de "
       Printer.Print " PRESTAMO  EXPRESS  si   este "
       Printer.Print " tiene   un   daño   por  mal "
       Printer.Print " funcionamiento o desgaste.   "
       Printer.Print " **************************** "
    End If
    Printer.Print ""
    Printer.Print ""
    Printer.Print ""
    Printer.Print "_____________________________"
    Printer.Print AjustaCentro("F I R M A", 30)
    Printer.Print " "
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
    Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
    Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
    Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.Print ""
    Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub

Sub CalcularComisionesEnBaseAInteresReal(ByVal Prestamo As Double, ByVal Interes As Double, ByVal Vencimiento As Integer)
    CAlmacenaje = 0: CAdministracion = 0: CCustodia = 0: CInteresDividido = 0: CIvaInteres = 0
    CPlazo = DameFactorPlazo(Vencimiento)
    If CPlazo <> 0 Then
        CPrestamo = Val(Format(Prestamo, "00000000000000.00"))
        CInteresTotal = Val(Format((Interes / CPrestamo) * 100, "0000000000000.00"))
        CPTotal = VAlmacenaje + VAdministracion + VCustodia + VInteresDividido + VIvaInteres
        CAlmacenaje = 0: CAdministracion = 0: CCustodia = 0: CInteresDividido = 0: CIvaInteres = 0
        CPAlmacenaje = 0: CPAdministracion = 0: CPCustodia = 0: CPInteresDividido = 0: CPIvaInteres = 0
        CRAlmacenaje = 0: CRAdministracion = 0: CRCustodia = 0: CRInteresDividido = 0: CRIvaInteres = 0
        '----- Calculo parte Proporcionales de Intereses de la Configuración
        CPAlmacenaje = Val(Format((VAlmacenaje / CPTotal) * 100, "0000000000000.00"))
        CPAdministracion = Val(Format((VAdministracion / CPTotal) * 100, "0000000000000.00"))
        CPCustodia = Val(Format((VCustodia / CPTotal) * 100, "0000000000000.00"))
        CPInteresDividido = Val(Format((VInteresDividido / CPTotal) * 100, "0000000000000.00"))
        CPIvaInteres = Val(Format((VIvaInteres / CPTotal) * 100, "0000000000000.00"))
        '----- Calculo Porcentajes para Aplicar al TOTAL de Intereses
        CRAlmacenaje = Val(Format(CInteresTotal * (CPAlmacenaje / 100), "0000000000000.00"))
        CRAdministracion = Val(Format(CInteresTotal * (CPAdministracion / 100), "0000000000000.00"))
        CRCustodia = Val(Format(CInteresTotal * (CPCustodia / 100), "0000000000000.00"))
        CRInteresDividido = Val(Format(CInteresTotal * (CPInteresDividido / 100), "0000000000000.00"))
        CRIvaInteres = Val(Format(CInteresTotal * (CPIvaInteres / 100), "0000000000000.00"))
        '----- Divido Intereses TOTALES REALES
        CAlmacenaje = Val(Format(CPrestamo * (CRAlmacenaje / 100), "0000000000000.00"))
        CAdministracion = Val(Format(CPrestamo * (CRAdministracion / 100), "0000000000000.00"))
        CCustodia = Val(Format(CPrestamo * (CRCustodia / 100), "0000000000000.00"))
        CInteresDividido = Val(Format(CPrestamo * (CRInteresDividido / 100), "0000000000000.00"))
        CIvaInteres = Val(Format(CPrestamo * (CRIvaInteres / 100), "0000000000000.00"))
    End If
End Sub
