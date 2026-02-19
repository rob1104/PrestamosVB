VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{CDE57A40-8B86-11D0-B3C6-00A0C90AEA82}#1.0#0"; "MSDATGRD.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Begin VB.Form MBCapturaMovimientosPagos 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "    SICAE - BOLETAS - Captura de Movimientos de Pagos"
   ClientHeight    =   9900
   ClientLeft      =   2580
   ClientTop       =   1170
   ClientWidth     =   12780
   Icon            =   "SisCasaEmpeño0204.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9900
   ScaleWidth      =   12780
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FCredencial 
      Height          =   735
      Left            =   7680
      TabIndex        =   73
      Top             =   900
      Width           =   735
      Begin VB.CommandButton DespliegaCredencial 
         Height          =   315
         Left            =   180
         Picture         =   "SisCasaEmpeño0204.frx":030A
         Style           =   1  'Graphical
         TabIndex        =   74
         TabStop         =   0   'False
         ToolTipText     =   "Ver Credencial de Elector"
         Top             =   240
         Width           =   375
      End
   End
   Begin VB.Frame FImportes 
      Height          =   5355
      Left            =   8460
      TabIndex        =   29
      Top             =   900
      Width           =   4275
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
         Left            =   2100
         TabIndex        =   78
         Top             =   3540
         Width           =   1995
      End
      Begin VB.Image Image1 
         Height          =   705
         Left            =   420
         Picture         =   "SisCasaEmpeño0204.frx":0614
         Top             =   180
         Width           =   3375
      End
      Begin VB.Image Logos7 
         Height          =   600
         Left            =   1260
         Picture         =   "SisCasaEmpeño0204.frx":0D83
         Top             =   7140
         Width           =   2700
      End
      Begin VB.Image Logos6 
         Height          =   600
         Left            =   180
         Picture         =   "SisCasaEmpeño0204.frx":12AB
         Top             =   7980
         Width           =   2700
      End
      Begin VB.Image Logos5 
         Height          =   600
         Left            =   180
         Picture         =   "SisCasaEmpeño0204.frx":196C
         Top             =   7440
         Width           =   2700
      End
      Begin VB.Image Logos4 
         Height          =   600
         Left            =   180
         Picture         =   "SisCasaEmpeño0204.frx":1FD5
         Top             =   6840
         Width           =   2700
      End
      Begin VB.Image Logos3 
         Height          =   600
         Left            =   180
         Picture         =   "SisCasaEmpeño0204.frx":26A9
         Top             =   6240
         Width           =   2700
      End
      Begin VB.Image Logos2 
         Height          =   600
         Left            =   180
         Picture         =   "SisCasaEmpeño0204.frx":2C8E
         Top             =   5640
         Width           =   2700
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
         Left            =   2100
         TabIndex        =   55
         Top             =   3120
         Width           =   1995
      End
      Begin VB.Label LComision 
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
         Left            =   2100
         TabIndex        =   53
         Top             =   2700
         Width           =   1995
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
         Left            =   2100
         TabIndex        =   48
         Top             =   4380
         Width           =   1995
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
         Left            =   2100
         TabIndex        =   42
         Top             =   3960
         Width           =   1995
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
         Left            =   2100
         TabIndex        =   41
         Top             =   2280
         Width           =   1995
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
         Height          =   405
         Left            =   2100
         TabIndex        =   39
         Top             =   1020
         Width           =   1995
      End
      Begin VB.Label TComision 
         Caption         =   "Comisiones:"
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
         TabIndex        =   37
         Top             =   2760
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
         Left            =   2100
         TabIndex        =   35
         Top             =   4800
         Width           =   1995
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
         TabIndex        =   34
         Top             =   2340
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
         Height          =   405
         Left            =   2100
         TabIndex        =   31
         Top             =   1440
         Width           =   1995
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
         Left            =   2100
         TabIndex        =   30
         Top             =   1860
         Width           =   1995
      End
      Begin VB.Label TCapital 
         Caption         =   "Capital Restante:"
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
         Top             =   1500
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
         TabIndex        =   32
         Top             =   1920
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
         TabIndex        =   38
         Top             =   4920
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
         TabIndex        =   36
         Top             =   4500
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
         TabIndex        =   40
         Top             =   1080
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
         TabIndex        =   54
         Top             =   4020
         Width           =   2355
      End
      Begin VB.Label TReporteExtravio 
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
         TabIndex        =   56
         Top             =   3180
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
         TabIndex        =   79
         Top             =   3600
         Width           =   2355
      End
   End
   Begin VB.Frame FPagos 
      Height          =   3615
      Left            =   60
      TabIndex        =   43
      Top             =   6240
      Width           =   12675
      Begin MSDataGridLib.DataGrid DPagosPendientes 
         Bindings        =   "SisCasaEmpeño0204.frx":3372
         Height          =   2415
         Left            =   120
         TabIndex        =   8
         Top             =   660
         Width           =   5595
         _ExtentX        =   9869
         _ExtentY        =   4260
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "NoPago"
            Caption         =   "No. Pago"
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
               Format          =   "#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "DiasVencidos"
            Caption         =   "Días Vencidos"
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
            DataField       =   "Recargos"
            Caption         =   "Recargos"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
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
               ColumnWidth     =   750.047
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1154.835
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1110.047
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1140.095
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   870.236
            EndProperty
         EndProperty
      End
      Begin VB.CommandButton Aceptar 
         Caption         =   "F1 Aceptar Pago"
         Height          =   1095
         Left            =   11520
         Picture         =   "SisCasaEmpeño0204.frx":3386
         Style           =   1  'Graphical
         TabIndex        =   10
         TabStop         =   0   'False
         ToolTipText     =   "Aceptar el Pago"
         Top             =   180
         Width           =   975
      End
      Begin MSDataGridLib.DataGrid DPagosRealizar 
         Bindings        =   "SisCasaEmpeño0204.frx":3C50
         Height          =   2415
         Left            =   5820
         TabIndex        =   9
         Top             =   660
         Width           =   5595
         _ExtentX        =   9869
         _ExtentY        =   4260
         _Version        =   393216
         AllowUpdate     =   0   'False
         AllowArrows     =   -1  'True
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
         ColumnCount     =   5
         BeginProperty Column00 
            DataField       =   "NoPago"
            Caption         =   "No. Pago"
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
               Format          =   "#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
            EndProperty
         EndProperty
         BeginProperty Column03 
            DataField       =   "DiasVencidos"
            Caption         =   "Días Vencidos"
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
            DataField       =   "Recargos"
            Caption         =   "Recargos"
            BeginProperty DataFormat {6D835690-900B-11D0-9484-00A0C91110ED} 
               Type            =   1
               Format          =   "#,##0.00"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   2058
               SubFormatType   =   1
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
               ColumnWidth     =   750.047
            EndProperty
            BeginProperty Column01 
               Alignment       =   2
               Locked          =   -1  'True
               ColumnWidth     =   1140.095
            EndProperty
            BeginProperty Column02 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1110.047
            EndProperty
            BeginProperty Column03 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   1140.095
            EndProperty
            BeginProperty Column04 
               Alignment       =   1
               Locked          =   -1  'True
               ColumnWidth     =   870.236
            EndProperty
         EndProperty
      End
      Begin VB.Label Letrero 
         Alignment       =   2  'Center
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
         Height          =   315
         Left            =   5820
         TabIndex        =   77
         Top             =   3180
         Width           =   6735
      End
      Begin VB.Label Label5 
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
         Left            =   5760
         TabIndex        =   72
         Top             =   240
         Width           =   5655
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
         TabIndex        =   71
         Top             =   2340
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
         TabIndex        =   70
         Top             =   2760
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
         Height          =   315
         Index           =   0
         Left            =   120
         TabIndex        =   63
         Top             =   3180
         Width           =   5595
      End
      Begin VB.Label Label3 
         Alignment       =   2  'Center
         BackColor       =   &H00FFFFFF&
         BorderStyle     =   1  'Fixed Single
         Caption         =   "MOVIMIENTOS PENDIENTES"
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
         TabIndex        =   44
         Top             =   240
         Width           =   5595
      End
   End
   Begin MSAdodcLib.Adodc Data2 
      Height          =   330
      Left            =   2760
      Top             =   10080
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
      Top             =   10020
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
   Begin VB.Frame FFolio 
      Height          =   735
      Left            =   60
      TabIndex        =   12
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
         Left            =   720
         TabIndex        =   0
         Top             =   240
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
         Left            =   3840
         TabIndex        =   16
         Top             =   240
         Width           =   3615
      End
      Begin VB.Label Label2 
         Caption         =   "Fecha del Movimiento:"
         Height          =   195
         Left            =   2100
         TabIndex        =   14
         Top             =   300
         Width           =   2055
      End
      Begin VB.Label Label1 
         Caption         =   "Folio:"
         Height          =   195
         Left            =   240
         TabIndex        =   13
         Top             =   300
         Width           =   735
      End
   End
   Begin VB.Frame FBoleta 
      Height          =   4635
      Left            =   60
      TabIndex        =   11
      Top             =   1620
      Width           =   8355
      Begin VB.CommandButton Abonitos 
         Caption         =   "Aplicar Abonitos"
         Height          =   1095
         Left            =   6960
         Picture         =   "SisCasaEmpeño0204.frx":3C64
         Style           =   1  'Graphical
         TabIndex        =   7
         ToolTipText     =   "Aplicar Abonitos"
         Top             =   3360
         Width           =   1095
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Cambio a Tradicional"
         Height          =   1095
         Index           =   5
         Left            =   5820
         Picture         =   "SisCasaEmpeño0204.frx":3F6E
         Style           =   1  'Graphical
         TabIndex        =   6
         ToolTipText     =   "Cambiate a Plan Tradicional"
         Top             =   3360
         Width           =   1095
      End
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
         Height          =   855
         Left            =   1260
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   59
         TabStop         =   0   'False
         Top             =   2400
         Width           =   5295
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Cambio Plan Pago"
         Height          =   1095
         Index           =   4
         Left            =   4680
         Picture         =   "SisCasaEmpeño0204.frx":4278
         Style           =   1  'Graphical
         TabIndex        =   5
         ToolTipText     =   "Cambio del Plan de Pago"
         Top             =   3360
         Width           =   1095
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Pagos a Realizar"
         Height          =   1095
         Index           =   0
         Left            =   120
         Picture         =   "SisCasaEmpeño0204.frx":4582
         Style           =   1  'Graphical
         TabIndex        =   1
         ToolTipText     =   "Pagos a Realizar"
         Top             =   3360
         Width           =   1095
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "ReEstructura Préstamo"
         Height          =   1095
         Index           =   3
         Left            =   3540
         Picture         =   "SisCasaEmpeño0204.frx":488C
         Style           =   1  'Graphical
         TabIndex        =   4
         ToolTipText     =   "ReEstructura de Préstamo"
         Top             =   3360
         Width           =   1095
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Abono Capital"
         Height          =   1095
         Index           =   2
         Left            =   2400
         Picture         =   "SisCasaEmpeño0204.frx":4B96
         Style           =   1  'Graphical
         TabIndex        =   3
         ToolTipText     =   "Abono a Capital"
         Top             =   3360
         Width           =   1095
      End
      Begin VB.CommandButton TipoPago 
         Caption         =   "Liquidación Total"
         Height          =   1095
         Index           =   1
         Left            =   1260
         Picture         =   "SisCasaEmpeño0204.frx":4EA0
         Style           =   1  'Graphical
         TabIndex        =   2
         ToolTipText     =   "Liquidación Total"
         Top             =   3360
         Width           =   1095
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
         Height          =   675
         Left            =   6600
         TabIndex        =   75
         Top             =   2640
         Width           =   1635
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
         TabIndex        =   68
         Top             =   1680
         Width           =   1635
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
         TabIndex        =   66
         Top             =   1320
         Width           =   1635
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
         TabIndex        =   64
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
         TabIndex        =   61
         Top             =   960
         Width           =   555
      End
      Begin VB.Label Label9 
         Caption         =   "Descripción:"
         Height          =   195
         Index           =   7
         Left            =   120
         TabIndex        =   60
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
         Left            =   3900
         TabIndex        =   58
         Top             =   1680
         Width           =   4335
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
         Left            =   3900
         TabIndex        =   51
         Top             =   2040
         Width           =   4335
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
         Left            =   3900
         TabIndex        =   49
         Top             =   1320
         Width           =   1635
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
         TabIndex        =   46
         Top             =   960
         Width           =   1635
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
         TabIndex        =   45
         Top             =   240
         Width           =   975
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
         Left            =   6840
         TabIndex        =   28
         Top             =   960
         Width           =   495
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
         Left            =   6840
         TabIndex        =   27
         Top             =   1320
         Width           =   1395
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
         Left            =   3900
         TabIndex        =   26
         Top             =   960
         Width           =   1635
      End
      Begin VB.Label Label9 
         Caption         =   "Tipo de Pago:"
         Height          =   195
         Index           =   3
         Left            =   5640
         TabIndex        =   25
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Plazo:"
         Height          =   195
         Index           =   1
         Left            =   3000
         TabIndex        =   24
         Top             =   1020
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Número Pagos:"
         Height          =   195
         Index           =   2
         Left            =   5640
         TabIndex        =   23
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
         Left            =   1260
         TabIndex        =   21
         Top             =   2040
         Width           =   1635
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
         TabIndex        =   19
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
         TabIndex        =   17
         Top             =   240
         Width           =   5955
      End
      Begin VB.Label Label9 
         Caption         =   "Cliente:"
         Height          =   195
         Index           =   0
         Left            =   120
         TabIndex        =   18
         Top             =   300
         Width           =   1575
      End
      Begin VB.Label Label11 
         Caption         =   "Identificación:"
         Height          =   195
         Left            =   120
         TabIndex        =   20
         Top             =   660
         Width           =   1575
      End
      Begin VB.Label Label13 
         Caption         =   "No. Bolsa:"
         Height          =   195
         Left            =   120
         TabIndex        =   22
         Top             =   2100
         Width           =   1575
      End
      Begin VB.Label Label9 
         Caption         =   "Préstamo:"
         Height          =   195
         Index           =   4
         Left            =   120
         TabIndex        =   47
         Top             =   1020
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Fecha:"
         Height          =   195
         Index           =   5
         Left            =   3000
         TabIndex        =   50
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Estatus:"
         Height          =   195
         Index           =   6
         Left            =   3000
         TabIndex        =   52
         Top             =   2100
         Width           =   1335
      End
      Begin VB.Label Label9 
         Caption         =   "Categoría:"
         Height          =   195
         Index           =   10
         Left            =   3000
         TabIndex        =   57
         Top             =   1740
         Width           =   1935
      End
      Begin VB.Label Label8 
         Caption         =   "%"
         Height          =   195
         Left            =   7440
         TabIndex        =   62
         Top             =   1020
         Width           =   375
      End
      Begin VB.Label Label17 
         Caption         =   "D.R."
         Height          =   195
         Left            =   7320
         TabIndex        =   65
         Top             =   660
         Width           =   615
      End
      Begin VB.Label Label9 
         Caption         =   "Comisión:"
         Height          =   195
         Index           =   8
         Left            =   120
         TabIndex        =   67
         Top             =   1380
         Width           =   1875
      End
      Begin VB.Label Label9 
         Caption         =   "Total a Pagar:"
         Height          =   195
         Index           =   9
         Left            =   120
         TabIndex        =   69
         Top             =   1740
         Width           =   1875
      End
      Begin VB.Label Label16 
         Caption         =   "Código Plazo:"
         Height          =   255
         Left            =   6660
         TabIndex        =   76
         Top             =   2400
         Width           =   1395
      End
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   870
      Left            =   0
      TabIndex        =   15
      Top             =   0
      Width           =   12780
      _ExtentX        =   22543
      _ExtentY        =   1535
      ButtonWidth     =   2540
      ButtonHeight    =   1376
      AllowCustomize  =   0   'False
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   8
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F6 Confirmar"
            Object.ToolTipText     =   "Guardar Pago"
            ImageIndex      =   14
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F7 Limpiar Datos"
            Object.ToolTipText     =   "Limpiar Datos"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F8 Historial Cliente"
            Object.ToolTipText     =   "Consulta del Historial del Cliente"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "F9 Salir"
            Object.ToolTipText     =   "Salir"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl P] Plazos"
            Object.ToolTipText     =   "Plazos de Boletas"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl V] Previo"
            Object.ToolTipText     =   "Despliega el Previo de Pagos de la Boleta"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl A] Abonitos"
            Object.ToolTipText     =   "Captura de Abonitos"
            ImageIndex      =   20
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "[Ctrl F] P Futuro"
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
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":51AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":5A84
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":5D9E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":60B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":63D2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":66EC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":6A06
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":6D20
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":703A
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":7914
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":7C2E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":8508
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":8822
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":90FC
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":954E
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":9868
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":A142
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":A45C
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":A776
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "SisCasaEmpeño0204.frx":AA90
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
         Caption         =   "Previo de Pagos"
         Index           =   6
         Shortcut        =   ^V
      End
      Begin VB.Menu Opciones 
         Caption         =   "Abonitos"
         Index           =   7
         Shortcut        =   ^A
      End
      Begin VB.Menu Opciones 
         Caption         =   "Pago Futuro"
         Index           =   8
         Shortcut        =   ^F
      End
   End
End
Attribute VB_Name = "MBCapturaMovimientosPagos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'********************************************************************************************
'
'   FORMA       : MBCapturaMovimientosPagos
'   ARCHIVO     : SisCasaEmpeño0204.frm
'   FUNCION     : OPCIONES: BOLETAS: CAPTURA DE MOVIMIENTOS DE PAGOS
'   FECHA INICIO: 01-ENE-2011
'   FECHA U.MOD.: 23-ENE-2014
'   AUTOR       : ING. JOSE GUILLERMO GARCIA AYALA
'
'********************************************************************************************
Option Explicit
Dim VDiasVencidos As Integer
Dim VRecargos As Double
Dim VRecargosTOTAL As Double
Dim VRecargosCorridos As Double
Dim VRecargosCorridosTOTAL As Double
Dim VPago As Integer
Dim VTotal As Double
Dim VPrestamo As Double
Dim VInteresTotal As Double
Dim VSumaImporte As Double
Dim VCapital As Double
Dim VAbono As Integer
Dim VPagosAbono As String
Dim VEstatusBoleta As String
Dim VTipoPago As String
Dim VPeriodo As Integer
Dim VNPeriodo As Integer
Dim VInteres As Double
Dim VPInteres As Double
Dim VIntereses As Double
Dim VAvaluo As Double
Dim VFestivo As String
Dim VCostoReporte As Double
Dim VMeses As Integer
Dim VPagos As Double
Dim VPagosTradicional As Integer
Dim VUltimoPago As Double
Dim FolioSiguiente As Long
Dim FolioPago As Long
Dim FolioCambio As Long
Dim FolioCV As Long
Dim FolioCambiate As Long
Dim VVencimientos As String
Dim VInteresProporcional As Double
Dim SwTICKET As Boolean
Dim DCapital As Double
Dim VFechaVencimientoANTERIOR As String
Dim SwPASO As Boolean
Dim Primero As Integer
Dim VProximoVencimiento As String
Dim SwRECARGO As Boolean
Dim VFechaBoleta As String
Dim VDiasTranscurridos As Integer
Dim VBoletaReportadaPAG As String
Dim VBoletaReportada As String
Dim VComisionesTOTAL As Double
Dim VReporteExtravioTOTAL As Double
Dim VCategoria As Integer
Dim VInteresORIGINAL As Double
Dim VPInteresORIGINAL As Double
Dim VPeriodoORIGINAL As Integer
Dim VPagosORIGINAL As Integer
Dim VPagoFijoORIGINAL As Double
Dim VUltimoPagoFijoORIGINAL As Double
Dim VCapitalAgregado As Double
Dim VPagoCompleto As String
Dim VLetrero As String
Dim VFechaPV As String
Dim VDiasRegalo As Integer
Dim VClienteIdentificacion As String
Dim VCapitalTradicional As Double
Dim VDiasCambio As Integer
Dim VTotalPrestaPresta As Double
Dim VPagosVencidos As String
Dim SwInicio As Integer
Dim VTotalRecargo As Double
Dim VInteresRecargo As Double
Dim NoUsuarioCAJA As Integer
Dim VRate As Double
Dim VREPeriodo As Integer
Dim VComisionOriginal As Double
Dim NoUsuarioComision As Integer
Dim NoUsuarioReporte As Integer
Dim NoUsuarioRecargos As Integer
Dim NoUsuarioCambioPlan As Integer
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
Dim VAbonitos As Double
Dim VDescripcionAbonito As String
Dim FolioNota As Long
Dim VBInteres As Double
Dim VBIVA As Double
Dim VAceptarPagoFacil As String
Private Sub Abonitos_Click()
    '*********************************************
    '*                                           *
    '*      A P L I C A R    A b o n i t o s     *
    '*                                           *
    '*********************************************
    If Val(Format(LTotalPagar.Caption, "00000000000000.00")) Then
       AbonitoPASO = 0
       FolioPASO = Val(Campo(0).Text)
       PrestamoPASO = Val(Format(LTotalPagar.Caption, "00000000000000.00"))
       EstatusPASO = "PF"
       MBCapturaAbonitos.Mnu_Opciones_Captura.Enabled = False
       MBCapturaAbonitos.Toolbar1.Buttons(1).Enabled = False
       MBCapturaAbonitos.LCliente.Caption = Trim(LCliente.Caption)
       MBCapturaAbonitos.Show 1
       LAbonitos.Caption = Format(AbonitoPASO, "$###,##0.00")
       Abonitos.BackColor = &H8000000F
       Abonitos.Enabled = False
       '----- Calculo Total a Pagar
       If VTipoPago = "CT" Then
          VTotal = Val(StripString(LImporte.Caption)) + _
                   Val(StripString(LAbonoCapital.Caption)) + _
                   Val(StripString(LRecargos.Caption)) + _
                   Val(StripString(LComision.Caption)) + _
                   Val(StripString(LReporteExtravio.Caption)) - _
                   Val(StripString(LAbonitos.Caption))
       Else
          VTotal = Val(StripString(LImporte.Caption)) + _
                   Val(StripString(LCapitalRestante.Caption)) + _
                   Val(StripString(LAbonoCapital.Caption)) + _
                   Val(StripString(LRecargos.Caption)) + _
                   Val(StripString(LComision.Caption)) + _
                   Val(StripString(LReporteExtravio.Caption)) - _
                   Val(StripString(LAbonitos.Caption))
       End If
       LTotalPagar.Caption = Format(VTotal, "$##,###,##0.00")
       LCambio.Caption = Format(Val(StripString(LImporteRecibido.Caption)) - _
                                Val(StripString(LTotalPagar.Caption)), "$###,###,##0.00")
       DoEvents
    Else
       Mensaje "NO Hay Importe a Pagar, Abonitos NO Aplican"
    End If
End Sub
Private Sub Aceptar_Click()
    '----- Valido Total a Pagar
    If Val(Format(LTotalPagar.Caption, "0000000000000.00")) = 0 And VTipoPago <> "RP" And VTipoPago <> "CT" Then
       Mensaje "El Pago NO aplica porque no hay TOTAL A PAGAR"
       Aceptar.SetFocus
       Exit Sub
    End If
    '----- Valido ABONITO
    If Val(Format(LAbonitos.Caption, "0000000000000.00")) > Val(Format(LImporte.Caption, "0000000000000.00")) Then
       Mensaje "El Pago NO aplica porque el ABONITO Aplicado es MAYOR al TOTAL A PAGAR"
       Aceptar.SetFocus
       Exit Sub
    End If
    '----- Aceptar el Pago
    CantidadPASO = 0
    MBAceptarPago.LTotal.Caption = LTotalPagar.Caption
    MBAceptarPago.Show 1
    DoEvents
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
                                                     "TipoPrestamo = 'PF'"
              D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
              If Datavacio(D1, "") = False Then
                 '----- Valido Estatus de la Boleta
                 VEstatusBoleta = IIf(IsNull(D1!Estatus), "", Trim(D1!Estatus))
                 VClienteIdentificacion = DameNombreClienteIdentificacion(D1!NoCliente)
                 Select Case VEstatusBoleta
                        Case Is = "FI"
                             Mensaje "La Boleta está Liquidada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "FR"
                             Mensaje "La Boleta fue Reestructurada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "FA"
                             Mensaje "La Boleta fue Liquidada Totalmente": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "FC"
                             Mensaje "La Boleta fue cambiada al Sistema Tradicional": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "EN"
                             Mensaje "La Boleta está Adjudicada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CA"
                             Mensaje "La Boleta está Cancelada": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CN"
                             Mensaje "La Boleta está Cancelada por Asignación de Nuevo Folio": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CI"
                             Mensaje "La Boleta está Cancelada por Incremento de Folio": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                        Case Is = "CV"
                             Mensaje "La Boleta está Cancelada Virtualmente": Campo(0).Text = "": Campo(0).SetFocus
                             Exit Sub
                 End Select
                 '----- Despliego valores de la Boleta
                 LNoCliente.Caption = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
                 LCliente.Caption = Mid(VClienteIdentificacion, 1, 60)
                 LIdentificacion.Caption = Mid(VClienteIdentificacion, 61, 60)
                 LBolsa.Caption = IIf(IsNull(D1!NoBolsa), 0, D1!NoBolsa)
                 LMeses.Caption = IIf(IsNull(D1!Meses), "", D1!Meses & " MESES")
                 LPeriodo.Caption = IIf(IsNull(D1!Periodo), "", DamePeriodo(D1!Periodo))
                 LPagos.Caption = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                 LFechaBoleta.Caption = IIf(IsNull(D1!FechaBoleta), "", Format(Mid(D1!FechaBoleta, 7, 2) + "/" + Mid(D1!FechaBoleta, 5, 2) + "/" + Mid(D1!FechaBoleta, 1, 4), "dd-mmm-yyyy"))
                 LPrestamo.Caption = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
                 LComisiones.Caption = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
                 LTotal.Caption = Format(Val(StripString(LPrestamo.Caption)) + Val(StripString(LComisiones.Caption)), "$##,###,##0.00")
                 LCategoria.Caption = DameNombreCategoria(D1!NoCategoria)
                 LInteres.Caption = IIf(IsNull(D1!PInteres), 0, D1!PInteres)
                 LDescripcion.Text = DameDescripcionBoleta(NoSucursalGLOBAL, D1!Folio)
                 LPlazo.Caption = DameCodigoPlazo(NoSucursalGLOBAL, Val(Campo(0).Text))
                 VPrestamo = IIf(IsNull(D1!Prestamo), 0, D1!Prestamo)
                 VInteresTotal = IIf(IsNull(D1!Interes), 0, D1!Interes)
                 VFechaBoleta = IIf(IsNull(D1!FechaBoleta), "", D1!FechaBoleta)
                 VPInteres = IIf(IsNull(D1!PInteres), 0, D1!PInteres)
                 VCategoria = IIf(IsNull(D1!NoCategoria), 0, D1!NoCategoria)
                 VPInteresORIGINAL = IIf(IsNull(D1!PInteres), 0, D1!PInteres)
                 VInteresORIGINAL = IIf(IsNull(D1!Interes), 0, D1!Interes)
                 VPeriodoORIGINAL = IIf(IsNull(D1!Periodo), 0, D1!Periodo)
                 VPagosORIGINAL = IIf(IsNull(D1!Pagos), 0, D1!Pagos)
                 VPagoFijoORIGINAL = IIf(IsNull(D1!PagoFijo), 0, D1!PagoFijo)
                 VUltimoPagoFijoORIGINAL = IIf(IsNull(D1!UltimoPagoFijo), 0, D1!UltimoPagoFijo)
                 VDiasRegalo = IIf(IsNull(D1!DiasRegalo), 0, IIf(D1!DiasRegalo < 0, 0, D1!DiasRegalo))
                 LDiasRegalo.Caption = IIf(IsNull(D1!DiasRegalo), 0, IIf(D1!DiasRegalo < 0, 0, D1!DiasRegalo))
                 '----- Determino Período
                 Select Case LPeriodo.Caption
                        Case Is = "SEMANAL"
                             VPeriodo = 7
                        Case Is = "QUINCENAL"
                             VPeriodo = 15
                        Case Is = "MENSUAL"
                             VPeriodo = 30
                 End Select
                 '----- Obtengo si la Boleta está Reportada o no
                 VBoletaReportada = ExisteReporte(NoSucursalGLOBAL, Val(Campo(0).Text))
                 VBoletaReportadaPAG = ExisteReportePagado(NoSucursalGLOBAL, Val(Campo(0).Text))
                 If VBoletaReportada = "S" Then LReporte.Caption = "BOLETA REPORTADA" Else LReporte.Caption = "BOLETA NO REPORTADA"
                 '----- Habilito Botones
                 FFolio.Enabled = False
                 TipoPago(0).SetFocus
                 Exit Sub
              Else
                 MensajeError "El Número de la Boleta del Sistema de Pagos NO Existe": Campo(0).Text = "": Campo(0).SetFocus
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
    If Vacio(LCliente.Caption) = "N" Then
       ClientePASO = Trim(LCliente.Caption)
       MBMuestraCredencialCliente.LNombre.Caption = Trim(LCliente.Caption)
       MBMuestraCredencialCliente.Show 1
    End If
    If Campo(0).Enabled = True Then Campo(0).SetFocus
End Sub
Private Sub DPagosPendientes_DblClick()
    '----- Paso Pagos Pendientes a Pagos por Realizar
    If Datavacio(Data1.Recordset, "") = False Then
       '----- Verifico si el Pago es el Correcto
       If Data1.Recordset!NoPago <> NumeroPagoSiguiente("PagosPendientesBUFFER", "Min") Then
          Mensaje "Los Pagos deben de ser en el Orden de Fecha de Vencimiento, movimiento NO Procede"
          DPagosPendientes.SetFocus
          Exit Sub
       End If
       '----- Quito los Cambios de Recargos
       If SwRECARGO = True Then SwRECARGO = False
       '----- Inserto Pagos en Buffer
       Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
             "VALUES(" & Data1.Recordset!NoPago & ", '" & Data1.Recordset!FechaVencimiento & "', '" & Format(Mid(Data1.Recordset!FechaVencimiento, 7, 2) + "/" + Mid(Data1.Recordset!FechaVencimiento, 5, 2) + "/" + Mid(Data1.Recordset!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & Data1.Recordset!Importe & ", " & Data1.Recordset!DiasVencidos & ", " & Data1.Recordset!Recargos & ", " & Data1.Recordset!RecargosCorridos & ", " & _
             Data1.Recordset!SaldoInicial & ", " & Data1.Recordset!Interes & ", " & Data1.Recordset!Iva & ", " & Data1.Recordset!Capital & ", " & Data1.Recordset!SaldoFinal & ", '" & Data1.Recordset!Abono & "', " & Data1.Recordset!NoPagoAbono & ", '" & Data1.Recordset!PagosAbono & "', " & Data1.Recordset!CapitalAbono & ", '" & Data1.Recordset!Estatus & "')"
       SBUFFER.Execute (Sql)
       '----- Borro Pago Pendiente
       VPago = Data1.Recordset!NoPago
       Sql = "DELETE FROM PagosPendientesBUFFER WHERE NoPago = " & VPago
       SBUFFER.Execute (Sql)
       '----- Refresco Grids
       RefrescaGrids
       '----- Valido si la Boleta está Reportada y es la Liquidación
       If Datavacio(Data1.Recordset, "") = True Then
          If VBoletaReportada = "S" And VTipoPago = "PN" Then
             MBMensajeBoletaReportada.Show 1
             DoEvents
             Limpiar
             Campo(0).SetFocus
             Exit Sub
          End If
       End If
       '----- Calculo Totales
       CalculaTotales
    End If
End Sub
Private Sub DPagosPendientes_GotFocus()
    DPagosPendientes.BackColor = YELLOW
End Sub
Private Sub DPagosPendientes_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_RIGHT Then
       KeyCode = 0
       DPagosPendientes_DblClick
    End If
    If KeyCode = KEY_F1 Then
       KeyCode = 0
       Aceptar_Click
    End If
    If KeyCode = KEY_UP And Datavacio(Data1.Recordset, "") = True Then
       KeyCode = 0
    End If
    If KeyCode = KEY_DOWN And Datavacio(Data1.Recordset, "") = True Then
       KeyCode = 0
    End If
End Sub
Private Sub DPagosPendientes_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       DPagosRealizar.SetFocus
    End If
End Sub
Private Sub DPagosPendientes_LostFocus()
    DPagosPendientes.BackColor = WHITE
End Sub
Private Sub DPagosRealizar_DblClick()
    '----- Paso Pagos por Realizar a Pagos Pendientes
    If VTipoPago = "LA" Then
       Mensaje "Una Liquidación Total debe pagarse en su Totalidad"
       DPagosRealizar.SetFocus
       Exit Sub
    End If
    If Datavacio(Data2.Recordset, "") = False Then
       '----- Valido Pago Forzado en Abono a Cuenta
       If VTipoPago = "AC" Then
          If Val(Format(FechaSISTEMA, "yyyymmdd")) = Val(Data2.Recordset!FechaVencimiento) Then
             Mensaje "Este Pago se debe realizar porque vence el día de hoy"
             DPagosRealizar.SetFocus
             Exit Sub
          End If
       End If
       '----- Verifico si el Pago es el Correcto
       If Data2.Recordset!NoPago <> NumeroPagoSiguiente("PagosRealizarBUFFER", "Max") Then
          Mensaje "Para Eliminar un Pago se debe de seleccionar el Número de Pago Mayor, movimiento NO Procede"
          DPagosRealizar.SetFocus
          Exit Sub
       End If
       '----- Inserto Pagos en Buffer
       Sql = "INSERT INTO PagosPendientesBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
             "VALUES(" & Data2.Recordset!NoPago & ", '" & Data2.Recordset!FechaVencimiento & "', '" & Format(Mid(Data2.Recordset!FechaVencimiento, 7, 2) + "/" + Mid(Data2.Recordset!FechaVencimiento, 5, 2) + "/" + Mid(Data2.Recordset!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & Data2.Recordset!Importe & ", " & Data2.Recordset!DiasVencidos & ", " & Data2.Recordset!Recargos & ", " & Data2.Recordset!RecargosCorridos & ", " & _
             Data2.Recordset!SaldoInicial & ", " & Data2.Recordset!Interes & ", " & Data2.Recordset!Iva & ", " & Data2.Recordset!Capital & ", " & Data2.Recordset!SaldoFinal & ", '" & Data2.Recordset!Abono & "', " & Data2.Recordset!NoPagoAbono & ", '" & Data2.Recordset!PagosAbono & "', " & Data2.Recordset!CapitalAbono & ", '" & Data2.Recordset!Estatus & "')"
       SBUFFER.Execute (Sql)
       '----- Borro Pago Pendiente
       VPago = Data2.Recordset!NoPago
       Sql = "DELETE FROM PagosRealizarBUFFER WHERE NoPago = " & VPago
       SBUFFER.Execute (Sql)
       '----- Refresco Grids
       RefrescaGrids
       '----- Calculo Totales
       CalculaTotales
    End If
End Sub
Private Sub DPagosRealizar_GotFocus()
    DPagosRealizar.BackColor = YELLOW
End Sub
Private Sub DPagosRealizar_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = KEY_LEFT Then
       KeyCode = 0
       DPagosRealizar_DblClick
    End If
    If KeyCode = KEY_F1 Then
       KeyCode = 0
       Aceptar_Click
    End If
    If KeyCode = KEY_UP And Datavacio(Data2.Recordset, "") = True Then
       KeyCode = 0
    End If
    If KeyCode = KEY_DOWN And Datavacio(Data2.Recordset, "") = True Then
       KeyCode = 0
    End If
End Sub
Private Sub DPagosRealizar_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
       KeyAscii = 0
       DPagosPendientes.SetFocus
    End If
End Sub
Private Sub DPagosRealizar_LostFocus()
    DPagosRealizar.BackColor = WHITE
End Sub
Private Sub Form_Load()
    SwInicio = 0
    '----- Determino Fecha de Pago
    LFechaPago.Caption = Format(FechaSISTEMA, "dddd, mmmm dd yyyy")
    '----- Defino Longitudes de Campos de Captura
    Campo(0).MaxLength = 8
    '----- Deshabilito Botones
    FFolio.Enabled = True
    '----- Obtengo Parámetros del Sistema
    ObtengoParametros
    '----- Inicializo Valores
    Limpiar
    '----- Despliego la Impresora Predeterminada
    BarraEstatus(0).Caption = "  Impresora de Ticket: " & ImpresoraTicketGLOBAL
End Sub
Private Sub LComision_DblClick()
    If Val(StripString(LComision.Caption)) <> 0 And VTipoPago <> "CT" And VTipoPago <> "LA" And VTipoPago <> "CP" Then
       '----- Pido Autorización para la Bonificación de Comisiones
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Bonificación Comisiones"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para Bonificar las Comisiones de la Boleta"
          Exit Sub
       End If
       NoUsuarioComision = NoUsuarioAutorizoGLOBAL
       '----- Determino Bonificación de Comisiones
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaComisiones.Show 1
       DoEvents
       '----- Despliego Nueva Comisión
       LComision.ForeColor = MAGENTA
       TComision.ForeColor = MAGENTA
       LComision.Caption = Format(CantidadPASO, "$###,##0.00")
       LComision.Refresh
       MotivoComisionGLOBAL = MotivoPASO
       CalculaTotales
       Aceptar.SetFocus
    End If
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
       MBMuestraComentarioPlazo.LComentario.Caption = DameComentarioPlazo(NoSucursalGLOBAL, Val(Campo(0).Text))
       MBMuestraComentarioPlazo.Show 1
       DoEvents
    End If
End Sub
Private Sub LRecargos_DblClick()
    If Val(StripString(LRecargos.Caption)) <> 0 And (VTipoPago = "PN" Or VTipoPago = "LA" Or VTipoPago = "CT") Then
       '----- Pido Autorización para la Bonificación de Recargos
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Bonificación Recargos"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para Bonificar los Recargos de la Boleta"
          Exit Sub
       End If
       NoUsuarioRecargos = NoUsuarioAutorizoGLOBAL
       '----- Determino Bonificación de Recargos
       SwRECARGO = False: CantidadPASO = 0: TipoRecargoGLOBAL = 0: MotivoPASO = "*"
       RecargoNormalGLOBAL = Val(StripString(LRecargos.Caption))
       RecargoCorridoGLOBAL = VRecargosCorridosTOTAL
       MBCapturaRecargos.Show 1
       DoEvents
       If TipoRecargoGLOBAL <> 0 Then
          '----- Recargo con Interes Corrido
          LRecargos.Caption = Format(CantidadPASO, "$###,##0.00")
          LRecargos.ForeColor = MAGENTA
          TRecargos.ForeColor = MAGENTA
          LRecargos.Refresh
          SwRECARGO = True
          CalculaTotales
       End If
       Aceptar.SetFocus
    End If
End Sub
Private Sub LReporteExtravio_DblClick()
    If Val(StripString(LReporteExtravio.Caption)) <> 0 Then
       '----- Pido Autorización para la Bonificación de Reportes de Extravío
       SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
       SWAutorizado = False
       NoUsuarioAutorizoGLOBAL = 0
       MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Bonificación Reportes"
       MBCapturaUsuario.Show 1
       DoEvents
       If SWAutorizado = False Then
          Mensaje "Usted NO tiene permiso para Bonificar el Reporte por Extravío de la Boleta"
          Exit Sub
       End If
       NoUsuarioReporte = NoUsuarioAutorizoGLOBAL
       '----- Determino Bonificación de Comisiones
       CantidadPASO = 0: MotivoPASO = "*"
       MBCapturaComisiones.Titulo.Caption = "Cambio de   R E P O R T E   P O R   E X T R A V I O"
       MBCapturaComisiones.Show 1
       DoEvents
       '----- Despliego Nuevo Reporte por Extravío
       LReporteExtravio.ForeColor = MAGENTA
       TReporteExtravio.ForeColor = MAGENTA
       LReporteExtravio.Caption = Format(CantidadPASO, "$###,##0.00")
       LReporteExtravio.Refresh
       VReporteExtravioTOTAL = CantidadPASO
       MotivoReporteGLOBAL = MotivoPASO
       CalculaTotales
       Aceptar.SetFocus
    End If
End Sub
Private Sub Opciones_Click(Index As Integer)
    Select Case Index
           Case Is = 1
                '----- Valido si hay capturada Boleta
                If Len(Trim(Campo(0).Text)) = 0 Or Len(Trim(LCliente.Caption)) = 0 Then
                   Mensaje "No Existe ninguna Boleta Capturada"
                   Campo(0).Text = ""
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que haya Importe a Pagar
                If Val(StripString(LImporteRecibido.Caption)) = 0 And VTipoPago <> "RP" And VTipoPago <> "CP" And VTipoPago <> "CT" Then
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
                   '----- Grabo Cambio de Plan de Pago
                   If VTipoPago = "CP" Then
                      '----- Realizo Cambio de Plan de Pago
                      GraboCambioPlanPago
                      '----- Limpio Datos y me salgo de Confirmar
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                   '----- Grabo los Pagos Efectuados
                   GraboPagos
                   '----- Imprimo el Ticket del Pago
                   If ConTICKET = "SI" Then
                      ImprimeTicketPago Val(Campo(0).Text)
                   End If
                   '----- Imprimo el Ticket de Bonificación de Comisiones en Liquidación Total PAGOS
                   If ConTICKET = "SI" Then
                      If VTipoPago = "LA" Then
                         If VBInteres <> 0 Then
                            ImprimeBonificacionLiquidacionTotal Val(Campo(0).Text), LNoCliente.Caption, LCliente.Caption, VBInteres, VBIVA
                         End If
                      End If
                   End If
                   Screen.MousePointer = 0
                   '----- Valido la Reestructuración del Préstamo
                   If VTipoPago = "RP" Then
                      '----- Nuevo Préstamo de la Reestructuración del Capital
                      ReestructuracionPrestamo NoSucursalGLOBAL, Val(Campo(0).Text)
                   Else
                      '----- Captura Denominación de BILLETE / MONEDA IMPORTE RECIBIDO
                      If Val(Format(LImporteRecibido.Caption, "00000000000000.00")) > 0 Then
                         CantidadImportePASO = Val(Format(LImporteRecibido.Caption, "00000000000000.00"))
                         CambioPASO = 0
                         If Val(Format(LCambio.Caption, "00000000000000.00")) <> 0 Then MensajePASO = "NO" Else MensajePASO = "SI"
                         NoCajaPASO = NumeroCAJA
                         ProvienePASO = "MOVIMIENTOS PAGOS NORMAL"
                         TipoPASO = "ENTRADA"
                         SignoPASO = "+"
                         FolioMovimientoPASO = Val(Campo(0).Text)
                         PagoPASO = 0
                         MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                         MBCapturaDenominacion.LImporte.Caption = LImporteRecibido.Caption
                         MBCapturaDenominacion.Show 1
                         DoEvents
                         If Val(Format(LCambio.Caption, "00000000000000.00")) <> 0 Then
                            '----- Captura Denominación de BILLETE / MONEDA CAMBIO
                            CantidadImportePASO = Val(Format(LCambio.Caption, "00000000000000.00"))
                            CambioPASO = 0
                            MensajePASO = "SI"
                            NoCajaPASO = NumeroCAJA
                            ProvienePASO = "CAMBIO"
                            TipoPASO = "SALIDA"
                            SignoPASO = "-"
                            FolioMovimientoPASO = Val(Campo(0).Text)
                            PagoPASO = 0
                            MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
                            MBCapturaDenominacion.LImporte.Caption = LCambio.Caption
                            MBCapturaDenominacion.Show 1
                            DoEvents
                         End If
                      End If
                   End If
                   '----- Mando mensaje de REESTRUCTURA DE PRESTAMO
                   If VTipoPago = "PN" Then
                      '----- Valido si hay Pagos Vencidos
                      If HayPagosVencidosFijos(NoSucursalGLOBAL, Val(Campo(0).Text), Format(FechaSISTEMA, "yyyymmdd")) = "N" Then
                         '----- Valido que el Cliente sea Candidato a REESTRUCTURA DE PRESTAMO
                         If EsCandidatoReestructuracion(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                            '----- Calculo Interes Proporcional
                            DiasGLOBAL = 0
                            VInteresProporcional = DameInteresProporcional(NoSucursalGLOBAL, Val(Campo(0).Text), VPeriodo)
                            '----- Obtengo Capital a Prestar
                            DCapital = DameCapitalAPrestar(NoSucursalGLOBAL, Val(Campo(0).Text))
                            '----- Despliego Mensaje
                            SwESCAPE = False
                            VTotalPrestaPresta = DCapital - VInteresProporcional
                            MBMuestraCandidato.LTotal.Caption = Format(VTotalPrestaPresta, "$#,###,##0.00")
                            DoEvents
                            MBMuestraCandidato.Show 1
                            DoEvents
                            If SwESCAPE = False Then
                               '----- Imprimo Ticket de Bonificación de Recargos
                               If SwRECARGO = True Then
                                  If ConTICKET = "SI" Then
                                     ImprimeTicketRecargo Val(Campo(0).Text)
                                  End If
                               End If
                               '----- Inicializo Valores
                               Limpiar
                               Campo(0).SetFocus
                               Exit Sub
                            Else
                               '----- Preparo Reestructuración de Préstamo
                               LImporte.Caption = "$0.00"
                               LCapitalRestante.Caption = "$0.00"
                               LAbonoCapital.Caption = "$0.00"
                               LCambio.Caption = "$0.00"
                               LRecargos.Caption = "$0.00"
                               LTotalPagar.Caption = "$0.00"
                               LComision.Caption = "$0.00"
                               LAbonitos.Caption = "$0.00"
                               LReporteExtravio.Caption = "$0.00"
                               LImporteRecibido.Caption = "$0.00"
                               DPagosPendientes.BackColor = YELLOW
                               SwPASO = True
                               TipoPago_Click 3
                               Exit Sub
                            End If
                         End If
                      End If
                   End If
                   '----- Imprimo Ticket de Bonificación de Recargos
                   If SwRECARGO = True Then
                      If ConTICKET = "SI" Then
                         ImprimeTicketRecargo Val(Campo(0).Text)
                      End If
                   End If
                End If
                '----- Limpio Campos
                Limpiar
                Campo(0).SetFocus
           
           Case Is = 2
                '----- Limpiar Datos
                Limpiar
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
                '----- Previo de Pagos
                If Vacio(LCliente.Caption) = "N" Then
                   MBDespliegaPrevioPagos.LFolio.Caption = Val(Campo(0).Text)
                   MBDespliegaPrevioPagos.LCliente.Caption = LCliente.Caption
                   MBDespliegaPrevioPagos.TSucursal.Text = NoSucursalGLOBAL
                   InteresPASO = VPInteres
                   FechaPREVIO = FechaSISTEMA
                   MBDespliegaPrevioPagos.Show 1
                   If Aceptar.Enabled = True Then Aceptar.SetFocus
                Else
                   MensajeError "Favor de Capturar el Folio de la Boleta"
                   If Campo(0).Enabled = True Then Campo(0).SetFocus
                End If
           
           Case Is = 7
                '----- Capturar Abonitos
                If Vacio(Trim(LCliente.Caption)) = "N" And Val(Campo(0).Text) <> 0 Then
                   AbonitoPASO = 0
                   EstatusPASO = "PF"
                   FolioPASO = Val(Campo(0).Text)
                   PrestamoPASO = 0
                   ComisionPASO = DamePagoFijo(NoSucursalGLOBAL, Val(Campo(0).Text), 1)
                   MBCapturaAbonitos.Mnu_Opciones_Aplicar.Enabled = False
                   MBCapturaAbonitos.Toolbar1.Buttons(2).Enabled = False
                   MBCapturaAbonitos.LCliente.Caption = Trim(LCliente.Caption)
                   MBCapturaAbonitos.Show 1
                   DoEvents
                End If
    
           Case Is = 8
                '----- Pago Futuro
                MBHerramientasCalculoPagosFuturo.Show 1
                Limpiar
                DoEvents
    End Select
End Sub
Private Sub TipoPago_Click(Index As Integer)
    '----- Valido Boleta
    If Val(Campo(0).Text) = 0 Then
       Campo(0).SetFocus
       Exit Sub
    End If
    '----- Deshabilito Botones
    TipoPago(0).Enabled = False
    TipoPago(1).Enabled = False
    TipoPago(2).Enabled = False
    TipoPago(3).Enabled = False
    TipoPago(4).Enabled = False
    TipoPago(5).Enabled = False
    Abonitos.Enabled = True
    FFolio.Enabled = False
    FPagos.Enabled = True
    '----- Valido los Abonitos
    VAbonitos = DameAbonitos(NoSucursalGLOBAL, Val(Campo(0).Text))
    If VAbonitos <> 0 Then
       Abonitos.Caption = "Abonitos" & Salto & Format(VAbonitos, "$###,##0.00")
       Abonitos.BackColor = &H80FFFF
    Else
       Abonitos.Caption = "Aplicar Abonitos"
       Abonitos.BackColor = &H8000000F
    End If
    '----- Elimino Buffers de Captura
    SBUFFER.Execute ("DELETE FROM PagosPendientesBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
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
    '----- Cargo Pagos
    Screen.MousePointer = 11
    Select Case Index
           Case Is = 0
                '*********************************************
                '*                                           *
                '*     P a g o s    a    R e a l i z a r     *
                '*                                           *
                '*********************************************
                VTipoPago = "PN"
                SwTICKET = True
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" And VBoletaReportadaPAG = "N" Then
                   LReporteExtravio.Caption = Format(VCostoReporte, "$##,##0.00")
                   VReporteExtravioTOTAL = VCostoReporte
                   CalculaTotales
                   DPagosPendientes.BackColor = YELLOW
                End If
                '----- Cargo Pagos Pendientes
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
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                         '----- Inserto Pagos en Buffer
                         Sql = "INSERT INTO PagosPendientesBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                               "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                               D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT')"
                         SBUFFER.Execute (Sql)
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                '----- Pongo Focus en Pagos Pendientes
                DPagosPendientes.SetFocus
               
           Case Is = 1
                '**********************************************
                '*                                            *
                '*     L i q u i d a c i ó n    T o t a l     *
                '*                                            *
                '**********************************************
                VTipoPago = "LA"
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que la Boleta Tenga al Menos un PAGO
                If EsBoletaSinPagosFijos(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                   Mensaje "Para Hacer una Liquidación TOTAL, la Boleta debe de" & Salto & _
                           "tener al menos 1 Pago Realizado"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Inicializo Valores
                SwTICKET = True
                SwESCAPE = False
                TComision.Caption = "Penalización:"
                '----- Cargo Datos de Pagos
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
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                         '----- Verifico el Primer Pago por Realizar
                         If Primero = 1 Then
                            If VDiasVencidos = 0 Then
                               '----- Forzo el Primer Vencimiento Pendiente
                               Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje, BInteres, BIVA) " & _
                                     "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", 0, 0, 0, " & _
                                     D0!SaldoInicial & "," & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT', 0, 0, 0)"
                               SBUFFER.Execute (Sql)
                            Else
                               '----- Inserto Pago VENCIDO
                               Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje, BInteres, BIVA) " & _
                                     "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                     D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT', 0, 0, 0)"
                               SBUFFER.Execute (Sql)
                            End If
                            Primero = 0
                         Else
                            If VDiasVencidos <> 0 Then
                               '----- Inserto Pago VENCIDO
                               If SwESCAPE = True Then
                                  If VPagosTradicional = 1 Then
                                     Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje, BInteres, BIVA) " & _
                                           "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                           D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC', " & D0!PAlmacenaje & ", " & D0!PAdministracion + D0!PCustodia + D0!PInteresDividido & ", " & D0!PIvaInteres & ")"
                                  Else
                                     Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje, BInteres, BIVA) " & _
                                           "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, 0, 0, 0, " & _
                                           D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC', " & D0!PAlmacenaje & ", " & D0!PAdministracion + D0!PCustodia + D0!PInteresDividido & ", " & D0!PIvaInteres & ")"
                                  End If
                               Else
                                  Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje, BInteres, BIVA) " & _
                                        "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                        D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ', 0, 'PT', 0, 0, 0)"
                               End If
                               SBUFFER.Execute (Sql)
                            Else
                               '----- Agrego Solo el Capital
                               Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus, Almacenaje, BInteres, BIVA) " & _
                                     "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, 0, 0, 0, " & _
                                     D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, ' ', 0, 'PC', " & D0!PAlmacenaje & ", " & D0!PAdministracion + D0!PCustodia + D0!PInteresDividido & ", " & D0!PIvaInteres & ")"
                               SBUFFER.Execute (Sql)
                            End If
                         End If
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                If Datavacio(Data2.Recordset, "") = True Then
                   Aceptar.SetFocus
                Else
                   DPagosRealizar.SetFocus
                End If
                
           Case Is = 2
                '*************************************
                '*                                   *
                '*     A b o n o   C a p i t a l     *
                '*                                   *
                '*************************************
                VTipoPago = "AC"
                VCapital = 0
                VAbono = 0
                VPagosAbono = ""
                SwTICKET = True
                '----- Valido si hay Pagos Vencidos
                If HayPagosVencidosFijos(NoSucursalGLOBAL, Val(Campo(0).Text), Format(FechaSISTEMA, "yyyymmdd")) = "S" Then
                   Mensaje "Para realizar este movimiento NO puede haber Pagos Vencidos"
                   DPagosPendientes.BackColor = YELLOW
                   TipoPago_Click 0
                   Exit Sub
                End If
                '----- Valido que no se haya hecho ningún Pago
                If EsBoletaSinPagosFijos(NoSucursalGLOBAL, Val(Campo(0).Text)) = "S" Then
                   Mensaje "Este Movimiento NO procede debido a que la boleta NO tiene al menos un pago efectuado"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Obtengo Proximo Vencimiento
                ProximoPago = 0: ProximoImporte = ""
                VProximoVencimiento = DameProximoVencimiento(NoSucursalGLOBAL, Val(Campo(0).Text))
                If ProximoPago <> 0 Then
                   If Siono("Su próximo Vencimiento es el " & VProximoVencimiento & " por " & ProximoImporte & Salto & Salto & "Desea continuar con el Abono a Capital ?") = False Then
                      '----- Inicializar Valores
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" And VBoletaReportadaPAG = "N" Then
                   LReporteExtravio.Caption = Format(VCostoReporte, "$##,##0.00")
                   VReporteExtravioTOTAL = VCostoReporte
                   CalculaTotales
                End If
                '----- Cargo los Posibles Abonos a Capital
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "Estatus = 'PE' " & _
                                                          "ORDER BY NoPago DESC"
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   '----- Obtengo Cuantos Posibles Abonos tengo
                   D0.MoveLast
                   Registros = D0.RecordCount
                   D0.MoveFirst
                   '----- Valido si solo queda un abono
                   If Registros = 1 Then
                      Mensaje "Este Movimiento NO procede debido a que la boleta solo tiene un Pago Pendiente, este debe ser Pagado en forma Normal"
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                   While Not D0.EOF
                         '----- Acumulo Pagos
                         VAbono = VAbono + 1
                         VPagosAbono = VPagosAbono + Format(D0!NoPago, "00")
                         '----- Inserto Pagos en Buffer
                         If Registros <> VAbono Then
                            Sql = "INSERT INTO PagosPendientesBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                  "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", 0, 0, 0, " & _
                                  D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', " & VAbono & ", '" & VPagosAbono & "' , " & D0!Capital + VCapital & ", 'AC')"
                            SBUFFER.Execute (Sql)
                         End If
                         '----- Almaceno Capital ANTERIOR
                         VCapital = VCapital + D0!Capital
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                   '----- Redondeo Capital Posible
                   Set D0 = New ADODB.Recordset
                   Sql = "SELECT * FROM PagosPendientesBUFFER ORDER BY NoPago"
                   D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                   If Datavacio(D0, "") = False Then
                      D0.MoveFirst
                      While Not D0.EOF
                            '----- Edito Valor de Capital Abono
                            Sql = "UPDATE PagosPendientesBUFFER SET CapitalAbono = " & Round(D0!CapitalAbono, 0) & " " & _
                                                               "WHERE NoPago = " & D0!NoPago
                            SBUFFER.Execute (Sql)
                            '----- Siguiente Registro
                            D0.MoveNext
                      Wend
                   End If
                   '----- Muestro los Posibles Pagos
                   SwESCAPE = False
                   MBPosiblesPagosCapital.Show 1
                   DoEvents
                   If SwESCAPE = False Then
                      '----- Inicializar Valores
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                   '----- Inserto Pago cuyo vencimiento es el día de Pago
                   If ProximoPago <> 0 Then
                      If Val(Format(VProximoVencimiento, "yyyymmdd")) = Val(Format(FechaSISTEMA, "yyyymmdd")) Then
                         '----- Inserto Pagos en Buffer
                         Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                               "SELECT NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus FROM PagosPendientesBUFFER WHERE NoPago = " & ProximoPago
                         SBUFFER.Execute (Sql)
                         '----- Elimino Pago en Buffer
                         Sql = "DELETE FROM PagosPendientesBUFFER WHERE NoPago = " & ProximoPago
                         SBUFFER.Execute (Sql)
                      End If
                   End If
                End If
                DPagosPendientes.SetFocus
                
           Case Is = 3
                '******************************************************
                '*                                                    *
                '*     R e E s t r u c t u r a    P r é s t a m o     *
                '*                                                    *
                '******************************************************
                VTipoPago = "RP"
                SwTICKET = False
                '----- Valido si hay Pagos Vencidos
                If HayPagosVencidosFijos(NoSucursalGLOBAL, Val(Campo(0).Text), Format(FechaSISTEMA, "yyyymmdd")) = "S" Then
                   Mensaje "Para realizar este movimiento NO puede haber Pagos Vencidos"
                   DPagosPendientes.BackColor = YELLOW
                   TipoPago_Click 0
                   Exit Sub
                End If
                '----- Valido si la Boleta es Candidata a la Reestructuración del Préstamo
                If EsCandidatoReestructuracion(NoSucursalGLOBAL, Val(Campo(0).Text)) = "N" Then
                   Mensaje "Para realizar este movimiento es requisito haber efectuado la mitad de sus Pagos"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifico Días transcurridos entre hoy y siguiente fecha de Vencimiento
                DiasGLOBAL = 0: VInteresProporcional = 0: ProximoImporte = "$0.00": VCapitalAgregado = 0: VDiasTranscurridos = 0
                VFechaPV = DameProximoVencimiento(NoSucursalGLOBAL, Val(Campo(0).Text))
                If VFechaPV <> "SIN DATOS" Then
                   VDiasTranscurridos = CDate(VFechaPV) - CDate(Format(FechaSISTEMA, "dd/mm/yyyy"))
                End If
                If VDiasTranscurridos <> 0 Then
                   '----- Calculo Interes Proporcional
                   VInteresProporcional = DameInteresProporcional(NoSucursalGLOBAL, Val(Campo(0).Text), VPeriodo)
                   ProximoImporte = "$0.00"
                End If
                '----- Valido si es la Fecha de Vencimiento es el Día de Hoy
                If VDiasTranscurridos = 0 Then
                   '----- Cargo Boleta a Pagar
                   Set D0 = New ADODB.Recordset
                   Sql = "SELECT TOP 1 * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                   "Estatus = 'PE' " & _
                                                                   "ORDER BY NoPago"
                   D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                   If Datavacio(D0, "") = False Then
                      '----- Inserto Pago Unico en Buffer
                      Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                            "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', " & D0!PagoFijo & ", 0, 0, 0, " & _
                            D0!SaldoInicial & ", " & D0!Interes & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'S', 0, ' ' , 0, 'PT')"
                      SBUFFER.Execute (Sql)
                      '----- Activo Ticket del Pago Total
                      SwTICKET = True
                      '----- Conservo el Valor del Capital
                      VCapitalAgregado = Round(D0!Capital, 0)
                   End If
                End If
                '----- Obtengo Capital a Prestar
                DCapital = DameCapitalAPrestar(NoSucursalGLOBAL, Val(Campo(0).Text)) + VCapitalAgregado
                '----- Despliego Mensaje
                Screen.MousePointer = 0
                If SwPASO = False Then
                   SwESCAPE = False
                   VTotalPrestaPresta = DCapital - VInteresProporcional - Val(Format(ProximoImporte, "00000000000000.00"))
                   MBMuestraCandidato.LTotal.Caption = Format(VTotalPrestaPresta, "$#,###,##0.00")
                   DoEvents
                   MBMuestraCandidato.Show 1
                   DoEvents
                   If SwESCAPE = False Then
                      Limpiar
                      Campo(0).SetFocus
                      Exit Sub
                   End If
                End If
                '----- Valido si hay Interes Proporcional
                If VInteresProporcional <> 0 Then
                   '----- Inserto Interes Proporcional como Comisión
                   VComisionesTOTAL = VInteresProporcional
                   CalculaTotales
                End If
                '----- Determino el Importe Automaticamente
                If VReporteExtravioTOTAL = 0 Then
                   Opciones_Click 1
                Else
                   Aceptar.SetFocus
                End If
    
           Case Is = 4
                '*******************************************
                '*                                         *
                '*     C a m b i o   P l a n   P a g o     *
                '*                                         *
                '*******************************************
                VTipoPago = "CP"
                '----- Valido si hay Pagos Vencidos
                If HayPagosVencidosFijos(NoSucursalGLOBAL, Val(Campo(0).Text), Format(FechaSISTEMA, "yyyymmdd")) = "S" Then
                   Mensaje "Para realizar este movimiento NO puede haber Pagos Vencidos"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido que no se haya hecho ningún Pago
                If EsBoletaSinPagosFijos(NoSucursalGLOBAL, Val(Campo(0).Text)) = "N" Then
                   Mensaje "Este Movimiento NO procede debido a que la boleta tiene al menos un pago efectuado"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Pido Autorización para el Cambio de Plan de PAGO
                Screen.MousePointer = 0
                SWAcceso = "AUTORIZACION": PerfilAutorizacionGLOBAL = "(2,4,11)"
                SWAutorizado = False
                NoUsuarioAutorizoGLOBAL = 0
                MBCapturaUsuario.Caption = "    SICAE - BOLETAS - Autorización de Cambio de Plan de Pago"
                MBCapturaUsuario.Show 1
                DoEvents
                If SWAutorizado = False Then
                   Mensaje "Usted NO tiene permiso para hacer Cambios de Planes de Pago"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                NoUsuarioCambioPlan = NoUsuarioAutorizoGLOBAL
                '----- Calculo Interes Proporcional para el Cambio de Plan de Pago
                VInteresProporcional = DameInteresProporcionalCambioPlan(NoSucursalGLOBAL, Val(Campo(0).Text), VDiasRegalo)
                '----- Valido si hay Interes Proporcional
                If VInteresProporcional <> 0 Then
                   '----- Inserto Interes Proporcional como Comisión
                   LComision.Caption = Format(VInteresProporcional, "$##,##0.00")
                   VComisionesTOTAL = VInteresProporcional
                   CalculaTotales
                End If
                '----- Captura de Motivo de Cambio de Plan de Pago
                MotivoPASO = "*"
                MBCapturaMotivos.Titulo.Caption = "Captura de Motivo por el cual se Cambió el Plan de Pago"
                MBCapturaMotivos.Show 1
                If MotivoPASO = "*" Then
                   Mensaje "Debe de existir el Motivo por el cual se Cambió el Plan de Pago"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Solicito cual es el Cambio de Plan de Pago
                SwESCAPE = False: PlazoPASO = 0: TipoPagoPASO = 0: NumeroPagoPASO = 0
                MBCambioPlanPago.Show 1
                If SwESCAPE = False Then
                   Mensaje "Cambio de Plan de Pago Cancelado por el Usuario"
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Verifica Interes Preferenciales
                If Siono("La Boleta tiene Tasa Preferencial ?") = True Then
                   VPInteres = Val(LInteres.Caption)
                Else
                   VPInteres = VerificaInteres(NoSucursalGLOBAL, VCategoria, VPrestamo, PlazoPASO)
                End If
                '----- Valido si hay que pagar algo o no
                If Val(StripString(LTotalPagar.Caption)) <> 0 Then
                   Aceptar.SetFocus
                Else
                   Opciones_Click 1
                End If
    
           Case Is = 5
                '***************************************************
                '*                                                 *
                '*     C a m b i o   a   T r a d i c i o n a l     *
                '*                                                 *
                '***************************************************
                VTipoPago = "CT"
                '----- Valido si la Boleta está Reportada
                If VBoletaReportada = "S" Then
                   MBMensajeBoletaReportada.Show 1
                   DoEvents
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                '----- Cargo Datos de Pagos
                SwTICKET = True
                Set D0 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                          "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                          "Estatus = 'PE' " & _
                                                          "ORDER BY NoPago"
                D0.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                Primero = 1: VInteresProporcional = 0
                If Datavacio(D0, "") = False Then
                   While Not D0.EOF
                         '----- Calculo Días Vencidos
                         VDiasVencidos = DameDiasVencidos(CDate(Format(FechaSISTEMA, "dd/mm/yyyy")), CDate(Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd/mm/yyyy")))
                         '----- Calculo Recargos Normales
                         VRecargos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                         '----- Calculo Recargos Interes Corrido
                         VRecargosCorridos = DameTotalRecargos(D0!PagoFijo, VDiasVencidos)
                         '----- Inserto Pagos
                         If VDiasVencidos <> 0 Then
                            '----- Al menos hay un Día Vencido
                            Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                  "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                  D0!SaldoInicial & ", " & IIf(VDiasVencidos <> 0, D0!Interes, 0) & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, 'N', 0, 'PC')"
                            SBUFFER.Execute (Sql)
                            Primero = 0
                         Else
                            If Primero = 1 Then
                               '----- Calculo Comisión Proporcional para el Primer Pago
                               VInteresProporcional = DameInteresProporcionalCambiate(NoSucursalGLOBAL, Val(Campo(0).Text), D0!NoPago, VDiasRegalo)
                               '----- Solo el Primero con Comisión
                               Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                     "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                     D0!SaldoInicial & ", " & VInteresProporcional & ", " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, 'S', 0, 'PC')"
                               SBUFFER.Execute (Sql)
                               Primero = 0
                            Else
                               '----- El Resto sin Comisión
                               Sql = "INSERT INTO PagosRealizarBUFFER(NoPago, FechaVencimiento, DFechaVencimiento, Importe, DiasVencidos, Recargos, RecargosCorridos, SaldoInicial, Interes, Iva, Capital, SaldoFinal, Abono, NoPagoAbono, PagosAbono, CapitalAbono, Estatus) " & _
                                     "VALUES(" & D0!NoPago & ", '" & D0!FechaVencimiento & "', '" & Format(Mid(D0!FechaVencimiento, 7, 2) + "/" + Mid(D0!FechaVencimiento, 5, 2) + "/" + Mid(D0!FechaVencimiento, 1, 4), "dd-mmm-yyyy") & "', 0, " & VDiasVencidos & ", " & VRecargos & ", " & VRecargosCorridos & ", " & _
                                     D0!SaldoInicial & ", 0, " & D0!IvaInteres & ", " & D0!Capital & ", " & D0!SaldoFinal & ", 'N', 0, 'N', 0, 'PC')"
                               SBUFFER.Execute (Sql)
                            End If
                         End If
                         '----- Siguiente Registro
                         D0.MoveNext
                   Wend
                End If
                '----- Calculo Capital a Prestar
                VCapitalTradicional = 0
                Sql = "SELECT Sum(Capital) as BCapital FROM PagosRealizarBUFFER WHERE Abono = 'N'"
                Set D0 = New ADODB.Recordset
                D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
                If Datavacio(D0, "") = False Then
                   '----- Capital
                   VCapitalTradicional = IIf(IsNull(D0!BCapital), "$0.00", Format(Round(D0!BCapital, 0), "$##,###,##0.00"))
                End If
                '----- Captura de Nuevo Préstamo de Tradicional
                Screen.MousePointer = 0
                CategoriaGLOBAL = VCategoria
                PrestamoGLOBAL = VCapitalTradicional
                DiasVencimientoGLOBAL = 0
                ValorComercialGLOBAL = 0
                ValorComisionGLOBAL = 0
                ComisionGLOBAL = 0
                NumeroPromocionPASO = 0
                DiferenciaGLOBAL = 0
                NoUsuarioVencimientoGLOBAL = 0
                NoUsuarioPromocionesGLOBAL = 0
                MotivoVencimientoGLOBAL = "*"
                FolioGLOBAL = Val(Campo(0).Text)
                MBCapturaCambiateTradicional.Show 1
                DoEvents
                If SwESCAPE = False Then
                   Limpiar
                   Campo(0).SetFocus
                   Exit Sub
                End If
                TCapital.Caption = "Nuevo Préstamo: "
                Aceptar.SetFocus
    End Select
    Screen.MousePointer = 0
    '----- Refresca Grids
    RefrescaGrids
    CalculaTotales
End Sub
Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.Index
           Case Is = 1  '----- Confirmar
                Opciones_Click 1
           Case Is = 2  '----- Limpiar Datos
                Opciones_Click 2
           Case Is = 3  '----- Historial del Cliente
                Opciones_Click 3
           Case Is = 4  '----- Salir
                Opciones_Click 4
           Case Is = 5  '----- Plazos
                Opciones_Click 5
           Case Is = 6  '----- Previo de Pagos
                Opciones_Click 6
           Case Is = 7  '----- Abonitos
                Opciones_Click 7
           Case Is = 8  '----- Pago Futuro
                Opciones_Click 8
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
       VComisionOriginal = IIf(IsNull(D0!Interes), 0, D0!Interes)
       VAlmacenaje = IIf(IsNull(D0!Almacenaje), 0, D0!Almacenaje)
       VAdministracion = IIf(IsNull(D0!Administracion), 0, D0!Administracion)
       VCustodia = IIf(IsNull(D0!Custodia), 0, D0!Custodia)
       VInteresDividido = IIf(IsNull(D0!InteresDividido), 0, D0!InteresDividido)
       VIvaInteres = IIf(IsNull(D0!IvaInteres), 0, D0!IvaInteres)
    Else
       VInteres = 0: VAvaluo = 0: VFestivo = "N": VCostoReporte = 0: VComisionOriginal = 0
       VAlmacenaje = 0: VAdministracion = 0: VCustodia = 0: VInteresDividido = 0: VIvaInteres = 0
    End If
End Sub
Private Sub RefrescaGrids()
    '----- Selecciono Grid de Pagos Pendientes
    Screen.MousePointer = 11
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosPendientesBUFFER WHERE Abono = 'S' ORDER BY NoPago"
    D1.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data1.Recordset = D1
    '----- Selecciono Grid de Pagos a Realizar
    Set D2 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosRealizarBUFFER WHERE Abono = 'S' ORDER BY NoPago DESC"
    D2.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    Set Data2.Recordset = D2
    Screen.MousePointer = 0
End Sub
Private Sub CalculaTotales()
    '----- Calculo Importe y Recargos
    Sql = "SELECT Sum(Importe) AS BImporte, Sum(Recargos) AS BRecargos, Sum(RecargosCorridos) AS BRecargosCorridos " & _
          "FROM PagosRealizarBUFFER " & _
          "WHERE Abono = 'S'"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       '----- Despliego Recargos
       If SwRECARGO = False Then
          LRecargos.Caption = IIf(IsNull(D0!BRecargos), "$0.00", Format(D0!BRecargos, "$##,###,##0.00"))
          VRecargosTOTAL = IIf(IsNull(D0!BRecargos), 0, Round(D0!BRecargos, 0))
          VRecargosCorridosTOTAL = IIf(IsNull(D0!BRecargosCorridos), 0, Round(D0!BRecargosCorridos, 0))
       End If
       '----- Despliego Importe
       LImporte.Caption = IIf(IsNull(D0!BImporte), "$0.00", Format(D0!BImporte, "$##,###,##0.00"))
    Else
       '----- Se dejan Valores en CERO
       LImporte.Caption = "$0.00"
       LRecargos.Caption = "$0.00"
       LAbonoCapital.Caption = "$0.00"
       LCapitalRestante.Caption = "$0.00"
       VRecargosCorridosTOTAL = 0
    End If
    '----- Calculo Abono a Capital
    If VTipoPago = "AC" Then
       '----- Calculo solo Capital
       Sql = "SELECT Sum(Capital) as BCapital FROM PagosRealizarBUFFER WHERE Abono = 'N'"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Se Suma Abono a Capital
          LAbonoCapital.Caption = IIf(IsNull(D0!BCapital), "$0.00", Format(Round(D0!BCapital, 0), "$##,###,##0.00"))
       Else
          '----- Se dejan Valores en CERO
          LAbonoCapital.Caption = "$0.00"
       End If
    End If
    '----- Calculo Liquidación Total
    If VTipoPago = "LA" Then
       '----- Calculo solo Capital
       Sql = "SELECT Sum(Capital) as BCapital, Sum(Recargos) AS BRecargos, Sum(RecargosCorridos) AS BRecargosCorridos, Sum(Almacenaje) AS BAlmacenaje, " & _
                    "Sum(BInteres) AS SumaBInteres, Sum(BIVA) AS SumaBIVA " & _
             "FROM PagosRealizarBUFFER " & _
             "WHERE Abono = 'N'"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Se Suma Capital
          LCapitalRestante.Caption = IIf(IsNull(D0!BCapital), "$0.00", Format(Round(D0!BCapital, 0), "$##,###,##0.00"))
          '----- Despliego Recargos
          If SwESCAPE = True Then
             If SwRECARGO = False Then
                LRecargos.Caption = IIf(IsNull(D0!BRecargos), "$0.00", Format(D0!BRecargos, "$##,###,##0.00"))
                VRecargosTOTAL = IIf(IsNull(D0!BRecargos), 0, Round(D0!BRecargos, 0))
                VRecargosCorridosTOTAL = IIf(IsNull(D0!BRecargosCorridos), 0, Round(D0!BRecargosCorridos, 0))
             End If
          End If
          '----- Cobro de Almacenaje por Liquidación Total
          LComision.Caption = IIf(IsNull(D0!BAlmacenaje), "$0.00", Format(Round(D0!BAlmacenaje, 0), "$##,###,##0.00"))
          '----- Bonificación de Intereses
          VBInteres = IIf(IsNull(D0!SumaBInteres), 0, D0!SumaBInteres)
          VBIVA = IIf(IsNull(D0!SumaBIVA), 0, D0!SumaBIVA)
       Else
          '----- Se dejan Valores en CERO
          LCapitalRestante.Caption = "$0.00"
          If SwESCAPE = True Then
             If SwRECARGO = False Then
                LRecargos.Caption = "$0.00"
                VRecargosTOTAL = 0
                VRecargosCorridosTOTAL = 0
             End If
          End If
       End If
    End If
    '----- Calculo Cambiate a Tradicional
    If VTipoPago = "CT" Then
       '----- Calculo Capital y Recargos
       Sql = "SELECT Sum(Capital) as BCapital, Sum(Recargos) AS BRecargos, Sum(RecargosCorridos) AS BRecargosCorridos, Sum(Interes) AS BInteres " & _
             "FROM PagosRealizarBUFFER " & _
             "WHERE Abono = 'N'"
       Set D0 = New ADODB.Recordset
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          '----- Capital
          LCapitalRestante.Caption = Format(PrestamoGLOBAL, "$##,###,##0.00")
          '----- Verifico si debe haber Recargos o No
          If SwRECARGO = False Then
             '----- Recargos
             LRecargos.Caption = IIf(IsNull(D0!BRecargos), "$0.00", Format(D0!BRecargos, "$##,###,##0.00"))
             VRecargosTOTAL = IIf(IsNull(D0!BRecargos), 0, D0!BRecargos)
             VRecargosCorridosTOTAL = IIf(IsNull(D0!BRecargosCorridos), 0, Round(D0!BRecargosCorridos, 0))
          End If
          '----- Calculo Recargos Corridos
          VRecargosCorridosTOTAL = IIf(IsNull(D0!BRecargosCorridos), 0, Round(D0!BRecargosCorridos, 0))
          '----- Capital
          LComision.Caption = IIf(IsNull(D0!BInteres), "$0.00", Format(Round(D0!BInteres, 0), "$##,###,##0.00"))
       Else
          '----- Se dejan Valores en CERO
          LCapitalRestante.Caption = "$0.00"
          LRecargos.Caption = "$0.00"
          LComision.Caption = "$0.00"
       End If
    End If
    '----- Calculo Total a Pagar
    If VTipoPago = "CT" Then
       VTotal = Val(StripString(LImporte.Caption)) + Val(StripString(LAbonoCapital.Caption)) + Val(StripString(LRecargos.Caption)) + Val(StripString(LComision.Caption)) + Val(StripString(LReporteExtravio.Caption)) - Val(StripString(LAbonitos.Caption))
    Else
       VTotal = Val(StripString(LImporte.Caption)) + Val(StripString(LCapitalRestante.Caption)) + Val(StripString(LAbonoCapital.Caption)) + Val(StripString(LRecargos.Caption)) + Val(StripString(LComision.Caption)) + Val(StripString(LReporteExtravio.Caption)) - Val(StripString(LAbonitos.Caption))
    End If
    LTotalPagar.Caption = Format(VTotal, "$##,###,##0.00")
    '----- Calculo Cambio
    LCambio.Caption = Format(Val(StripString(LImporteRecibido.Caption)) - Val(StripString(LTotalPagar.Caption)), "$###,###,##0.00")
    LCambio.Refresh
End Sub
Function NumeroPagoSiguiente(Tabla As String, Condicion As String) As Integer
    '----- Obtengo el Número de Pago Siguiente
    Sql = "SELECT " & Condicion & "(NoPago) AS Siguiente FROM " & Tabla & " WHERE Abono = 'S'"
    Set D0 = New ADODB.Recordset
    D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D0, "") = False Then
       NumeroPagoSiguiente = IIf(IsNull(D0!Siguiente), 0, D0!Siguiente)
    Else
       NumeroPagoSiguiente = 0
    End If
End Function
Private Sub Limpiar()
    '----- Limpiar Campos
    NoUsuarioCAJA = 0
    VAceptarPagoFacil = "NO"
    SwPASO = False
    SwESCAPE = False
    TCapital.Caption = "Capital Restante: "
    TComision.Caption = "Comisiones:"
    LNoCliente.Caption = ""
    LCliente.Caption = ""
    LIdentificacion.Caption = ""
    LBolsa.Caption = ""
    LMeses.Caption = ""
    LPeriodo.Caption = ""
    LPagos.Caption = ""
    LPrestamo.Caption = ""
    LComisiones.Caption = ""
    LTotal.Caption = ""
    LFechaBoleta.Caption = ""
    LReporte.Caption = ""
    LCategoria.Caption = ""
    LInteres.Caption = ""
    LDiasRegalo.Caption = ""
    LDescripcion.Text = ""
    LPlazo.Caption = ""
    LImporte.Caption = "$0.00"
    LCapitalRestante.Caption = "$0.00"
    LAbonoCapital.Caption = "$0.00"
    LCambio.Caption = "$0.00"
    LRecargos.Caption = "$0.00"
    LTotalPagar.Caption = "$0.00"
    LComision.Caption = "$0.00"
    LAbonitos.Caption = "$0.00"
    LReporteExtravio.Caption = "$0.00"
    LImporteRecibido.Caption = "$0.00"
    Campo(0).Text = ""
    VRecargosCorridosTOTAL = 0
    NoUsuarioAutorizoGLOBAL = 0
    TipoRecargoGLOBAL = 0
    MotivoPASO = "*"
    VTotalPrestaPresta = 0
    MotivoComisionGLOBAL = "*"
    MotivoReporteGLOBAL = "*"
    DiasGLOBAL = 0
    VInteresProporcional = 0
    VComisionesTOTAL = 0
    VReporteExtravioTOTAL = 0
    CategoriaGLOBAL = 0
    PrestamoGLOBAL = 0
    DiasVencimientoGLOBAL = 0
    ValorComercialGLOBAL = 0
    ValorComisionGLOBAL = 0
    ComisionGLOBAL = 0
    FolioGLOBAL = 0
    NumeroPromocionPASO = 0
    DiferenciaGLOBAL = 0
    NoUsuarioVencimientoGLOBAL = 0
    MotivoVencimientoGLOBAL = "*"
    NoUsuarioPromocionesGLOBAL = 0
    ProximoImporte = "$0.00"
    VBInteres = 0
    VBIVA = 0
    SwRECARGO = False
    SwTICKET = True
    VTipoPago = ""
    VLetrero = ""
    Letrero.Visible = False
    Campo(0).BackColor = WHITE
    Abonitos.BackColor = &H8000000F
    DPagosPendientes.BackColor = WHITE
    DPagosRealizar.BackColor = WHITE
    '----- Obtener Último Folio de Boleta
    Set D2 = New ADODB.Recordset
    Sql = "SELECT TOP 1 * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " " & _
                                                 "ORDER BY Folio DESC"
    D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D2, "") = False Then
       UltimoFolio.Caption = IIf(IsNull(D2!Folio), 0, D2!Folio)
    Else
       UltimoFolio.Caption = 0
    End If
    '----- Elimino Buffers de Captura
    SBUFFER.Execute ("DELETE FROM PagosPendientesBUFFER")
    SBUFFER.Execute ("DELETE FROM PagosRealizarBUFFER")
    RefrescaGrids
    '----- Establezco Controles
    FFolio.Enabled = True
    FPagos.Enabled = False
    TipoPago(0).Enabled = True
    TipoPago(1).Enabled = True
    TipoPago(2).Enabled = True
    TipoPago(3).Enabled = True
    TipoPago(4).Enabled = True
    TipoPago(5).Enabled = True
    Abonitos.Enabled = False
End Sub
Private Sub GraboPagos()
    '----- Grabo los Pagos Hechos en Caja y cambio su estatus
    If VTipoPago <> "RP" Then
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM PagosRealizarBUFFER ORDER BY NoPago"
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          While Not D0.EOF
                '----- Afecto Estatus de cada Pago
                Sql = "UPDATE SICAEPagosFijos SET Estatus = '" & D0!Estatus & "' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                                      "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                                      "NoPago = " & D0!NoPago
                SCONEXION.Execute (Sql)
                '----- Grabo el Movimiento de la Caja
                Set D3 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                               "NoPago = " & D0!NoPago
                D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D3, "") = True Then
                   '----- Inserto el Movimiento en Caja por Primera Vez
                   Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                         "VALUES(" & NoSucursalGLOBAL & ", " & Val(Campo(0).Text) & ", " & D0!NoPago & ", 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 2, " & VPrestamo & ", " & VInteresTotal & ", " & D0!Capital & ", " & D0!Interes & ", " & D0!Iva & ", " & D0!Recargos & ", " & D0!RecargosCorridos & ", " & D0!DiasVencidos & ", " & IIf(D0!Estatus = "PT", D0!Importe, Round(D0!Capital, 0)) & ", " & _
                         NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(StripString(LTotalPagar.Caption)) & ", " & Val(StripString(LImporteRecibido.Caption)) & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                Else
                   '----- Actualizo el Movimiento en Caja porque ya EXISTE
                   Sql = "UPDATE SICAEMovimientosCaja SET TipoPrestamo = 'PF', " & _
                                                         "FechaMovimiento = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "TipoMovimiento = 2, " & _
                                                         "Prestamo = " & VPrestamo & ", " & _
                                                         "InteresTotal = " & VInteresTotal & ", " & _
                                                         "Capital = " & D0!Capital & ", " & _
                                                         "InteresCapitalizado = " & D0!Interes & ", " & _
                                                         "IvaIC = " & D0!Iva & ", " & _
                                                         "RecargosNormal = " & D0!Recargos & ", " & _
                                                         "RecargosCorridos = " & D0!RecargosCorridos & ", " & _
                                                         "DiasVencidos = " & D0!DiasVencidos & ", " & _
                                                         "Importe = " & IIf(D0!Estatus = "PT", D0!Importe, Round(D0!Capital, 0)) & ", " & _
                                                         "TotalPagado = " & Val(StripString(LTotalPagar.Caption)) & ", " & _
                                                         "TotalRecibido = " & Val(StripString(LImporteRecibido.Caption)) & ", " & _
                                                         "NoUsuario = " & NoUsuarioCAJA & ", " & _
                                                         "Caja = " & NumeroCAJA & ", " & _
                                                         "NoUsuarioCancelacion = 0, FechaCancelacion = ' ', MotivoCancelacion = '*', " & _
                                                         "Estatus = 'A', " & _
                                                         "HoraMovimiento = '" & DeterminaHoraServidor() & "', " & _
                                                         "FechaAlta = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                         "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                               "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                               "NoPago = " & D0!NoPago
                   SCONEXION.Execute (Sql)
                End If
                '----- Siguiente Registro
                D0.MoveNext
          Wend
       End If
       '----- Grabo Recargos en caso de haber
       If VRecargosTOTAL <> 0 Then
          FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 1, " & Val(StripString(LRecargos.Caption)) & ", " & VRecargosTOTAL & ", " & NoUsuarioRecargosGLOBAL & ", '" & MotivoPASO & "', " & TipoRecargoGLOBAL & ", 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Estatus de la Boleta para Pagos Normales y Abono a Capital
       If VTipoPago = "PN" Or VTipoPago = "AC" Then
          If HayPagosPendientes(NoSucursalGLOBAL, Val(Campo(0).Text)) = "N" Then
             '----- Afecto Estatus de la Boleta a Finiqutada
             Sql = "UPDATE SICAEBoletas SET Estatus = 'FI' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                "TipoPrestamo = 'PF'"
             SCONEXION.Execute (Sql)
             '----- Termino Reporte en caso de haber
             Sql = "UPDATE SICAEBoletasReportadas SET Estatus = 'T', " & _
                                                     "FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                     "MotivoTermino = 'FI' " & _
                                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                       "Estatus = 'A'"
             SCONEXION.Execute (Sql)
          End If
       End If
       '----- Estatus de FA a Boleta Liquidada Totalmente
       If VTipoPago = "LA" Then
          '----- Afecto Estatus de la Boleta
          Sql = "UPDATE SICAEBoletas SET Estatus = 'FA' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                             "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                             "TipoPrestamo = 'PF'"
          SCONEXION.Execute (Sql)
          '----- Termino Reporte en caso de haber
          Sql = "UPDATE SICAEBoletasReportadas SET Estatus = 'T', " & _
                                                  "FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                  "MotivoTermino = 'FA' " & _
                                                  "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                        "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                        "Estatus = 'A'"
          SCONEXION.Execute (Sql)
          '----- Grabo Cobro de Almacenaje
          If Val(Format(LComision.Caption, "00000000000000.00")) <> 0 Then
             FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
             Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                   "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 25, " & Val(Format(LComision.Caption, "00000000000000.00")) & ", " & _
                   Val(Format(LComision.Caption, "00000000000000.00")) & ", 0, ' ', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
             SCONEXION.Execute (Sql)
          End If
       End If
       '----- Valido si Hay NOTA DE CREDITO por ABONITOS
       If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
          Select Case VTipoPago
                 Case Is = "PN"
                      VDescripcionAbonito = "GENERACION AUTOMATICA ABONITO-PAGOS NORMALES"
                 Case Is = "LA"
                      VDescripcionAbonito = "GENERACION AUTOMATICA ABONITO-PAGOS LIQUIDACION TOTAL"
                 Case Is = "AC"
                      VDescripcionAbonito = "GENERACION AUTOMATICA ABONITO-PAGOS ABONO A CAPITAL"
                 Case Is = "CP"
                      VDescripcionAbonito = "GENERACION AUTOMATICA ABONITO-PAGOS CAMBIO PLAN"
                 Case Is = "CT"
                      VDescripcionAbonito = "GENERACION AUTOMATICA ABONITO-PAGOS CAMBIO TRADICIONAL"
          End Select
          FolioNota = DameFolioNotaCredito(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAENotasCredito(NoSucursal, FolioNota, FechaNota, FolioBoleta, TipoPrestamo, NoUsuario, Autorizo, Cantidad, CantidadSugerida, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja, HoraNota) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioNota & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 'PF', " & NoUsuarioGLOBAL & ", '" & VDescripcionAbonito & "', " & Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", " & Val(Format(LAbonitos.Caption, "00000000000000.00")) & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Aplico ABONITOS
       If Val(Format(LAbonitos.Caption, "00000000000000.00")) <> 0 Then
          AplicaABONITOS NoSucursalGLOBAL, Format(FechaSISTEMA, "yyyymmdd"), Val(Campo(0).Text)
       End If
       '----- Grabo Datos de Cambiate a Tradicional
       If VTipoPago = "CT" Then
          GraboCambiateTradicional
       End If
    End If
    '----- Grabo Comisiones en caso de haber
    If VComisionesTOTAL <> 0 And VTipoPago <> "LA" Then
       FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 2, " & VComisionesTOTAL & ", " & VComisionesTOTAL & ", " & NoUsuarioComision & ", '" & MotivoComisionGLOBAL & "', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Grabo Comisión Real por Liquidación Aniticipada TRAVESTI
    If VComisionesTOTAL <> 0 And VTipoPago = "LA" Then
       FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 7, " & VComisionesTOTAL & ", " & VComisionesTOTAL & ", " & NoUsuarioComision & ", '" & MotivoComisionGLOBAL & "', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
    End If
    '----- Grabo Reportes de Extravio en caso de haber
    If VReporteExtravioTOTAL <> 0 Then
       '----- Hago Cobro en Caja
       FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 3, " & Val(StripString(LReporteExtravio.Caption)) & ", " & VReporteExtravioTOTAL & ", " & NoUsuarioReporte & ", '" & MotivoReporteGLOBAL & "', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
       '----- Doy Estatus de Pagado al Reporte de Extravio
       Sql = "UPDATE SICAEBoletasReportadas SET Pagado = 'S' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                                  "Estatus = 'A'"
       SCONEXION.Execute (Sql)
    End If
    '----- Valido PLAZO para cancelar
    Set D4 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletasPlazos WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                 "Estatus = 'A'"
    D4.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       '----- Cancelo Plazo
       Sql = "UPDATE SICAEBoletasPlazos SET Estatus = 'C', " & _
                                           "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                           "HoraCancelacion = '" & DeterminaHoraServidor() & "', " & _
                                           "NoUsuarioCancelacion = " & NoUsuarioGLOBAL & ", " & _
                                           "MotivoCancelacion = 'EL CLIENTE REALIZO UN PAGO' " & _
                                           "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                 "FolioBoleta = " & Val(Campo(0).Text) & " AND " & _
                                                 "Estatus = 'A'"
       SCONEXION.Execute (Sql)
    End If
End Sub
Private Sub ReestructuracionPrestamo(S As Integer, F As Long)
   '----- Obtengo Datos de la Boleta
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & S & " AND " & _
                                           "Folio = " & F & " AND " & _
                                           "TipoPrestamo = 'PF'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Verifica Interes Preferenciales
       If Siono("La Boleta tiene Tasa Preferencial ?") = True Then
          VPInteres = Val(LInteres.Caption)
       Else
          VPInteres = VerificaInteres(S, D1!NoCategoria, D1!Prestamo, D1!Meses)
       End If
       '----- Genero Pago
       Select Case D1!Periodo
              Case Is = 1
                   PeriodoPASO = 4
                   VREPeriodo = 7
              Case Is = 2
                   PeriodoPASO = 2
                   VREPeriodo = 15
              Case Is = 3
                   PeriodoPASO = 1
                   VREPeriodo = 30
       End Select
       '----- Calculo Valores
       VRate = (VPInteres / 100) / PeriodoPASO
       VPagos = Round(Pmt(VRate, D1!Pagos, D1!Prestamo * -1), 0)
       VUltimoPago = DameUltimoPagosFijo(D1!Prestamo, VRate, VPagos, D1!Pagos)
       VTotal = (VPagos * (D1!Pagos - 1)) + VUltimoPago
       VInteresTotal = VTotal - D1!Prestamo
       '***********************************************************
       '*      Calculo de Comisiones    P A R A    P A G O S      *
       '***********************************************************
       CPrestamo = Val(Format(D1!Prestamo, "00000000000000.00"))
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
       FolioSiguiente = DameNumeroFolioSiguiente(S)
       Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, NoUsuarioVencimiento, " & _
             "MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
             "VALUES(" & S & ", " & FolioSiguiente & ", 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D1!NoCliente & ", " & D1!NoBolsa & ", " & D1!Meses & ", " & D1!Periodo & ", " & D1!Pagos & ", " & D1!Prestamo & ", " & D1!ValorComercial & ", " & VPInteres & ", " & VInteresTotal & ", " & VPagos & ", " & VUltimoPago & ", 'PE', " & NoUsuarioCAJA & ", " & D1!NoAutorizoInteres & ", '" & D1!MotivoCambioInteres & "', '" & D1!FechaCambioInteres & "', " & D1!NoAutorizoCancelar & ", '" & D1!MotivoCancelar & "', '" & D1!FechaCancelacion & "', " & D1!NoUsuarioEnajenacion & ", '" & D1!FechaEnajenacion & "', " & D1!FolioEnajenacion & ", " & D1!NoAutorizoCambioPlan & ", '" & D1!MotivoCambioPlan & "', '" & D1!FechaCambioPlan & "', '" & D1!HistoriaPagosFijos & "', '" & D1!HistoriaExpress & "', " & _
             D1!Cotizacion & ", " & D1!TipoCotizacion & ", " & D1!ClasificacionCliente & ", 0, " & D1!NoCategoria & ", " & D1!Valor01 & ", " & D1!Valor02 & ", " & D1!Valor03 & ", " & D1!Valor04 & ", " & D1!Valor05 & ", " & D1!Valor06 & ", " & D1!Valor07 & ", " & D1!Valor08 & ", " & D1!Valor09 & ", " & D1!Valor10 & ", " & D1!Valor11 & ", " & D1!Valor12 & ", " & D1!Valor13 & ", '" & D1!Descripcion01 & "', '" & D1!Descripcion02 & "', '" & D1!Descripcion03 & "', '" & D1!Descripcion04 & "', '" & _
             D1!Descripcion05 & "', '" & D1!Descripcion06 & "', '" & D1!Descripcion07 & "', '" & D1!Descripcion08 & "', " & D1!NoTipoAparato & ", '" & D1!SistemaTradicional & "', " & D1!Caja & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & D1!Cambiate & "', " & D1!DiasRegalo & ", 'NO', 0, 0, '*', ' ', 0, 0, 0, '" & DeterminaHoraServidor() & "', " & D1!NoUsuarioSolicitud & ", " & D1!Costo01 & ", " & D1!Costo02 & ", " & D1!Costo03 & ", " & D1!Costo04 & ", " & D1!Costo05 & ", " & D1!Costo06 & ", " & D1!Costo07 & ", " & D1!Costo08 & ", " & D1!Costo09 & ", " & D1!Costo10 & ", " & D1!Costo11 & ", " & D1!Costo12 & ", " & D1!Costo13 & ", " & _
             CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, 'NO')"
       SCONEXION.Execute (Sql)
       '------ Inserto Cotización de Boleta
       Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
             "SELECT " & S & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
             "WHERE NoSucursal = " & S & " AND Folio = " & F
       SCONEXION.Execute (Sql)
       '----- Guardo Movimiento de Caja
       Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
             "VALUES(" & S & ", " & FolioSiguiente & ", 0, 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & D1!Prestamo & ", " & VInteresTotal & ", 0, 0, 0, 0, 0, 0, " & D1!Prestamo & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
       '----- Tabla de Amortización
       VVencimientos = GeneraTablaAmortizacion(D1!Pagos, FechaSISTEMA, 0, VREPeriodo, VFestivo, IvaGLOBAL, S, FolioSiguiente, VPagos, VUltimoPago, D1!Prestamo, VRate, "R", CPAlmacenaje, CPAdministracion, CPCustodia, CPInteresDividido, CPIvaInteres)
       '----- Guardo Boleta por Imprimir
       Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) VALUES(" & S & ", " & FolioSiguiente & ", 'PF')"
       SCONEXION.Execute (Sql)
       '----- Grabo los Pagos Virtuales
       Set D2 = New ADODB.Recordset
       Sql = "SELECT * FROM SICAEPagosFijos WHERE NoSucursal = " & S & " AND " & _
                                                 "Folio = " & F & " AND " & _
                                                 "Estatus = 'PE' " & _
                                                 "ORDER BY NoPago"
       D2.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
       If Datavacio(D2, "") = False Then
          While Not D2.EOF
                '----- Verifico si es Pago Completo
                VPagoCompleto = EsPagoCompleto(D2!NoPago)
                '----- Afecto Estatus de cada Pago
                Sql = "UPDATE SICAEPagosFijos SET Estatus = '" & IIf(VPagoCompleto = "N", "LV", "PT") & "' WHERE NoSucursal = " & S & " AND " & _
                                                                                                                "Folio = " & F & " AND " & _
                                                                                                                "NoPago = " & D2!NoPago
                SCONEXION.Execute (Sql)
                '----- Grabo el Movimiento de la Caja
                Set D3 = New ADODB.Recordset
                Sql = "SELECT * FROM SICAEMovimientosCaja WHERE NoSucursal = " & S & " AND " & _
                                                               "Folio = " & F & " AND " & _
                                                               "NoPago = " & D2!NoPago
                D3.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
                If Datavacio(D3, "") = True Then
                   '----- Inserto el Movimiento en Caja por Primera Vez
                   Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
                         "VALUES(" & S & ", " & F & ", " & D2!NoPago & ", 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 2, " & D1!Prestamo & ", " & D1!Interes & ", " & D2!Capital & ", " & D2!Interes & ", " & D2!IvaInteres & ", 0, 0, 0, " & _
                         IIf(VPagoCompleto = "N", Round(D2!Capital, 0), D2!PagoFijo) & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(StripString(LTotalPagar.Caption)) & ", " & Val(StripString(LImporteRecibido.Caption)) & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
                   SCONEXION.Execute (Sql)
                Else
                   '----- Actualizo el Movimiento en Caja porque ya EXISTE
                   Sql = "UPDATE SICAEMovimientosCaja SET TipoPrestamo = 'PF', " & _
                                                         "FechaMovimiento = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                                         "TipoMovimiento = 2, " & _
                                                         "Prestamo = " & D1!Prestamo & ", " & _
                                                         "InteresTotal = " & D1!Interes & ", " & _
                                                         "Capital = " & D2!Capital & ", " & _
                                                         "InteresCapitalizado = " & D2!Interes & ", " & _
                                                         "IvaIC = " & D2!IvaInteres & ", " & _
                                                         "RecargosNormal = 0, RecargosCorridos = 0, DiasVencidos = 0, " & _
                                                         "Importe = " & IIf(VPagoCompleto = "N", Round(D2!Capital, 0), D2!PagoFijo) & ", " & _
                                                         "TotalPagado = " & Val(StripString(LTotalPagar.Caption)) & ", " & _
                                                         "TotalRecibido = " & Val(StripString(LImporteRecibido.Caption)) & ", " & _
                                                         "Caja = " & NumeroCAJA & ", " & _
                                                         "NoUsuario = " & NoUsuarioCAJA & ", " & _
                                                         "NoUsuarioCancelacion = 0, FechaCancelacion = ' ', MotivoCancelacion = '*', " & _
                                                         "Estatus = 'A', " & _
                                                         "HoraMovimiento = '" & DeterminaHoraServidor() & "', " & _
                                                         "FechaAlta = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                                         "WHERE NoSucursal = " & S & " AND " & _
                                                               "Folio = " & F & " AND " & _
                                                               "NoPago = " & D2!NoPago
                                                        
                   SCONEXION.Execute (Sql)
                End If
                '----- Siguiente Registro
                D2.MoveNext
          Wend
       End If
       '----- Afecto Estatus de la Boleta
       Sql = "UPDATE SICAEBoletas SET Estatus = 'FR', " & _
                                     "FolioReestructuracion = " & FolioSiguiente & ", " & _
                                     "TotalPrestaPrestaExpress = " & VTotalPrestaPresta & " " & _
                                     "WHERE NoSucursal = " & S & " AND Folio = " & F & " AND TipoPrestamo = 'PF'"
       SCONEXION.Execute (Sql)
       '----- Termino Reporte en caso de haber
       Sql = "UPDATE SICAEBoletasReportadas SET Estatus = 'T', " & _
                                               "FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                               "MotivoTermino = 'FR' " & _
                                               "WHERE NoSucursal = " & S & " AND Folio = " & F & " AND Estatus = 'A'"
       SCONEXION.Execute (Sql)
       '----- Imprimo Ticket de Liquidación por REESTRUCTURA DE PRESTAMO
       If ConTICKET = "SI" Then
          ImprimeTicketReestructuraPrestamo Val(Campo(0).Text), FolioSiguiente, Format(DCapital - VInteresProporcional - Val(Format(ProximoImporte, "00000000000000.00")), "$#,###,##0.00")
       End If
       '----- Imprimo el Ticket de Vencimientos
       If ConTICKET = "SI" Then
          ImprimeTicketNuevo FolioSiguiente, D1!NoCategoria
       End If
       '----- Imprimo el Ticket de Aparatos
       If ConTICKET = "SI" Then
          If D1!NoCategoria = 5 Then
             ImprimeTicketAparato FolioSiguiente
          End If
       End If
       '----- Muestro Capital a Entregar al Cliente
       MBBoletaAsignada.LMetodo.Caption = "PRESTAMO EN PAGOS"
       MBBoletaAsignada.LFolio.Caption = FolioSiguiente
       MBBoletaAsignada.LPrestamo.Caption = Format(DCapital - VInteresProporcional - Val(Format(ProximoImporte, "00000000000000.00")), "$#,###,##0.00")
       MBBoletaAsignada.Show 1
       DoEvents
       '----- Captura Denominación de BILLETE / MONEDA
       If DCapital - VInteresProporcional - Val(Format(ProximoImporte, "00000000000000.00")) > 0 Then
          CantidadImportePASO = DCapital - VInteresProporcional - Val(Format(ProximoImporte, "00000000000000.00"))
          CambioPASO = 0
          MensajePASO = "SI"
          NoCajaPASO = NumeroCAJA
          ProvienePASO = "MOVIMIENTOS PAGOS REESTRUCTURA"
          TipoPASO = "SALIDA"
          SignoPASO = "-"
          FolioMovimientoPASO = FolioSiguiente
          PagoPASO = 0
          MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
          MBCapturaDenominacion.LImporte.Caption = Format(DCapital - VInteresProporcional - Val(Format(ProximoImporte, "00000000000000.00")), "$#,###,##0.00")
          MBCapturaDenominacion.Show 1
          DoEvents
       End If
    End If
End Sub
Private Sub GraboCambioPlanPago()
    '----- Determino Período
    Select Case TipoPagoPASO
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
    VRate = (VPInteres / 100) / PeriodoPASO
    VPagos = Round(Pmt(VRate, NumeroPagoPASO, VPrestamo * -1), 0)
    VUltimoPago = DameUltimoPagosFijo(VPrestamo, VRate, VPagos, NumeroPagoPASO)
    VTotal = (VPagos * (NumeroPagoPASO - 1)) + VUltimoPago
    VInteresTotal = VTotal - VPrestamo
    '----- Obtengo Datos de la Boleta para la Generación del Nuevo Préstamo
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                           "TipoPrestamo = 'PF'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '***********************************************************
       '*      Calculo de Comisiones    P A R A    P A G O S      *
       '***********************************************************
       CPrestamo = Val(Format(VPrestamo, "00000000000000.00"))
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
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D1!NoCliente & ", " & D1!NoBolsa & ", " & PlazoPASO & ", " & TipoPagoPASO & ", " & NumeroPagoPASO & ", " & D1!Prestamo & ", " & D1!ValorComercial & ", " & VPInteres & ", " & VInteresTotal & ", " & VPagos & ", " & VUltimoPago & ", 'PE', " & NoUsuarioCAJA & ", " & D1!NoAutorizoInteres & ", '" & D1!MotivoCambioInteres & "', '" & D1!FechaCambioInteres & "', " & D1!NoAutorizoCancelar & ", '" & D1!MotivoCancelar & "', '" & D1!FechaCancelacion & "', " & D1!NoUsuarioEnajenacion & ", '" & D1!FechaEnajenacion & "', " & D1!FolioEnajenacion & ", 0, '*', ' ', '" & D1!HistoriaPagosFijos & "', '" & D1!HistoriaExpress & "', " & _
             D1!Cotizacion & ", " & D1!TipoCotizacion & ", " & D1!ClasificacionCliente & ", 0, " & D1!NoCategoria & ", " & D1!Valor01 & ", " & D1!Valor02 & ", " & D1!Valor03 & ", " & D1!Valor04 & ", " & D1!Valor05 & ", " & D1!Valor06 & ", " & D1!Valor07 & ", " & D1!Valor08 & ", " & D1!Valor09 & ", " & D1!Valor10 & ", " & D1!Valor11 & ", " & D1!Valor12 & ", " & D1!Valor13 & ", '" & D1!Descripcion01 & "', '" & D1!Descripcion02 & "', '" & D1!Descripcion03 & "', '" & D1!Descripcion04 & "', '" & _
             D1!Descripcion05 & "', '" & D1!Descripcion06 & "', '" & D1!Descripcion07 & "', '" & D1!Descripcion08 & "', " & D1!NoTipoAparato & ", '" & D1!SistemaTradicional & "', " & D1!Caja & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & D1!Cambiate & "', " & D1!DiasRegalo & ", 'NO', 0, 0, '*', ' ', 0, 0, 0, '" & DeterminaHoraServidor() & "', " & D1!NoUsuarioSolicitud & ", " & D1!Costo01 & ", " & D1!Costo02 & ", " & D1!Costo03 & ", " & D1!Costo04 & ", " & D1!Costo05 & ", " & D1!Costo06 & ", " & D1!Costo07 & ", " & D1!Costo08 & ", " & D1!Costo09 & ", " & D1!Costo10 & ", " & D1!Costo11 & ", " & D1!Costo12 & ", " & D1!Costo13 & ", " & _
             CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, 'NO')"
       SCONEXION.Execute (Sql)
       '------ Inserto Cotización de Boleta
       Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
             "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND Folio = " & Val(Campo(0).Text)
       SCONEXION.Execute (Sql)
       '----- Guardo Movimiento de Caja
       Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 0, 'PF', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & D1!Prestamo & ", " & VInteresTotal & ", 0, 0, 0, 0, 0, 0, " & D1!Prestamo & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
       '----- Agrego Cambio de Plan de Pago
       FolioCambio = DameFolioCambioPlanPago(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEBoletasCambioPlan(NoSucursal, FolioCambio, FechaCambio, FolioBoleta, InteresORIGINAL, InteresNUEVO, PInteresORIGINAL, PInteresNUEVO, PeriodoORIGINAL, PeriodoNUEVO, PagosORIGINAL, PagosNUEVO, PagoFijoORIGINAL, PagoFijoNUEVO, UltimoPagoFijoORIGINAL, UltimoPagoFijoNUEVO, NoUsuario, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioCambio & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", " & VInteresORIGINAL & ", " & VInteresTotal & ", " & VPInteresORIGINAL & ", " & VPInteres & ", " & VPeriodoORIGINAL & ", " & TipoPagoPASO & ", " & VPagosORIGINAL & ", " & NumeroPagoPASO & ", " & VPagoFijoORIGINAL & ", " & VPagos & ", " & VUltimoPagoFijoORIGINAL & ", " & VUltimoPago & ", " & NoUsuarioCambioPlan & ", 'A', 0, '*', ' ', ' ')"
       SCONEXION.Execute (Sql)
       '----- Genero Nuevos Pagos en base al Nuevo Plan de Pago
       VVencimientos = GeneraTablaAmortizacion(NumeroPagoPASO, FechaSISTEMA, 0, VNPeriodo, VFestivo, IvaGLOBAL, NoSucursalGLOBAL, FolioSiguiente, VPagos, VUltimoPago, VPrestamo, VRate, "R", CPAlmacenaje, CPAdministracion, CPCustodia, CPInteresDividido, CPIvaInteres)
       '----- Guardo Boleta por Imprimir
       Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'PF')"
       SCONEXION.Execute (Sql)
       '----- Grabo Comisiones en caso de haber
       If VComisionesTOTAL <> 0 Then
          FolioPago = DameFolioPagoAcumulado(NoSucursalGLOBAL)
          Sql = "INSERT INTO SICAEPagosAcumulados(NoSucursal, FolioMovimiento, FechaMovimiento, FolioBoleta, TipoPago, ImportePagado, ImporteReal, NoUsuarioCambio, MotivoCambio, TipoRecargo, Estatus, NoUsuario, Caja, HoraMovimiento) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioPago & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & Val(Campo(0).Text) & ", 5, " & Val(StripString(LComision.Caption)) & ", " & VComisionesTOTAL & ", " & NoUsuarioComision & ", '" & MotivoComisionGLOBAL & "', 0, 'A', " & NoUsuarioCAJA & ", " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Cancelo Virtualmente la Boleta ORIGEN
       Sql = "UPDATE SICAEBoletas SET Estatus = 'CV', " & _
                                     "NoAutorizoCancelar = " & NoUsuarioCambioPlan & ", " & _
                                     "MotivoCancelar = 'CANCELACION POR CAMBIO DE PLAN DE PAGO', " & _
                                     "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                     "NoAutorizoCambioPlan = " & NoUsuarioCambioPlan & ", " & _
                                     "MotivoCambioPlan = 'CANCELACION POR CAMBIO DE PLAN DE PAGO', " & _
                                     "FechaCambioPlan = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                     "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                           "TipoPrestamo = 'PF'"
       SCONEXION.Execute (Sql)
       '----- Cancelo Movimeinto en Caja de la Boleta ORIGEN
       Sql = "UPDATE SICAEMovimientosCaja SET Estatus = 'C', " & _
                                             "NoUsuarioCancelacion = " & NoUsuarioCambioPlan & ", " & _
                                             "MotivoCancelacion = 'CANCELACION POR CAMBIO DE PLAN DE PAGO', " & _
                                             "FechaCancelacion = '" & Format(FechaSISTEMA, "yyyymmdd") & "' " & _
                                             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                   "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                   "TipoPrestamo = 'PF'"
       SCONEXION.Execute (Sql)
       '----- Cancelo Virtualmente los Pagos de la Boleta ORIGEN
       Sql = "UPDATE SICAEPagosFijos SET Estatus = 'CV' " & _
                                    "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                          "Folio = " & Val(Campo(0).Text)
       SCONEXION.Execute (Sql)
       '----- Termino Reporte en caso de haber
       Sql = "UPDATE SICAEBoletasReportadas SET Estatus = 'T', " & _
                                               "FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                               "MotivoTermino = 'CV' " & _
                                               "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                     "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                     "Estatus = 'A'"
       SCONEXION.Execute (Sql)
       '----- Guardo Datos de la Boleta Cancelada
       FolioCV = DameFolioCanceladaVirtual(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEBoletasCanceladasVirtual(NoSucursal, FolioCancelada, FechaCancelada, HoraCancelada, FolioOriginal, FolioNuevo, Prestamo, ComisionOriginal, ComisionReal, ValorProporcional, NoUsuario, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Caja) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioCV & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', " & Val(Campo(0).Text) & ", " & FolioSiguiente & ", " & D1!Prestamo & ", " & D1!Interes & ", " & Format(D1!Interes - VComisionesTOTAL, "000000000000.00") & ", " & VComisionesTOTAL & ", " & NoUsuarioCAJA & ", 'A', 0, '*', ' ', ' ', " & NumeroCAJA & ")"
       SCONEXION.Execute (Sql)
       '----- Imprimo Ticket de Cancelación Virtual
       If ConTICKET = "SI" Then
          ImprimeTicketCancelacionVirtual Val(Campo(0).Text), FolioSiguiente, FolioCV
       End If
       '----- Imprimo Ticket de Vencimiento de Nuevo Folio
       If ConTICKET = "SI" Then
          ImprimeTicketNuevo FolioSiguiente, D1!NoCategoria
       End If
       '----- Imprimo el Ticket de Aparatos
       If ConTICKET = "SI" Then
          If D1!NoCategoria = 5 Then
             ImprimeTicketAparato FolioSiguiente
          End If
       End If
       '----- Despliego el Número de Folio Asignado
       Screen.MousePointer = 0
       MBBoletaAsignada.LMetodo.Caption = "PRESTAMO EN PAGOS"
       MBBoletaAsignada.LFolio.Caption = FolioSiguiente
       MBBoletaAsignada.LPrestamo.Caption = "NO SE ENTREGA EFECTIVO"
       MBBoletaAsignada.Show 1
    End If
End Sub
Private Sub GraboCambiateTradicional()
    '----- Afecto Estatus de la Boleta
    Sql = "UPDATE SICAEBoletas SET Estatus = 'FC' WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                       "TipoPrestamo = 'PF'"
    SCONEXION.Execute (Sql)
    '----- Termino Reporte en caso de haber
    Sql = "UPDATE SICAEBoletasReportadas SET Estatus = 'T', " & _
                                            "FechaTermino = '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
                                            "MotivoTermino = 'FA' " & _
                                            "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                                  "Folio = " & Val(Campo(0).Text) & " AND " & _
                                                  "Estatus = 'A'"
    SCONEXION.Execute (Sql)
    '----- Guardo Comisión Proporcional Cobrada
    FolioCambiate = DameFolioCambiateTradicional(NoSucursalGLOBAL)
    Sql = "INSERT INTO SICAEBoletasCambiateTradicional(NoSucursal, FolioCambiate, FechaCambiate, HoraCambiate, FolioBoleta, PrestamoOriginal, ComisionOriginal, PrestamoNuevo, ComisionProporcional, ComisionReal, NoUsuario, Estatus, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, Diferencia, CapitalCancelar, Caja) " & _
          "VALUES(" & NoSucursalGLOBAL & ", " & FolioCambiate & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "', " & Val(Campo(0).Text) & ", " & VPrestamo & ", " & VInteresTotal & ", " & Val(StripString(LCapitalRestante.Caption)) & ", " & Val(StripString(LComision.Caption)) & ", " & VInteresTotal - Val(StripString(LComision.Caption)) & ", " & NoUsuarioCAJA & ", 'A', 0, '*', ' ', ' ', " & DiferenciaGLOBAL & ", " & Val(StripString(LCapitalRestante.Caption)) - DiferenciaGLOBAL & ", " & NumeroCAJA & ")"
    SCONEXION.Execute (Sql)
    '----- Obtengo Días Reales de Vencimiento
    VDiasCambio = CDate(FechaVencimientoGLOBAL) - CDate(FechaSISTEMA)
    '----- Calculo Días de Regalo
    VDiasRegalo = VDiasCambio - DiasVencimientoGLOBAL
    '----- Obtengo Datos de la Boleta Origianl
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & Val(Campo(0).Text) & " AND " & _
                                           "TipoPrestamo = 'PF'"
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    If Datavacio(D1, "") = False Then
       '----- Cálculo de Comisiones
       CAlmacenaje = 0: CAdministracion = 0: CCustodia = 0: CInteresDividido = 0: CIvaInteres = 0
       CPlazo = DameFactorPlazo(DiasVencimientoGLOBAL)
       If CPlazo <> 0 Then
          '***********************************************************
          '*      Se Calculan Comisiones en base a Interes REAL      *
          '***********************************************************
          CPrestamo = Val(Format(PrestamoGLOBAL, "00000000000000.00"))
          CInteresTotal = Val(Format((ValorComisionGLOBAL / CPrestamo) * 100, "0000000000000.00"))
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
       '----- Ajusto Diferencia en Almacenaje
       CAlmacenaje = CAlmacenaje + Val(Format((ValorComisionGLOBAL - (CAlmacenaje + CAdministracion + CCustodia + CInteresDividido + CIvaInteres)), "00000000000000.00"))
       '----- Verifico si Préstamo es apto para Pago Fácil
       If PrestamoGLOBAL >= MinimoPagoFacilGLOBAL And DiasVencimientoGLOBAL = 30 Then
          VAceptarPagoFacil = "SI"
       Else
          VAceptarPagoFacil = "NO"
       End If
       '----- Realizo Nuevo Préstamo
       FolioSiguiente = DameNumeroFolioSiguiente(NoSucursalGLOBAL)
       Sql = "INSERT INTO SICAEBoletas(NoSucursal, Folio, TipoPrestamo, FechaBoleta, NoCliente, NoBolsa, Meses, Periodo, Pagos, Prestamo, ValorComercial, PInteres, Interes, PagoFijo, UltimoPagoFijo, Estatus, NoUsuario, NoAutorizoInteres, MotivoCambioInteres, FechaCambioInteres, NoAutorizoCancelar, MotivoCancelar, FechaCancelacion, NoUsuarioEnajenacion, FechaEnajenacion, FolioEnajenacion, NoAutorizoCambioPlan, MotivoCambioPlan, FechaCambioPlan, HistoriaPagosFijos, HistoriaExpress, Cotizacion, TipoCotizacion, ClasificacionCliente, FolioReestructuracion, NoCategoria, Valor01, Valor02, Valor03, Valor04, Valor05, Valor06, Valor07, Valor08, Valor09, Valor10, Valor11, Valor12, Valor13, Descripcion01, Descripcion02, Descripcion03, Descripcion04, Descripcion05, Descripcion06, Descripcion07, Descripcion08, NoTipoAparato, SistemaTradicional, Caja, FechaAlta, Cambiate, DiasRegalo, AbonoCapital, FolioAbonoCapital, NoUsuarioVencimiento, " & _
             "MotivoVencimiento, FechaVencimiento, FolioCambiate, TotalPrestaPrestaExpress, NoPromocion, Hora, NoUsuarioSolicitud, Costo01, Costo02, Costo03, Costo04, Costo05, Costo06, Costo07, Costo08, Costo09, Costo10, Costo11, Costo12, Costo13, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres, EstatusExtemporanea, FechaExtemporanea, HoraExtemporanea, LiquidacionCapitalExtemporanea, LiquidacionComisionExtemporanea, RecuperacionBonificacionExtemporanea, RecuperacionRecargosExtemporanea, RecuperacionPenalizacionExtemporanea, AceptarPagoFacil) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & D1!NoCliente & ", " & D1!NoBolsa & ", 0, " & DiasVencimientoGLOBAL & ", 0, " & PrestamoGLOBAL & ", " & ValorComercialGLOBAL & ", " & ComisionGLOBAL & ", " & ValorComisionGLOBAL & ", 0, 0, 'PE', " & NoUsuarioCAJA & ", " & NoUsuarioVencimientoGLOBAL & ", '" & MotivoVencimientoGLOBAL & "', '" & IIf(NoUsuarioVencimientoGLOBAL = 0, " ", Format(FechaSISTEMA, "yyyymmdd")) & "', 0, '*', ' ', 0, ' ', 0, 0, '*', ' ', '" & D1!HistoriaPagosFijos & "', '" & D1!HistoriaExpress & "', " & _
             D1!Cotizacion & ", " & D1!TipoCotizacion & ", " & D1!ClasificacionCliente & ", 0, " & D1!NoCategoria & ", " & D1!Valor01 & ", " & D1!Valor02 & ", " & D1!Valor03 & ", " & D1!Valor04 & ", " & D1!Valor05 & ", " & D1!Valor06 & ", " & D1!Valor07 & ", " & D1!Valor08 & ", " & D1!Valor09 & ", " & D1!Valor10 & ", " & D1!Valor11 & ", " & D1!Valor12 & ", " & D1!Valor13 & ", '" & D1!Descripcion01 & "', '" & D1!Descripcion02 & "', '" & D1!Descripcion03 & "', '" & D1!Descripcion04 & "', '" & _
             D1!Descripcion05 & "', '" & D1!Descripcion06 & "', '" & D1!Descripcion07 & "', '" & D1!Descripcion08 & "', " & D1!NoTipoAparato & ", '" & D1!SistemaTradicional & "', " & D1!Caja & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & D1!Cambiate & "', 0, 'NO', 0, 0, '*', ' ', 0, 0, 0, '" & DeterminaHoraServidor() & "', " & D1!NoUsuarioSolicitud & ", " & D1!Costo01 & ", " & D1!Costo02 & ", " & D1!Costo03 & ", " & D1!Costo04 & ", " & D1!Costo05 & ", " & D1!Costo06 & ", " & D1!Costo07 & ", " & D1!Costo08 & ", " & D1!Costo09 & ", " & D1!Costo10 & ", " & D1!Costo11 & ", " & D1!Costo12 & ", " & D1!Costo13 & ", " & _
             CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ", ' ', ' ', ' ', 0, 0, 0, 0, 0, '" & VAceptarPagoFacil & "')"
       SCONEXION.Execute (Sql)
       '------ Inserto Cotización de Boleta
       Sql = "INSERT INTO SICAEBoletasCotizacionOro(NoSucursal, Folio, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, FechaAlta) " & _
             "SELECT " & NoSucursalGLOBAL & " AS Dato01, " & FolioSiguiente & " AS Dato02, CG8K, CG10K, CG14K, CG18K, CG21K, CGOroFino, CGMedalla, CM2, CM25, CM5, CM10, CM20, CM50, '" & Format(FechaSISTEMA, "yyyymmdd") & "' AS Dato03 FROM SICAEBoletasCotizacionOro " & _
             "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                   "Folio = " & Val(Campo(0).Text)
       SCONEXION.Execute (Sql)
       '----- Guardo Movimiento de Caja
       Sql = "INSERT INTO SICAEMovimientosCaja(NoSucursal, Folio, NoPago, TipoPrestamo, FechaMovimiento, TipoMovimiento, Prestamo, InteresTotal, Capital, InteresCapitalizado, IvaIC, RecargosNormal, RecargosCorridos, DiasVencidos, Importe, NoUsuario, NoUsuarioCancelacion, FechaCancelacion, MotivoCancelacion, Estatus, FechaAlta, TotalPagado, TotalRecibido, Caja, HoraMovimiento) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 0, 'TR', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 1, " & PrestamoGLOBAL & ", " & ValorComisionGLOBAL & ", 0, 0, 0, 0, 0, 0, " & PrestamoGLOBAL & ", " & NoUsuarioCAJA & ", 0, ' ', '*', 'A', '" & Format(FechaSISTEMA, "yyyymmdd") & "', 0, 0, " & NumeroCAJA & ", '" & DeterminaHoraServidor() & "')"
       SCONEXION.Execute (Sql)
       '----- Guardo Próximo Vencimiento
       Sql = "INSERT INTO SICAEBoletasTradicional(NoSucursal, Folio, Refrendo, FechaMovimiento, FechaVencimiento, DiasReales, Capital, Interes, Estatus, NoUsuario, NoUsuarioCancelacion, MotivoCancelacion, FechaCancelacion, HoraCancelacion, FechaAlta, Almacenaje, Administracion, Custodia, InteresDividido, IvaInteres) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 1, '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & Format(FechaVencimientoGLOBAL, "yyyymmdd") & "', " & VDiasCambio & ", " & PrestamoGLOBAL & ", " & ValorComisionGLOBAL & ", 'PE', " & NoUsuarioCAJA & ", 0, '*', ' ', ' ', '" & Format(FechaSISTEMA, "yyyymmdd") & "', " & _
             CAlmacenaje & ", " & CAdministracion & ", " & CCustodia & ", " & CInteresDividido & ", " & CIvaInteres & ")"
       SCONEXION.Execute (Sql)
       '----- Guardo Promoción de Boleta
       If PromocionPASO <> 0 Then
          Sql = "INSERT INTO SICAEBoletasPromociones(NoSucursal, Folio, NoUsuario, NoUsuarioPromocion, FechaPromocion, HoraPromocion) " & _
                "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", " & NoUsuarioCAJA & ", " & NoUsuarioPromocionesGLOBAL & ", '" & Format(FechaSISTEMA, "yyyymmdd") & "', '" & DeterminaHoraServidor() & "')"
          SCONEXION.Execute (Sql)
       End If
       '----- Guardo Boleta por Imprimir
       Sql = "INSERT INTO SICAEBoletasPorImprimir(NoSucursal, Folio, TipoPrestamo) " & _
             "VALUES(" & NoSucursalGLOBAL & ", " & FolioSiguiente & ", 'TR')"
       SCONEXION.Execute (Sql)
       Screen.MousePointer = 0
       '----- Guardo el Folio que se Genero de Tradicional
       Sql = "UPDATE SICAEBoletas SET FolioCambiate = " & FolioSiguiente & " " & _
                                 "WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                       "Folio = " & Val(Campo(0).Text) & " AND " & _
                                       "TipoPrestamo = 'PF'"
       SCONEXION.Execute (Sql)
       '----- Imprimo el Ticket de Aparatos
       If ConTICKET = "SI" Then
          If D1!NoCategoria = 5 Then
             ImprimeTicketAparato FolioSiguiente
          End If
       End If
       '----- Despliego el Número de Folio Asignado
       DoEvents
       MBBoletaAsignada.LMetodo.Caption = "PRESTAMO TRADICIONAL"
       MBBoletaAsignada.LFolio.Caption = FolioSiguiente
       If DiferenciaGLOBAL > 0 Then
          MBBoletaAsignada.LImporte.Caption = "Diferencia a Entregar"
          MBBoletaAsignada.LPrestamo.Caption = Format(DiferenciaGLOBAL, "$###,##0.00")
       Else
          MBBoletaAsignada.LPrestamo.Caption = "NO SE ENTREGA EFECTIVO"
       End If
       MBBoletaAsignada.Show 1
       DoEvents
       '----- Captura Denominación de BILLETE / MONEDA
       If DiferenciaGLOBAL > 0 Then
          CantidadImportePASO = DiferenciaGLOBAL
          CambioPASO = 0
          MensajePASO = "SI"
          NoCajaPASO = NumeroCAJA
          ProvienePASO = "MOVIMIENTOS PAGOS CAMBIO TRADICIONAL"
          TipoPASO = "SALIDA"
          SignoPASO = "-"
          FolioMovimientoPASO = FolioSiguiente
          PagoPASO = 0
          MBCapturaDenominacion.LCaja.Caption = "CAJA NUMERO: " & NumeroCAJA
          MBCapturaDenominacion.LImporte.Caption = Format(DiferenciaGLOBAL, "$###,##0.00")
          MBCapturaDenominacion.Show 1
          DoEvents
       End If
    End If
End Sub
Function EsPagoCompleto(P As Integer) As String
    '----- Verifico si es un Pago Completo
    Set D4 = New ADODB.Recordset
    Sql = "SELECT * FROM PagosRealizarBUFFER WHERE NoPago = " & P & " AND " & _
                                                  "Estatus = 'PT'"
    D4.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
    If Datavacio(D4, "") = False Then
       EsPagoCompleto = "S"
    Else
       EsPagoCompleto = "N"
    End If
End Function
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
Private Sub ImprimeTicketPago(F As Long)
    '----- Imprime Ticket
    FontANT = Printer.FontName
    SizeANT = Printer.FontSize
    If SwTICKET = True Then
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
       Printer.FontBold = False
       Printer.FontName = "Courier New"
       Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 14
       Printer.FontBold = True
       If VTipoPago <> "RP" Then
          ProximaFechaVencimiento = DameProximoVencimiento(NoSucursalGLOBAL, Val(Campo(0).Text))
          If ProximaFechaVencimiento <> "SIN DATOS" Then
             Printer.Print " " + "===================="
             Printer.Print " " + AjustaCentro("PROXIMO VENCIMIENTO", 20)
             Printer.Print " " + AjustaCentro(ProximaFechaVencimiento, 20)
             Printer.Print " " + AjustaCentro(Format(ProximoPago, "00") + "/" + Format(LPagos.Caption, "00") + " " + AjustaDer(ProximoImporte, 11), 20)
             Printer.Print " " + "===================="
          Else
             Printer.Print " " + "===================="
             Select Case VTipoPago
                    Case Is = "PN"
                         Printer.Print " " + AjustaCentro("BOLETA LIQUIDADA", 20)
                         Printer.Print " " + AjustaCentro("NORMALMENTE", 20)
                    Case Is = "LA"
                         Printer.Print " " + AjustaCentro("LIQUIDACION", 20)
                         Printer.Print " " + AjustaCentro("T O T A L", 20)
                    Case Is = "AC"
                         Printer.Print " " + AjustaCentro("BOLETA LIQUIDADA", 20)
                         Printer.Print " " + AjustaCentro("POR ABONO A CAPITAL", 20)
                    Case Is = "CT"
                         Printer.Print " " + AjustaCentro("BOLETA LIQUIDADA", 20)
                         Printer.Print " " + AjustaCentro("CAMBIO TRADICIONAL", 20)
             End Select
             Printer.Print " " + "===================="
          End If
          If VTipoPago = "AC" Then
             Printer.Print " " + AjustaCentro("ABONO A CAPITAL", 20)
             Printer.Print " " + AjustaCentro(LAbonoCapital.Caption, 20)
             Printer.Print " " + "===================="
          End If
          If VTipoPago = "LA" Then
             Printer.Print " " + AjustaCentro("FINIQUITO CAPITAL", 20)
             Printer.Print " " + AjustaCentro(LCapitalRestante.Caption, 20)
             Printer.Print " " + "===================="
          End If
          If VTipoPago = "CT" Then
             Printer.Print " " + AjustaCentro("COMISION PAGADA", 20)
             Printer.Print " " + AjustaCentro(LComision.Caption, 20)
             Printer.Print " " + AjustaCentro("NUEVO PRESTAMO", 20)
             Printer.Print " " + AjustaCentro(LCapitalRestante.Caption, 20)
             Printer.Print " " + "===================="
          End If
       End If
       Printer.FontSize = 18
       Printer.Print " " + AjustaCentro("BOLETA " & F, 16)
       Printer.FontSize = 10
       Printer.FontBold = False
       Printer.Print " "
       Printer.Print " C L I E N T E: " + LNoCliente.Caption
       Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
       Printer.Print " "
       Printer.Print " NO. BOLSA: " + LBolsa.Caption
       Printer.Print " "
       '----- Imprimo Pago
       VSumaImporte = 0
       Set D0 = New ADODB.Recordset
       Sql = "SELECT * FROM PagosRealizarBUFFER WHERE Abono = 'S' ORDER BY NoPago"
       D0.Open Sql, SBUFFER, adOpenKeyset, adLockOptimistic
       If Datavacio(D0, "") = False Then
          Printer.Print " Pago   F. Vence     Importe  "
          Printer.Print " ----- ----------- -----------"
          While Not D0.EOF
                '----- Imprimo Detalle
                Printer.Print " " + Format(D0!NoPago, "00") + "/" + Format(LPagos.Caption, "00") + " " + D0!DFechaVencimiento + " " + AjustaDer(Format(D0!Importe, "$###,##0.00"), 11)
                VSumaImporte = VSumaImporte + D0!Importe
                '----- Siguiente Registro
                D0.MoveNext
          Wend
          Printer.Print "                   -----------"
          Printer.Print " TOTAL             " + AjustaDer(Format(VSumaImporte, "$###,##0.00"), 11)
       End If
       '----- Imprimo Comisión de Liquidación Total
       If VTipoPago = "LA" Then
          Printer.Print " "
          Printer.Print " PENALIZACION      " + AjustaDer(LComision.Caption, 11)
          Printer.Print " CAPITAL LIQUIDADO " + AjustaDer(Format(Val(StripString(LCapitalRestante.Caption)), "$###,##0.00"), 11)
          Printer.Print "                   -----------"
          Printer.Print " TOTAL             " + AjustaDer(Format(Val(StripString(LCapitalRestante.Caption)) + Val(StripString(LComision.Caption)) + VSumaImporte, "$###,##0.00"), 11)
       End If
       '----- Impresión de Datos de Cambiate a Tradicional
       If VTipoPago = "CT" Or VTipoPago = "LA" Then
          Printer.Print " "
          Printer.Print " "
          Printer.Print " "
          Printer.Print " " + AjustaCentro("____________________________", 30)
          Printer.Print " " + AjustaCentro("F I R M A", 30)
          Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
       End If
       '----- Impresión del Final de la Boleta
       If VTipoPago <> "PN" And VTipoPago <> "LA" And VTipoPago <> "AC" And VTipoPago <> "CT" Then
          Printer.FontSize = 14
          Printer.FontBold = True
          Printer.Print " "
          Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
          Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
          Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
          Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
          Printer.FontSize = 10
          Printer.FontBold = False
          Printer.Print " "
       End If
       Printer.Print " "
       Printer.Print " CAJA : " + AjustaIzq(DameUsuario(NoUsuarioCAJA), 15) + " " + Format(NumeroCAJA, "000")
       Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
       Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
    End If
    '----- Impresión del Segundo Ticket
    If Val(StripString(LImporteRecibido.Caption)) <> 0 Then
       If CorteTicketGLOBAL = "SI" Then
          Printer.EndDoc
       Else
          Printer.Print " ": Printer.Print " ": Printer.Print " ": Printer.Print " "
       End If
       Printer.FontName = "Courier New"
       Printer.FontSize = 10
       Printer.Print " TOTAL PAGADO:     " + AjustaDer(LTotalPagar.Caption, 11)
       Printer.Print " IMPORTE RECIBIDO: " + AjustaDer(LImporteRecibido.Caption, 11)
       Printer.Print " CAMBIO:           " + AjustaDer(LCambio.Caption, 11)
    End If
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
    Printer.Print " " + AjustaCentro(NombreSucursalGLOBAL, 20)
    If Vacio(NombreSucursalAdicionalGLOBAL) = "N" Then
       Printer.Print " " + AjustaCentro(NombreSucursalAdicionalGLOBAL, 20)
    End If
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
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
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
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    Printer.Print " " + AjustaCentro("¡Que tenga un bonito día!", 30)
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
Private Sub ImprimeTicketRecargo(F As Long)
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
    Printer.Print " " + AjustaCentro("COMPROBANTE DE", 20)
    Printer.Print " " + AjustaCentro("BONIFICACION", 20)
    Printer.Print " " + "===================="
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 18
    Printer.Print " " + AjustaCentro("BOLETA " & F, 16)
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " NO. BOLSA: " + LBolsa.Caption
    Printer.Print " "
    If VRecargosTOTAL = Val(StripString(LRecargos.Caption)) Then
       Printer.Print " BONIFICACION: " + Format(Val(StripString(LRecargos.Caption)), "$###,##0.00")
    Else
       Printer.Print " BONIFICACION: " + Format(VRecargosTOTAL - Val(StripString(LRecargos.Caption)), "$###,##0.00")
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
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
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
Private Sub ImprimeTicketCancelacionVirtual(FO As Long, FN As Long, FC As Long)
    '----- Imprime Ticket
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
    Printer.Print " " + AjustaCentro("CANCELACION DE", 20)
    Printer.Print " " + AjustaCentro("BOLETA POR CAMBIO", 20)
    Printer.Print " " + AjustaCentro("DE PLAN DE PAGO", 20)
    Printer.Print " " + "===================="
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " FOLIO CANCELACION: " & FC
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " BOLETA ORIGINAL: " & FO
    Printer.Print " BOLETA NUEVA   : " & FN
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    '----- Impresión del Segundo Ticket de Pago en caso de existir
    If Val(StripString(LImporteRecibido.Caption)) <> 0 Then
       If CorteTicketGLOBAL = "SI" Then
          Printer.EndDoc
       Else
          Printer.Print " ": Printer.Print " ": Printer.Print " ": Printer.Print " "
       End If
       Printer.FontName = "Courier New"
       Printer.FontSize = 10
       Printer.Print " TOTAL PAGADO:     " + AjustaDer(LTotalPagar.Caption, 11)
       Printer.Print " IMPORTE RECIBIDO: " + AjustaDer(LImporteRecibido.Caption, 11)
       Printer.Print " CAMBIO:           " + AjustaDer(LCambio.Caption, 11)
    End If
    Printer.Print " "
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
    Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
    Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
    Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketReestructuraPrestamo(FO As Long, FN As Long, NP As String)
    '----- Imprime Ticket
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
    Printer.Print " " + AjustaCentro("LIQUIDACION POR", 20)
    Printer.Print " " + AjustaCentro("REESTRUCTURA", 20)
    Printer.Print " " + AjustaCentro("DE PRESTAMO", 20)
    Printer.Print " " + "===================="
    Printer.FontBold = False
    Printer.FontSize = 10
    Printer.Print " "
    Printer.Print " C L I E N T E: " + LNoCliente.Caption
    Printer.Print " " + AjustaIzq(LCliente.Caption, 30)
    Printer.Print " "
    Printer.Print " BOLETA LIQUIDADA  : " & FO
    Printer.Print " BOLETA NUEVA      : " & FN
    Printer.Print " CANTIDAD ENTREGADA: " & NP
    Printer.Print " "
    Printer.Print " CAJA : " + AjustaIzq(UsuarioGLOBAL, 15) + " " + Format(NumeroCAJA, "000")
    Printer.Print " FECHA: " + Format(FechaSISTEMA, "dd-mmm-yyyy") + " [" + Format(DeterminaHoraServidor(), "hh:mm") + "]"
    Printer.Print " "
    Printer.Print " "
    Printer.Print " "
    Printer.Print " " + AjustaCentro("____________________________", 30)
    Printer.Print " " + AjustaCentro("F I R M A", 30)
    Printer.Print " " + AjustaCentro(LCliente.Caption, 30)
    '----- Impresión del Segundo Ticket de Pago en caso de existir
    If Val(StripString(LImporteRecibido.Caption)) <> 0 Then
       If CorteTicketGLOBAL = "SI" Then
          Printer.EndDoc
       Else
          Printer.Print " ": Printer.Print " ": Printer.Print " ": Printer.Print " "
       End If
       Printer.FontName = "Courier New"
       Printer.FontSize = 10
       Printer.Print " TOTAL PAGADO:     " + AjustaDer(LTotalPagar.Caption, 11)
       Printer.Print " IMPORTE RECIBIDO: " + AjustaDer(LImporteRecibido.Caption, 11)
       Printer.Print " CAMBIO:           " + AjustaDer(LCambio.Caption, 11)
    End If
    Printer.Print " "
    Printer.FontSize = 14
    Printer.FontBold = True
    Printer.Print " " + AjustaCentro("SUS PRENDAS PASAN A", 20)
    Printer.Print " " + AjustaCentro("REMATE 15 DIAS", 20)
    Printer.Print " " + AjustaCentro("DESPUES DE CUALQUIER", 20)
    Printer.Print " " + AjustaCentro("PAGO VENCIDO", 20)
    Printer.FontSize = 10
    Printer.FontBold = False
    Printer.EndDoc
    Printer.FontName = FontANT
    Printer.FontSize = SizeANT
    '----- Valido Corte Ticket Global
    If CorteTicketGLOBAL = "NO" Then
       Mensaje "Teclee ENTER para Continuar"
    End If
End Sub
Private Sub ImprimeTicketAparato(F As Long)
    Dim VVNoCliente As Double
    Dim VVCliente As String
    Dim VVPrestamo As String
    Dim VVComision As String
    Dim VVTotal As String
    Dim VVUsuario As String
    '----- Obtengo Datos de la Boleta
    Set D1 = New ADODB.Recordset
    Sql = "SELECT * FROM SICAEBoletas WHERE NoSucursal = " & NoSucursalGLOBAL & " AND " & _
                                           "Folio = " & F
    D1.Open Sql, SCONEXION, adOpenKeyset, adLockOptimistic
    '----- Cargo Datos de la Boleta
    If Datavacio(D1, "") = False Then
       '----- Despliego Valores de la Boleta
       VVNoCliente = IIf(IsNull(D1!NoCliente), 0, D1!NoCliente)
       VVCliente = DameNombreCliente(VVNoCliente)
       VVPrestamo = IIf(IsNull(D1!Prestamo), "$0.00", Format(D1!Prestamo, "$##,###,##0.00"))
       VVComision = IIf(IsNull(D1!Interes), "$0.00", Format(D1!Interes, "$##,###,##0.00"))
       VVTotal = Format(Val(StripString(LPrestamo.Caption)) + Val(StripString(LComision.Caption)), "$##,###,##0.00")
       VVUsuario = DameUsuario(D1!NoUsuario)
       L1 = IIf(IsNull(D1!Descripcion01), "", Trim(D1!Descripcion01))
       L2 = IIf(IsNull(D1!Descripcion02), "", Trim(D1!Descripcion02))
       L3 = IIf(IsNull(D1!Descripcion03), "", Trim(D1!Descripcion03))
       L4 = IIf(IsNull(D1!NoTipoAparato), "", DameDescripcionTipoAparato(D1!NoTipoAparato))
       L5 = IIf(IsNull(D1!Descripcion08), "", Trim(D1!Descripcion08))
    End If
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
    Printer.Print " " + AjustaIzq(L4, 16)
    Printer.Print " " + AjustaIzq(L1, 16)
    Printer.Print " " + AjustaIzq(L2, 16)
    Printer.Print " " + AjustaIzq(L3, 16)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " + VVNoCliente
    Printer.Print " " + AjustaIzq(VVCliente, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " " + Mid(L5, 1, 30)
    If Val(Len(Mid(L5, 31, 30))) <> 0 Then
       Printer.Print " " + Mid(L5, 31, 30)
    End If
    If Val(Len(Mid(L5, 61, 30))) <> 0 Then
       Printer.Print " " + Mid(L5, 61, 30)
    End If
    If Val(Len(Mid(L5, 91, 30))) <> 0 Then
       Printer.Print " " + Mid(L5, 91, 30)
    End If
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " TOTAL A PAGAR: " + AjustaDer(VVTotal, 13)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " CAJA : " + AjustaIzq(VVUsuario, 15) + " " + Format(NumeroCAJA, "000")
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
Private Sub ImprimeBonificacionLiquidacionTotal(F As Long, NCli As Double, Cli As String, Importe As Double, ImporteIVA As Double)
    '----- Defino Variables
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
    Printer.Print " " + AjustaCentro("LIQUIDACION TOTAL", 20)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " C L I E N T E: " & NCli
    Printer.Print " " + AjustaIzq(Cli, 30)
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.FontSize = 5: Printer.Print " ": Printer.FontSize = 10
    Printer.Print " Boleta   Bonificación   "
    Printer.Print " -------- ---------------"
    Printer.Print " " + AjustaIzq(Str(F), 8) + " " + AjustaDer(Format(Importe, "$###,###,##0.00"), 15)
    Printer.Print "      IVA " + AjustaDer(Format(ImporteIVA, "$###,###,##0.00"), 15)
    Printer.Print " -------- ---------------"
    Printer.Print "          " + AjustaDer(Format(Importe + ImporteIVA, "$###,###,##0.00"), 15)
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


